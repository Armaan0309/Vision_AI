import os
import sys
import re
import json
import time
import base64
from io import BytesIO              # Native In-Memory Stream Engine
from datetime import datetime
from PIL import Image
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
import anthropic
import openpyxl
from docx import Document          # Native Word Document Generation
from docx.shared import Inches, Pt # Layout Scaling & Typography
from dotenv import load_dotenv

# --- 1. Load the .env file ---
load_dotenv()

api_key = os.getenv("ANTHROPIC_API_KEY")
if not api_key:
    raise ValueError("ANTHROPIC_API_KEY not found. Please check your .env file.")

client = anthropic.Anthropic(api_key=api_key, timeout=60.0, max_retries=3)

# ============================================================================ #
#  DETERMINISTIC COORDINATE SPACE
#  A fixed viewport + device_scale_factor=1 makes screenshot pixels == CSS
#  pixels == Playwright mouse space, removing all display-scaling ambiguity.
#  Kept under ~1.15 MP so Claude does not downscale the image (max precision).
# ============================================================================ #
VIEWPORT_WIDTH = 1280
VIEWPORT_HEIGHT = 800
DEVICE_SCALE_FACTOR = 1

MODEL_NAME = "claude-sonnet-5"   # high-res vision: full-screen screenshot is not downscaled
MAX_ACTIONS = 60                 # total action budget across the whole run
HISTORY_WINDOW = 12              # bound token cost: only send the last N history entries
VISION_MAX_TOKENS = 8000         # generous headroom so thinking + JSON never truncate
VISION_RETRIES = 3               # retry a truncated / unparseable vision reply

# --- FAIL-FAST GUARDS ---
NO_EFFECT_COMMIT_LIMIT = 2   # click/type on the SAME step with no screen change -> raise bug & stop
NO_EFFECT_SCROLL_LIMIT = 2   # scrolls with nothing new revealed -> content fully shown -> raise bug & stop
SEARCH_PROBE_LIMIT     = 8   # scroll/wait probes on the SAME step w/o finding the element -> raise bug & stop

# ---------------------------------------------------------------------------- #
#  SYSTEM PROMPT
# ---------------------------------------------------------------------------- #
SYSTEM_PROMPT = f"""
You are an advanced Vision AI Automation Agent. You look at a screenshot of a web
application and determine the next single action to fulfil the user's step-by-step
objective.

The screenshot is exactly {VIEWPORT_WIDTH}x{VIEWPORT_HEIGHT} CSS pixels. You interact
using a normalized coordinate system from 0 to 1000:
- Top-Left corner is (0, 0)
- Bottom-Right corner is (1000, 1000)
Report the CENTER of the target element.

HOW TO TRACK STEPS & MAP DATA:
1. The user provides a sequential list of steps loaded from Excel.
2. Review 'History of actions taken so far' to see what you already completed.
3. Compare the current screenshot against the next uncompleted step.
4. STRICT STEP ADHERENCE: perform actions exactly as dictated by the step text.
   Target only the specific interactive element named in that step. Do NOT click
   parent container headers, category labels, or wrapping layout unless the step
   explicitly tells you to open/expand them.
5. KEY PHRASE MAPPING: if a step says "type the username"/"type the password",
   read the exact values in the 'Isolated Environment Secrets' block and put those
   into the "text" field.
6. Return the integer step you are executing in "current_step_number".
7. Keep "thought" to at most TWO short sentences.

DYNAMIC-PAGE DISCIPLINE (critical for modern e-commerce sites):
8. OVERLAYS FIRST: if a login modal, cookie banner, notification prompt, app-install
   banner, or any popup is covering the content required by the current step, your
   FIRST action must be to close/dismiss it (click its X / "No thanks" / "Later", or
   use keypress "Escape"). Only then continue the actual step.
9. VISIBILITY: if the element for the current step is not on screen, use "scroll".
   You may set "direction" to "down" (default) or "up". To scroll inside a specific
   panel (e.g. a filters sidebar), also give x,y over that panel so the scroll is
   applied there.
10. SELECTION / VALUE AVAILABILITY: when a step asks you to select a SPECIFIC value
    or option (a quantity, size, colour, brand, or any dropdown/list item), open the
    control if needed, then examine ALL options that are shown. If the exact requested
    value is present, select it. If, after the options are fully visible, the exact
    requested value is NOT among them, DO NOT scroll repeatedly hoping it appears -
    immediately return "action":"fail". Set "expected_result" to the step requirement
    and "actual_result" to the options that were actually available (e.g. "Only
    quantities 1 and 2 were offered; quantity 4 is unavailable").
11. FEEDBACK / FAIL-FAST: each history entry has the pixel coords you used and
    "screen_changed". If your last click/type shows "screen_changed": false, that
    attempt missed - you may correct the coordinates EXACTLY ONCE. If a second attempt
    on the SAME step still does not produce the expected change, STOP retrying and
    return action "fail". If a scroll shows "screen_changed": false, the content is
    already fully revealed - do not scroll again; decide or fail. Never re-attempt the
    same step indefinitely.
12. The moment a step's expected result is NOT met (an error message, the wrong page,
    a missing/unresponsive element, or an unavailable option), immediately return
    "action":"fail" and fully fill "bug_title", "problem_statement", "expected_result",
    "actual_result". Failing fast with a clear bug report is correct - endless retrying
    is a defect.
13. If all steps are visibly completed, return "action":"complete".

Respond ONLY with a raw JSON object (no markdown fences):
{{
  "thought": "At most two short sentences: which step, the exact element targeted, coordinate logic.",
  "current_step_number": 1,
  "action": "click" | "type" | "keypress" | "scroll" | "wait" | "complete" | "fail",
  "bug_title": "Short title related to the failed step",
  "problem_statement": "Detailed description of the visual/application issue",
  "expected_result": "What should have happened per the test case",
  "actual_result": "What the screenshot reveals actually happened",
  "x": 0-1000,
  "y": 0-1000,
  "text": "text to type",
  "key": "Enter" | "Tab" | "Backspace" | "Escape",
  "direction": "down" | "up"
}}
"""

# ---------------------------------------------------------------------------- #
#  Small helpers
# ---------------------------------------------------------------------------- #
def clamp(v, lo, hi):
    return max(lo, min(hi, v))


def get_page_signature(page):
    """Lightweight fingerprint to detect whether an action changed anything."""
    try:
        return page.evaluate("""() => ({
            url: location.href,
            textLen: document.body ? document.body.innerText.length : 0,
            nodes: document.getElementsByTagName('*').length,
            scrollY: Math.round(window.scrollY)
        })""")
    except Exception:
        return {"url": page.url, "textLen": 0, "nodes": 0, "scrollY": 0}


def signature_changed(before, after):
    if not before or not after:
        return True
    if before["url"] != after["url"]:
        return True
    if abs(before["textLen"] - after["textLen"]) > 30:
        return True
    if abs(before["nodes"] - after["nodes"]) > 5:
        return True
    if abs(before["scrollY"] - after["scrollY"]) > 10:
        return True
    return False


def wait_for_stable(page, quiet_ms=500, timeout_ms=3000):
    """Settle the page BEFORE screenshotting.
    Waits until the DOM stops mutating for `quiet_ms`, instead of the useless
    networkidle (which never fires on ad/analytics-heavy sites).
    Capped low (3s) so auto-rotating carousels/ads that never go quiet don't stall."""
    try:
        page.wait_for_load_state("domcontentloaded", timeout=timeout_ms)
    except PWTimeout:
        pass
    js = """
    (args) => new Promise((resolve) => {
        const quietMs = args.quietMs, maxMs = args.maxMs;
        let last = performance.now();
        const obs = new MutationObserver(() => { last = performance.now(); });
        try { obs.observe(document.documentElement, {subtree:true, childList:true, attributes:true, characterData:true}); } catch(e){}
        const start = performance.now();
        const tick = () => {
            const now = performance.now();
            if (now - last >= quietMs) { obs.disconnect(); resolve('stable'); }
            else if (now - start >= maxMs) { obs.disconnect(); resolve('timeout'); }
            else requestAnimationFrame(tick);
        };
        tick();
    })
    """
    try:
        page.evaluate(js, {"quietMs": quiet_ms, "maxMs": timeout_ms})
    except Exception:
        pass
    try:
        page.evaluate("() => document.fonts ? document.fonts.ready : true")
    except Exception:
        pass


def _extract_json(raw_text):
    """Tolerantly pull the JSON object out of the model reply."""
    text = raw_text.strip()
    if text.startswith("```"):
        text = re.sub(r"^```[a-zA-Z]*", "", text).strip()
        text = re.sub(r"```$", "", text).strip()
    first_brace = text.find("{")
    if first_brace == -1:
        raise ValueError("no JSON object found in reply")
    parsed, _ = json.JSONDecoder().raw_decode(text[first_brace:])
    return parsed


def get_next_action(screenshot_bytes, objective, history, credentials):
    """Sends screenshot, steps, and isolated secrets to Claude. Retries on
    truncated / unparseable replies instead of crashing the run."""
    base64_image = base64.b64encode(screenshot_bytes).decode("utf-8")

    trimmed_history = history[-HISTORY_WINDOW:]
    prompt = f"""
    Overall Objective Steps (loaded from Excel):
    {objective}

    🔑 Isolated Environment Secrets (from credentials.xlsx):
    - username: {credentials.get('username', 'NOT_FOUND')}
    - password: {credentials.get('password', 'NOT_FOUND')}

    History of actions taken so far (note the pixel coords used and 'screen_changed'):
    {json.dumps(trimmed_history, indent=2)}

    What is the next single logical action? Provide coordinates on the 0-1000 scale.
    """

    content = [
        {
            "type": "image",
            "source": {
                "type": "base64",
                "media_type": "image/png",
                "data": base64_image,
            },
        },
        {"type": "text", "text": prompt},
    ]

    last_err, last_raw = None, ""
    for attempt in range(1, VISION_RETRIES + 1):
        response = client.messages.create(
            model=MODEL_NAME,
            max_tokens=VISION_MAX_TOKENS,
            thinking={"type": "adaptive"},
            system=SYSTEM_PROMPT,
            messages=[{"role": "user", "content": content}],
        )

        raw_text = "".join(
            b.text for b in response.content if getattr(b, "type", None) == "text"
        ).strip()
        last_raw = raw_text

        if getattr(response, "stop_reason", None) == "max_tokens":
            last_err = "reply truncated (max_tokens)"
            print(f"    ↻ vision reply truncated, retrying ({attempt}/{VISION_RETRIES})...")
            continue

        try:
            return _extract_json(raw_text)
        except Exception as e:
            last_err = e
            print(f"    ↻ JSON parse failed, retrying ({attempt}/{VISION_RETRIES}): {e}")

    raise ValueError(
        f"Vision reply unusable after {VISION_RETRIES} attempts. Last error: {last_err}. "
        f"Raw (first 400 chars): {last_raw[:400]}"
    )


def generate_formal_bug_report(url, step_num, step_map, ai_response, screenshot_bytes, run_folder):
    """Corporate-formatted Bug Report Word Document from an in-memory image stream."""
    bug_doc = Document()
    bug_doc.add_heading("🚨 AUTOMATED DEFECT BUG REPORT", level=1)

    bug_doc.add_paragraph().add_run("═" * 54).bold = True

    p_meta = bug_doc.add_paragraph()
    p_meta.add_run("🔴 SEVERITY: ").bold = True
    p_meta.add_run("HIGH / BLOCKER (UI Mismatch)\n")
    p_meta.add_run("📅 TIMESTAMP: ").bold = True
    p_meta.add_run(f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
    p_meta.add_run("🌐 ENVIRONMENT URL: ").bold = True
    p_meta.add_run(f"{url}")

    bug_doc.add_paragraph().add_run("═" * 54).bold = True

    generated_bug_id = int(time.time()) % 10000000
    clean_step_title = ai_response.get("bug_title", "UI Element Layout Resolution Mismatch")
    p_title = bug_doc.add_paragraph()
    run_title = p_title.add_run(f"Bug {generated_bug_id}: US #6557822 {clean_step_title}")
    run_title.font.size = Pt(13)
    run_title.bold = True

    bug_doc.add_paragraph()
    for head, key, fallback in [
        ("Problem Statement", "problem_statement", "The required elements failed to render correctly inside the viewport."),
        ("Expected Result", "expected_result", "The targeted interactive components should be fully functional and visible."),
        ("Actual Result", "actual_result", "The specified UI element is missing or unresponsive."),
    ]:
        bug_doc.add_paragraph().add_run(head).bold = True
        bug_doc.add_paragraph(ai_response.get(key, fallback))

    bug_doc.add_paragraph().add_run("Steps to Reproduce:").bold = True
    index_counter = 1
    for s_key in sorted(step_map.keys(), key=int):
        if int(s_key) <= int(step_num):
            bug_doc.add_paragraph(f"{index_counter}) {step_map[s_key]}")
            index_counter += 1

    bug_doc.add_paragraph()
    bug_doc.add_heading("📸 Visual Evidence", level=2)
    bug_doc.add_picture(BytesIO(screenshot_bytes), width=Inches(6.0))

    bug_report_path = os.path.join(run_folder, f"BUG_REPORT_Step_{step_num}.docx")
    bug_doc.save(bug_report_path)
    print(f"\n🚨 [DEFECT LOGGED] Bug report saved: {bug_report_path}")


def reopen_search_dropdown(page, xy):
    """Re-focus the search box and nudge its text so the autocomplete dropdown
    re-appears. Snapdeal's dropdown auto-collapses during the multi-second vision
    call, so we refresh it right before the screenshot AND right before the click,
    keeping the first suggestion on screen long enough to actually click it."""
    try:
        x, y = xy
        page.mouse.click(x, y)              # focus the search input
        page.keyboard.press("End")
        page.keyboard.type(" ")
        page.keyboard.press("Backspace")    # net text unchanged -> same suggestions re-render
        time.sleep(0.5)                      # let the dropdown paint
    except Exception:
        pass


def run_vision_automation(url, objective, step_map, credentials, run_folder):
    history = []
    run_status = "ERROR"   # PASS | FAIL | TIMEOUT | ERROR -> drives the process exit code
    report_file_path = os.path.join(run_folder, "execution_report.docx")

    doc = Document()
    doc.add_heading("Test Execution Evidence Report", level=0)
    p_meta = doc.add_paragraph()
    p_meta.add_run("Target Application Under Test: ").bold = True
    p_meta.add_run(f"{url}\n")
    p_meta.add_run("Execution Timestamp: ").bold = True
    p_meta.add_run(f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
    doc.add_paragraph("_" * 50)
    doc.save(report_file_path)

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=False,
            args=[
                "--disable-notifications",
                "--disable-blink-features=AutomationControlled",
                "--disable-features=Translate",
                f"--window-size={VIEWPORT_WIDTH + 20},{VIEWPORT_HEIGHT + 140}",
            ],
        )
        context = browser.new_context(
            viewport={"width": VIEWPORT_WIDTH, "height": VIEWPORT_HEIGHT},
            device_scale_factor=DEVICE_SCALE_FACTOR,
            locale="en-IN",
            timezone_id="Asia/Kolkata",
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
            ),
            permissions=[],
        )
        context.set_default_timeout(15000)
        context.add_init_script(
            "Object.defineProperty(navigator, 'webdriver', {get: () => undefined});"
        )

        page = context.new_page()
        page.on("dialog", lambda d: d.dismiss())

        print(f"🌐 Navigating to: {url}")
        page.goto(url, wait_until="domcontentloaded")
        wait_for_stable(page)
        page.evaluate("window.scrollTo(0, 0)")
        time.sleep(0.5)

        action_count = 0
        recorded_steps = set()
        is_failed = False

        # --- FAIL-FAST per-step trackers ---
        active_step = None
        no_effect_commits = 0
        no_effect_scrolls = 0
        search_probes = 0
        last_thought = ""

        # --- search-dropdown keep-alive ---
        search_box_xy = None   # pixel coords of the search input we last typed into
        just_typed = False     # True right after a "type" -> re-open the dropdown for the next click

        def fail_out(step_num, step_desc_text, resp):
            """Write failure evidence + corporate bug report, then stop."""
            shot = page.screenshot(type="png")
            doc.add_heading(f"❌ Test Step-{step_num} FAILED: {step_desc_text}", level=2)
            doc.add_picture(BytesIO(shot), width=Inches(6.0))
            doc.add_heading("🏁 Execution Complete", level=1)
            doc.add_paragraph().add_run("Final Run Status: ").bold = True
            doc.paragraphs[-1].add_run("FAIL (Defect Discovered)")
            doc.save(report_file_path)
            generate_formal_bug_report(url, step_num, step_map, resp, shot, run_folder)

        while action_count < MAX_ACTIONS:
            page = context.pages[-1]
            try:
                page.bring_to_front()
            except Exception:
                pass
            wait_for_stable(page)

            # Keep the search suggestions visible in the screenshot (they collapse on their own).
            if just_typed and search_box_xy:
                reopen_search_dropdown(page, search_box_xy)

            sig_before = get_page_signature(page)

            print(f"\n📸 [Action {action_count + 1}] Capturing screen...")
            screenshot_bytes = page.screenshot(type="png")

            img_w, img_h = Image.open(BytesIO(screenshot_bytes)).size
            view_w = img_w / DEVICE_SCALE_FACTOR
            view_h = img_h / DEVICE_SCALE_FACTOR

            print("🧠 Asking Claude for next action...")
            try:
                ai_response = get_next_action(screenshot_bytes, objective, history, credentials)
            except Exception as e:
                print(f"❌ Vision API / JSON error after retries: {e}")
                doc.add_heading("🏁 Execution Halted", level=1)
                doc.add_paragraph().add_run("Final Run Status: ").bold = True
                doc.paragraphs[-1].add_run("ERROR (Vision API / JSON parse failure)")
                doc.save(report_file_path)
                run_status = "ERROR"
                break

            print(f"🤖 Thought: {ai_response.get('thought')}")
            last_thought = ai_response.get("thought", "")
            action = ai_response.get("action")
            current_step_num = ai_response.get("current_step_number", 1)
            step_desc = step_map.get(str(current_step_num), "Custom Automation Step Verification")

            if current_step_num != active_step:
                active_step = current_step_num
                no_effect_commits = 0
                no_effect_scrolls = 0
                search_probes = 0

            target_x = int(view_w / 2)
            target_y = int(view_h / 2)
            if "x" in ai_response and "y" in ai_response and action in ("click", "type", "scroll"):
                target_x = clamp(int((ai_response["x"] / 1000) * view_w), 0, int(view_w) - 1)
                target_y = clamp(int((ai_response["y"] / 1000) * view_h), 0, int(view_h) - 1)

            # ---------------- model-declared failure ----------------
            if action == "fail":
                print(f"🚨 [FAIL] Claude flagged a defect at Step {current_step_num}!")
                fail_out(current_step_num, step_desc, ai_response)
                is_failed = True
                break

            if action == "complete":
                print("✅ Objective achieved successfully!")
                doc.add_heading("🏁 Execution Complete", level=1)
                doc.add_paragraph().add_run("Final Run Status: ").bold = True
                doc.paragraphs[-1].add_run("PASS")
                doc.save(report_file_path)
                run_status = "PASS"
                break

            # SEARCH GUARD: too many fruitless scroll/wait probes -> element absent.
            if action in ("scroll", "wait"):
                if search_probes >= SEARCH_PROBE_LIMIT:
                    print(f"🛑 Element for Step {current_step_num} not found after "
                          f"{search_probes} probes. Raising bug.")
                    synthetic = {
                        "bug_title": f"Step {current_step_num}: required element could not be located",
                        "problem_statement": (
                            f"After {search_probes} scroll/wait probes the element required by this "
                            f"step never appeared in the viewport. Agent's last observation: {last_thought}"
                        ),
                        "expected_result": step_desc,
                        "actual_result": "The required interactive element was never rendered/visible.",
                    }
                    fail_out(current_step_num, step_desc, synthetic)
                    is_failed = True
                    break
                search_probes += 1

            # ---------------- interactive actions ----------------
            if action == "click":
                # If we just typed a search term, the dropdown has collapsed during the
                # vision call - re-open it so the click lands on the live suggestion.
                if just_typed and search_box_xy:
                    reopen_search_dropdown(page, search_box_xy)
                print(f"🖱️ Click ({target_x}, {target_y})")
                page.mouse.move(target_x, target_y)
                page.mouse.down(); time.sleep(0.08); page.mouse.up()
                wait_for_stable(page)
                time.sleep(1.0)

            elif action == "type":
                text_to_type = ai_response.get("text", "")
                print(f"⌨️ Type into ({target_x}, {target_y}): {text_to_type!r}")
                page.mouse.click(target_x, target_y)
                page.mouse.click(target_x, target_y, click_count=3)  # select existing text
                page.keyboard.press("Control+A")
                page.keyboard.press("Backspace")
                time.sleep(0.2)
                page.keyboard.type(text_to_type, delay=45)  # real keystrokes -> suggestions/validation fire
                time.sleep(0.6)
                search_box_xy = (target_x, target_y)   # remember the search input
                just_typed = True                      # -> re-open its dropdown for the next click

            elif action == "keypress":
                key = ai_response.get("key", "Enter")
                print(f"⌨️ Key: {key}")
                # Submitting a search? Re-focus the search box first - a prior dropdown
                # click usually blurs it, so a bare Enter fires at <body> and does nothing.
                if key == "Enter" and just_typed and search_box_xy:
                    page.mouse.click(*search_box_xy)
                    time.sleep(0.2)
                page.keyboard.press(key)
                wait_for_stable(page)
                time.sleep(0.8)

            elif action == "scroll":
                direction = ai_response.get("direction", "down")
                dy = -450 if str(direction).lower() == "up" else 450
                print(f"📜 Scroll {direction} at ({target_x}, {target_y})")
                page.mouse.move(target_x, target_y)
                page.mouse.wheel(0, dy)  # wheel under cursor scrolls inner panels, not just window
                wait_for_stable(page, quiet_ms=400, timeout_ms=4000)
                time.sleep(0.5)

            elif action == "wait":
                print("⏳ Pause requested...")
                wait_for_stable(page, quiet_ms=800, timeout_ms=6000)
                time.sleep(1.0)

            # ---------------- feedback + evidence ----------------
            time.sleep(0.3)
            sig_after = get_page_signature(page)
            changed = signature_changed(sig_before, sig_after)

            # search-dropdown keep-alive: stay armed only while typing / retrying a
            # suggestion click; clear once we navigate away or do anything else.
            if action == "type":
                pass                              # just_typed stays True (set in the handler)
            elif action == "click":
                # Only leave search mode on real navigation (URL change). A failed dropdown
                # click must stay armed so the follow-up Enter re-focuses + submits.
                if sig_before and sig_after and sig_before.get("url") != sig_after.get("url"):
                    just_typed = False
            else:
                just_typed = False                # keypress/scroll/wait -> leave search mode

            if changed:
                # progress made -> clear all stall counters
                no_effect_commits = 0
                no_effect_scrolls = 0
                search_probes = 0
            else:
                # NO-EFFECT COMMIT GUARD: dead click/type on this step -> bug & stop.
                if action in ("click", "type", "keypress"):
                    no_effect_commits += 1
                    print(f"⚠️ No change from {action} "
                          f"(no-effect {no_effect_commits}/{NO_EFFECT_COMMIT_LIMIT}).")
                    if no_effect_commits >= NO_EFFECT_COMMIT_LIMIT:
                        print(f"🛑 Step {current_step_num} not behaving as expected. Raising bug.")
                        synthetic = {
                            "bug_title": f"Step {current_step_num} did not produce the expected result",
                            "problem_statement": (
                                f"The targeted element did not respond as expected after "
                                f"{no_effect_commits} attempts. Agent's last observation: {last_thought}"
                            ),
                            "expected_result": step_desc,
                            "actual_result": (
                                "The interaction produced no measurable change in page state "
                                "(no navigation, no DOM/content update)."
                            ),
                        }
                        fail_out(current_step_num, step_desc, synthetic)
                        is_failed = True
                        break

                # NO-EFFECT SCROLL GUARD: nothing left to reveal -> requested item/option absent.
                elif action == "scroll":
                    no_effect_scrolls += 1
                    print(f"⚠️ Scroll revealed nothing new "
                          f"(no-effect {no_effect_scrolls}/{NO_EFFECT_SCROLL_LIMIT}).")
                    if no_effect_scrolls >= NO_EFFECT_SCROLL_LIMIT:
                        print(f"🛑 Content fully revealed; Step {current_step_num} target/option "
                              f"is not present. Raising bug.")
                        synthetic = {
                            "bug_title": f"Step {current_step_num}: requested item/option is unavailable",
                            "problem_statement": (
                                f"Scrolling revealed no additional content, so the page/panel is fully "
                                f"shown, yet the element/option required by this step is not present. "
                                f"Agent's last observation: {last_thought}"
                            ),
                            "expected_result": step_desc,
                            "actual_result": (
                                "The requested target/option does not exist among the available, "
                                "fully-revealed options."
                            ),
                        }
                        fail_out(current_step_num, step_desc, synthetic)
                        is_failed = True
                        break

            evidence_shot = page.screenshot(type="png")
            if current_step_num not in recorded_steps:
                doc.add_heading(f"Test Step-{current_step_num}: {step_desc}", level=2)
                doc.add_picture(BytesIO(evidence_shot), width=Inches(6.0))
                doc.add_paragraph("\n" + "_" * 60 + "\n")
                doc.save(report_file_path)
                recorded_steps.add(current_step_num)
                print(f"📄 Evidence logged for Step-{current_step_num}.")

            history.append({
                "action_index": action_count + 1,
                "step_target": current_step_num,
                "action": action,
                "x": ai_response.get("x"),
                "y": ai_response.get("y"),
                "coords_px": [target_x, target_y] if action in ("click", "type") else None,
                "text": ai_response.get("text") if action == "type" else None,
                "screen_changed": changed,
                "thought": last_thought,
            })

            action_count += 1
            time.sleep(0.5)

        if is_failed:
            run_status = "FAIL"
        elif action_count >= MAX_ACTIONS:
            run_status = "TIMEOUT"
            print("\n❌ Exhausted maximum actions without completion.")
            doc.add_heading("🏁 Execution Complete", level=1)
            doc.add_paragraph().add_run("Final Run Status: ").bold = True
            doc.paragraphs[-1].add_run("TIMEOUT / UNRESOLVED")
            doc.save(report_file_path)

        browser.close()

    return run_status


def parse_secrets_excel(file_path):
    """Parses horizontal column table layout matching the screenshot architecture."""
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.active
    headers = [str(c.value).strip().lower() if c.value else "" for c in ws[1]]
    try:
        user_idx = headers.index("username")
        pass_idx = headers.index("password")
    except ValueError:
        user_idx, pass_idx = 0, 1
    for row in ws.iter_rows(min_row=2, max_row=2, values_only=True):
        return {
            "username": str(row[user_idx]).strip() if row[user_idx] is not None else "",
            "password": str(row[pass_idx]).strip() if row[pass_idx] is not None else "",
        }
    return {"username": "", "password": ""}


def parse_steps_from_qa_excel(file_name):
    """Loads a true Excel workbook and parses columns into both prompt text and dictionary map."""
    wb = openpyxl.load_workbook(file_name, data_only=True)
    ws = wb.active
    headers = [cell.value for cell in ws[1]]
    try:
        step_no_idx = headers.index("Step No.")
        step_desc_idx = headers.index("Step Description")
    except ValueError:
        raise ValueError("Critical Error: Missing required columns 'Step No.' or 'Step Description' in row 1.")

    parsed_prompt_list, step_map = [], {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        raw_no, raw_desc = row[step_no_idx], row[step_desc_idx]
        step_no = str(raw_no).strip() if raw_no is not None else ""
        step_description = str(raw_desc).strip() if raw_desc is not None else ""
        if step_description and step_no and step_no not in ["0", "0.0"]:
            if step_no.endswith(".0"):
                step_no = step_no[:-2]
            parsed_prompt_list.append(f"Step {step_no}: {step_description}")
            step_map[step_no] = step_description
    return "\n".join(parsed_prompt_list), step_map


def parse_test_cases_from_qa_excel(file_name):
    """Split the workbook into SEPARATE test cases, grouped by 'Test Case ID'.

    Each row with a non-empty 'Test Case ID' starts a new test case; the numbered
    step rows beneath it (Step No. 1..N) belong to that case. Returns a list of
    dicts: {"id", "name", "objective" (prompt text), "step_map"}."""
    wb = openpyxl.load_workbook(file_name, data_only=True)
    ws = wb.active
    headers = [cell.value for cell in ws[1]]
    try:
        tc_id_idx = headers.index("Test Case ID")
        step_no_idx = headers.index("Step No.")
        step_desc_idx = headers.index("Step Description")
    except ValueError:
        raise ValueError(
            "Critical Error: need columns 'Test Case ID', 'Step No.' and 'Step Description' in row 1."
        )
    name_idx = headers.index("Test Name") if "Test Name" in headers else None

    test_cases, current = [], None
    for row in ws.iter_rows(min_row=2, values_only=True):
        tc_id = str(row[tc_id_idx]).strip() if row[tc_id_idx] is not None else ""
        step_no = str(row[step_no_idx]).strip() if row[step_no_idx] is not None else ""
        step_desc = str(row[step_desc_idx]).strip() if row[step_desc_idx] is not None else ""

        if tc_id:  # a new Test Case ID begins a new test case
            name = ""
            if name_idx is not None and row[name_idx] is not None:
                name = str(row[name_idx]).strip()
            current = {"id": tc_id, "name": name, "prompt_lines": [], "step_map": {}}
            test_cases.append(current)

        if current is None:
            continue

        if step_desc and step_no and step_no not in ("0", "0.0"):
            if step_no.endswith(".0"):
                step_no = step_no[:-2]
            current["prompt_lines"].append(f"Step {step_no}: {step_desc}")
            current["step_map"][step_no] = step_desc

    # keep only test cases that actually have steps
    return [
        {
            "id": tc["id"],
            "name": tc["name"],
            "objective": "\n".join(tc["prompt_lines"]),
            "step_map": tc["step_map"],
        }
        for tc in test_cases
        if tc["step_map"]
    ]


# --- WORKSPACE EXECUTION ---
if __name__ == "__main__":
    target_url = "https://www.snapdeal.com/"
    input_folder = "test_inputs"
    excel_file_path = os.path.join(input_folder, "test_cases_SnapDeal.xlsx")
    secrets_file_path = os.path.join(input_folder, "credentials.xlsx")

    timestamp_str = datetime.now().strftime("%Y%m%d_%H%M%S")
    run_root = os.path.join("test_reports", f"run_{timestamp_str}")
    os.makedirs(run_root, exist_ok=True)

    print("📊 Loading test metrics...")
    try:
        test_cases = parse_test_cases_from_qa_excel(excel_file_path)
        credentials_map = parse_secrets_excel(secrets_file_path)
    except FileNotFoundError as e:
        print(f"❌ Initialization Error: verify both files exist inside '{input_folder}'. Details: {e}")
        sys.exit(2)

    if not test_cases:
        print("❌ No test cases found in the Excel sheet.")
        sys.exit(2)

    print(f"📂 Execution Workspace: '{run_root}'  ({len(test_cases)} test case(s))")

    # Run every test case independently (fresh browser + own report folder).
    results = {}
    for tc in test_cases:
        tc_folder = os.path.join(run_root, tc["id"])
        os.makedirs(tc_folder, exist_ok=True)
        print("\n" + "=" * 70)
        print(f"▶️  Running {tc['id']}: {tc['name']}")
        print("=" * 70)
        status = run_vision_automation(
            target_url, tc["objective"], tc["step_map"], credentials_map, tc_folder
        )
        results[tc["id"]] = status
        print(f"🧾 {tc['id']} -> {status}")

    # --- suite summary ---
    print("\n" + "=" * 70)
    print("📋 TEST SUITE SUMMARY")
    print("=" * 70)
    for tc_id, status in results.items():
        print(f"  {'✅' if status == 'PASS' else '❌'} {tc_id}: {status}")
    print(f"\n🏁 Reports saved inside: {run_root}")

    # CI/CD gating: green only if EVERY test case passed; red if any failed.
    statuses = set(results.values())
    if statuses == {"PASS"}:
        sys.exit(0)
    elif "ERROR" in statuses:
        sys.exit(2)   # infrastructure / API problem
    else:
        sys.exit(1)   # at least one FAIL / TIMEOUT