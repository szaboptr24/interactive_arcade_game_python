import tkinter.font as tkfont
from tkinter import font as tkfont
from math import ceil
import tkinter as tk
from tkinter import messagebox
from PIL import Image, ImageTk,ImageDraw,ImageOps
import threading
import time
import random
import gspread
import subprocess, sys
from pathlib import Path
from google.oauth2.service_account import Credentials
import os, json, webview
import tempfile
import threading
import webview
import threading
from typing import Optional
# --- CEF embed (Chromium) ---
from cefpython3 import cefpython as cef
import platform
import sys
#from .tf import load_tf_rounds,start_true_false_mode,_tf_image_path,_hex_to_rgb,show_tf_question,stop_tf_timer,next_tf_question,_show_tf_result_screen
PANO_WIN = None
_WEBVIEW_STARTED = False
CEF_INITIALIZED = False
CEF_BROWSER = None
CEF_CONTAINER = None
TF_IMG_W = 640   # was 960
TF_IMG_H = 360  
current_mode=None

LOADING_MESSAGES = [
    "🎯 Good guess!",
    "🚀 Are you ready for the next one?",
    "🔥 Keep going!",
    "😎 You're doing great!",
    "🧠 Flex those brain muscles!",
    "🥇 You're on a roll!",
    "⏳ Next challenge loading..."
]

TRANSITION_MESSAGES = [
    "🎯 Good guess!", "👏 Nice one!", "🔥 Keep going!", "😎 On a roll!",
    "🤓 Brain power!", "🚀 Full speed ahead!"
]

TOPIC_ACK_MESSAGES = [
    "💡 Great choice!", "😰 Tough one!", "🔥 Let’s do this!", "🤔 Interesting pick!"
]


import json, datetime, random

# ==== TARGET SHEETS PER MODE ====
MODE_TO_LOG_SHEET = {
    "General Knowledge Quiz": "normal_quiz",
    "Rapid Quiz":            "normal_quiz",
    "Long Quiz":             "normal_quiz",
    "True or False":         "normal_quiz",         # (still Q/Ans pairs)
    "Who am I?":             "WHO_quiz",
    "GeoGuess 360":          "geoguess_maps_quiz",  # your Street View rounds from sheet "geoguess_maps"
    "Where am I?":           "geoguess_quiz",       # if you keep the image-pano variant
    "Country Sort":"Countries_quiz",
    "Put in Order":          "put_in_order_quiz",
}

# ==== SESSION STATE ====
current_quiz_session = None   # dict

def _now_iso():
    return datetime.datetime.now().isoformat(timespec="seconds")

def _rand_code(n=8):
    alphabet = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"
    return "".join(random.choice(alphabet) for _ in range(n))

def _gen_quiz_id():
    return f"Q{int(datetime.datetime.now().timestamp())}{random.randint(100,999)}"

def _ensure_ws(title):
    sh = client.open_by_key(SPREADSHEET_ID)
    try:
        ws = sh.worksheet(title)
    except Exception:
        ws = sh.add_worksheet(title=title, rows=1000, cols=10)
    # standard headers
    headers = ["quiz_id","mode","start_time","end_time","result_code","questions_json","answers_json","details_json"]
    try:
        row1 = ws.row_values(1)
        if [h.strip() for h in row1] != headers:
            ws.update("A1", [headers])
    except Exception:
        ws.update("A1", [headers])
    return ws

# ==== PUBLIC API ====
def start_quiz_session(mode: str):
    """Call right after credits are deducted and BEFORE first question UI."""
    global current_quiz_session
    target_sheet = MODE_TO_LOG_SHEET.get(mode, "normal_quiz")
    current_quiz_session = {
        "quiz_id": _gen_quiz_id(),
        "mode": mode,
        "sheet": target_sheet,
        "start": _now_iso(),
        "questions": [],   # per-question descriptors (IDs, prompts, options, etc.)
        "answers": [],     # per-question user answers
        "details": []      # per-question extra detail (borders, start snapshots, etc.)
    }

# ==== RESULT CODE / LOG CONTEXT ====
current_log_sheet = None        # e.g. "normal_quiz", "WHO_quiz", ...
current_session_id = None       # if your logger provides/returns one (optional)

def sheet_for_mode(mode: str) -> str:
    """
    Map current_mode -> quiz log sheet (as you requested).
    """
    m = (mode or "").strip()
    if m in ("GeoGuess 360", "Where am I?"):
        # you’re using build_geoguess_rounds_from_sheet() in this flow,
        # which reads 'geoguess_maps' data, so log sheet == geoguess_maps_quiz
        return "geoguess_maps_quiz"
    if m == "Who am I?":
        return "WHO_quiz"
    if m == "Country Sort":
        return "Countries_quiz"
    if m == "Put in Order":
        return "put_in_order_quiz"
    # default classic multiple-choice flows
    return "normal_quiz"

def set_current_log_context():
    """
    Call this right after start_quiz_session(current_mode).
    If start_quiz_session() returns a session id, store it.
    """
    global current_log_sheet, current_session_id
    current_log_sheet = sheet_for_mode(current_mode)
    # If your start_quiz_session() returns a session id, capture it:
    # current_session_id = start_quiz_session(...)  # <-- if applicable
    # In your code it’s called but not captured; leave as None or
    # set it inside start_quiz_session if you control that function.

def _fetch_result_code_from_log() -> Optional[str]:
    """
    Read the result_code for the *current* session from the appropriate sheet.
    Falls back to the last row’s result_code if session_id isn’t available.
    """
    try:
        ws_name = current_log_sheet or sheet_for_mode(current_mode)
        ws = client.open_by_key(SPREADSHEET_ID).worksheet(ws_name)
        rows = ws.get_all_records()
        if not rows:
            return None

        # 1) Prefer the row for the same session id (if we have one)
        if current_session_id is not None:
            sid = str(current_session_id)
            for r in reversed(rows):
                if str(r.get("session_id", "")) == sid:
                    return (r.get("result_code")
                            or r.get("Result Code")
                            or r.get("result")
                            or r.get("Result"))

        # 2) Otherwise use the last row’s result code
        last = rows[-1]
        return (last.get("result_code")
                or last.get("Result Code")
                or last.get("result")
                or last.get("Result"))
    except Exception as e:
        print(f"[Congrats] Could not fetch result_code: {e}")
        return None

def _nonempty(x) -> bool:
    return bool(str(x).strip())

def is_mcq_valid(row: dict, lang: str) -> bool:
    """
    A question is valid iff:
    - 'Question <LANG>' is non-empty
    - all 4 options ('Option A..D <LANG>') are non-empty
    - 'Correct Answer' points to one of A/B/C/D (or 1..4) and that option is non-empty
    """
    q = row.get(f"Question {lang}", "")
    opts = [row.get(f"Option {c} {lang}", "") for c in "ABCD"]
    if not (_nonempty(q) and all(_nonempty(o) for o in opts)):
        return False

    ci = parse_correct_index(row.get("Correct Answer", ""))
    # parse_correct_index returns 1..4 (defaults to 1 on bad input).
    if ci not in (1, 2, 3, 4):
        return False

    # make sure the referenced option really exists & is non-empty
    return _nonempty(opts[ci - 1])

def restart_current_mode():
    """
    Restart the *same* game mode (goes through the regular rules/cost flow).
    """
    if current_mode == "Country Sort":
        start_country_sort_mode(); return
    if current_mode == "Put in Order":
        start_history_sort_mode(); return
    if current_mode == "Who am I?":
        start_who_mode(); return
    if current_mode in ("GeoGuess 360", "Where am I?"):
        start_geoguess_mode(); return
    if current_mode == "True or False":              # <-- ADD THIS
        start_true_false_mode(); return  

    # Classic quizzes fall back to your existing start path:
    questions.clear()
    questions.extend(fetch_questions(4))
    globals()["question_index"] = 0
    show_rule_screen()


def end_quiz_session(won: bool):
    """Write one row to the mode sheet. Returns the result code (8-char or 'L')."""
    global current_quiz_session
    if not current_quiz_session:
        return None
    code = _rand_code(8) if won else "L"
    ws = _ensure_ws(current_quiz_session["sheet"])
    row = [
        current_quiz_session["quiz_id"],
        current_quiz_session["mode"],
        current_quiz_session["start"],
        _now_iso(),
        code,
        json.dumps(current_quiz_session["questions"], ensure_ascii=False),
        json.dumps(current_quiz_session["answers"],  ensure_ascii=False),
        json.dumps(current_quiz_session["details"],  ensure_ascii=False),
    ]
    # Also log to the simple-log worksheet for classic (normal_quiz) sessions
    try:
        _log_simple_session(current_quiz_session)
    except Exception as e:
        print("[LOG_SIMPLE] failed pre-append:", e)
    try:
        ws.append_row(row, value_input_option="USER_ENTERED")
    except Exception as e:
        print("[LOG] append_row failed:", e)
    finally:
        current_quiz_session = None
    return code

def _finish_and_show_win():
    """Commit a WIN row to the current sheet and show its result_code."""
    code = end_quiz_session(won=True) or "WIN"
    show_congratulations(code)

# ---- Per-question logging primitives ----
def log_q_start_normal(q_id, prompt_text, options=None, meta=None):
    """Normal/TF GK question start."""
    if not current_quiz_session: return
    current_quiz_session["questions"].append({
        "type": "normal",
        "id": q_id,
        "prompt": prompt_text,
        "options": options or [],
        "meta": meta or {}
    })

def log_q_end_normal(user_answer_index=None, user_answer_value=None, correct_index=None, correct_value=None, timed_out=False):
    if not current_quiz_session: return
    current_quiz_session["answers"].append({
        "type": "normal",
        "user_index": user_answer_index,
        "user_value": user_answer_value,
        "correct_index": correct_index,
        "correct_value": correct_value,
        "timeout": bool(timed_out),
    })
    current_quiz_session["details"].append({})  # placeholder for symmetry
    # Update per-question correct/incorrect counters in sheet
    try:
        # determine correctness when indices are available
        is_correct = False
        if correct_index is not None and user_answer_index is not None:
            try:
                is_correct = int(user_answer_index) == int(correct_index)
            except Exception:
                is_correct = str(user_answer_value).strip() == str(correct_value).strip()

        # attempt to get question id and prompt text from the questions list
        q_id = None
        q_text = ""
        try:
            if current_quiz_session.get("questions"):
                last_q = current_quiz_session["questions"][-1]
                q_id = last_q.get("id") or last_q.get("question_id")
                q_text = last_q.get("prompt") or last_q.get("question") or ""
        except Exception:
            pass

        if q_id:
            _update_question_stats(q_id, q_text, is_correct)
    except Exception as e:
        print("[STATS] update failed:", e)

def log_q_start_who(q_id, options):
    if not current_quiz_session: return
    current_quiz_session["questions"].append({
        "type": "who",
        "id": q_id,
        "prompt": "Who is this celebrity?",
        "options": list(options)
    })

def log_q_end_who(chosen_index, correct_index):
    if not current_quiz_session: return
    current_quiz_session["answers"].append({
        "type":"who","chosen_index":chosen_index,"correct_index":correct_index
    })
    current_quiz_session["details"].append({})

def log_q_start_geoguess(lat, lng, options):
    if not current_quiz_session: return
    current_quiz_session["questions"].append({
        "type":"geoguess","lat":lat,"lng":lng,"options":list(options)
    })

def log_q_end_geoguess(chosen_index, correct_index, timed_out=False):
    if not current_quiz_session: return
    current_quiz_session["answers"].append({
        "type":"geoguess","chosen_index":chosen_index,"correct_index":correct_index,"timeout":bool(timed_out)
    })
    current_quiz_session["details"].append({})

def log_q_start_sort(kind, items_list):
    """
    kind: 'countries' or 'events'
    items_list: list of country names OR event names *in the round* (start snapshot)
    """
    if not current_quiz_session: return
    current_quiz_session["questions"].append({
        "type":"sort","kind":kind,"start_items":list(items_list)
    })

def log_q_end_sort(end_slots):
    """
    end_slots: the final state of the three drop zones at end of question.
    Example: ['France','Germany', None]  -> None means EMPTY
    """
    if not current_quiz_session: return
    # Save both the answer (as order) and details (borders state)
    current_quiz_session["answers"].append({
        "type":"sort","final_order":list(end_slots)
    })
    current_quiz_session["details"].append({
        "borders_state": [s if s is not None else "EMPTY" for s in end_slots]
    })


def _ensure_question_stats_ws():
    """Ensure the Google Sheet worksheet for question stats exists and has headers.
    Returns the worksheet object.
    """
    sh = client.open_by_key(SPREADSHEET_ID)
    title = "question_stats"
    try:
        ws = sh.worksheet(title)
    except Exception:
        ws = sh.add_worksheet(title=title, rows=2000, cols=10)
        headers = ["question_id", "question_text", "correct", "incorrect"]
        try:
            ws.update("A1", [headers])
        except Exception:
            pass
    return ws


def _update_question_stats(q_id, q_text, correct: bool):
    """Increment correct/incorrect counters for a question row in `question_stats`.

    If the question_id does not exist yet, append a new row starting from zeros.
    """
    if not q_id:
        return
    try:
        ws = _ensure_question_stats_ws()
        records = ws.get_all_records()
        found = False
        for i, r in enumerate(records):
            if str(r.get("question_id", "")) == str(q_id):
                found = True
                row_idx = i + 2  # account for header row
                try:
                    corr = int(r.get("correct", 0))
                except Exception:
                    corr = 0
                try:
                    incorr = int(r.get("incorrect", 0))
                except Exception:
                    incorr = 0

                if correct:
                    corr += 1
                    try:
                        ws.update_cell(row_idx, 3, corr)
                    except Exception:
                        pass
                else:
                    incorr += 1
                    try:
                        ws.update_cell(row_idx, 4, incorr)
                    except Exception:
                        pass
                break

        if not found:
            corr = 1 if correct else 0
            incorr = 0 if correct else 1
            try:
                ws.append_row([q_id, q_text or "", corr, incorr], value_input_option="USER_ENTERED")
            except Exception:
                pass
    except Exception as e:
        print("[STATS] _update_question_stats failed:", e)


def _ensure_log_simple_ws():
    """Ensure `log_simple` worksheet exists and has basic headers."""
    sh = client.open_by_key(SPREADSHEET_ID)
    title = "log_simple"
    try:
        ws = sh.worksheet(title)
    except Exception:
        ws = sh.add_worksheet(title=title, rows=2000, cols=12)
        headers = [
            "id", "question1", "question2", "question3", "question4",
            "answer1", "answer2", "answer3", "answer4"
        ]
        try:
            ws.update("A1", [headers])
        except Exception:
            pass
    return ws


def _log_simple_session(session: dict):
    """Append a row to `log_simple` containing up to 4 generated questions and the given answers.

    This targets classic multiple-choice runs which log to `normal_quiz`.
    """
    if not session:
        return
    # only log for classic/normal quiz flows
    if (session.get("sheet") or "") != "normal_quiz":
        return
    try:
        ws = _ensure_log_simple_ws()
        qs = session.get("questions", [])
        ans = session.get("answers", [])

        q_texts = ["", "", "", ""]
        a_texts = ["", "", "", ""]

        for i in range(4):
            if i < len(qs):
                q = qs[i]
                # use prompt if present, else id
                q_texts[i] = str(q.get("prompt") or q.get("id") or "")
            if i < len(ans):
                a = ans[i]
                val = a.get("user_value") if a.get("user_value") is not None else a.get("user_index")
                a_texts[i] = str(val) if val is not None else ""

        row = [session.get("quiz_id", "")] + q_texts + a_texts
        try:
            ws.append_row(row, value_input_option="USER_ENTERED")
        except Exception as e:
            print("[LOG_SIMPLE] append failed:", e)
    except Exception as e:
        print("[LOG_SIMPLE] failed:", e)

# === CONFIGURATION ===
# Move sensitive paths/IDs into config.py so `main.py` does not contain secrets.
from config import MONEY_FILE, CREDENTIALS_FILE, SPREADSHEET_ID, GOOGLE_MAPS_API_KEY

QUESTION_TIME = 30
GAME_COST = 1
MODE_NAMES = ["Rapid Quiz","Long Quiz","Put in Order","Who am I?","Country Sort","About Us","True or False","Where am I?"]


# === GOOGLE SHEETS SETUP ===
scopes = ["https://www.googleapis.com/auth/spreadsheets"]
from google.oauth2 import service_account

# Use the service account file directly (keeps JSON loading out of main)
creds = service_account.Credentials.from_service_account_file(
    CREDENTIALS_FILE, scopes=scopes
)
client = gspread.authorize(creds)
worksheet = client.open_by_key(SPREADSHEET_ID).sheet1

# === APPLICATION STATE ===
questions = []
question_index = 0
question_data = {}
time_left = QUESTION_TIME
timer_id = None
user_credit = 0
total_spent_credits = 0
all_questions = []

# === TKINTER WINDOW ===
root = tk.Tk()
root.title("Modern Quiz Game")
root.attributes('-fullscreen', True)
root.configure(bg="#0f172a")

button_frame = tk.Frame(root, bg="#0f172a")
button_frame.place(relwidth=1, relheight=1)

# === UI ELEMENTS ===
flag_images = {
    "EN": ImageTk.PhotoImage(Image.open(r"C:\Users\Quizgame001\Desktop\apart\english.png").resize((40, 25))),
    "RO": ImageTk.PhotoImage(Image.open(r"C:\Users\Quizgame001\Desktop\apart\romanian.png").resize((40, 25))),
    "HU": ImageTk.PhotoImage(Image.open(r"C:\Users\Quizgame001\Desktop\apart\hungarian.png").resize((40, 25)))
}

# === COUNTRY-ASPECT METADATA ===
COUNTRY_IMG_DIR = "country"  # folder that holds <slug>_<suffix>.png (e.g. germany_pop.png)

ASPECT_META = {
    "Population":     {"value_key": "Population",     "suffix": "pop",  "fact_key": "Fact_Population", "unit": ""},
    "Highest Point":  {"value_key": "Highest Point",  "suffix": "high", "fact_key": "Fact_Highest",    "unit": " m"},
    "Territory":      {"value_key": "Territory",      "suffix": "ter",  "fact_key": "Fact_Territory",  "unit": " km²"},
    "GDP":            {"value_key": "GDP",            "suffix": "gdp",  "fact_key": "Fact_GDP",        "unit": ""},
}

def _slug_country(name: str) -> str:
    return str(name).strip().lower().replace(" ", "_")

def _country_category_image_path(country: str, aspect: str) -> str:
    meta = ASPECT_META.get(aspect, {})
    suf = meta.get("suffix", "misc")
    return f"{COUNTRY_IMG_DIR}/{_slug_country(country)}_{suf}.png"

def _fmt_value(aspect: str, raw) -> str:
    # Format numbers nicely; add units where it helps
    meta = ASPECT_META.get(aspect, {})
    unit = meta.get("unit", "")
    try:
        # gracefully handle strings with commas
        val = float(str(raw).replace(",", "").strip())
        # choose separators
        if abs(val) >= 1_000_000_000:
            s = f"{val:,.0f}"
        elif abs(val) >= 1_000_000:
            s = f"{val:,.0f}"
        elif abs(val) >= 1000:
            s = f"{val:,.0f}"
        else:
            # small values (like some highest points) — show with up to 2 decimals if needed
            s = f"{val:.0f}" if val.is_integer() else f"{val:.2f}"
        return s + unit
    except Exception:
        return str(raw)


selected_language = "EN"
lang_buttons = []

def set_language(lang):
    global selected_language
    selected_language = lang


# === CREDIT UI REGISTRY ===
credit_widgets = set()

def track_credit_widget(widget):
    """Register a RoundedButton that shows the current credit so it updates live."""
    credit_widgets.add(widget)
    widget.set_text(f"Current Credit: {user_credit:.2f}RON")

def _prune_credit_widgets():
    """Forget widgets that were destroyed on screen changes."""
    for w in list(credit_widgets):
        try:
            if not w.winfo_exists():
                credit_widgets.discard(w)
        except Exception:
            credit_widgets.discard(w)

def monitor_credits():
        global user_credit
        while True:
            try:
                with open(MONEY_FILE, "r", encoding="utf-8-sig") as f:
                    lines = [line.strip() for line in f if line.strip()]
                    counts = [int(line) for line in lines if line.isdigit()]
                    denominations = [1, 5, 10, 20, 50, 100, 200]
                    total = sum(c * d for c, d in zip(counts[:len(denominations)], denominations))
                    new_credit = total - total_spent_credits
                    if new_credit != user_credit:
                        user_credit = new_credit
                        root.after(0, update_credit_label)
            except Exception as e:
                print(f"Credit read error: {e}")
            time.sleep(1)

def place_language_flags():
    for btn in lang_buttons:
        btn.place_forget()
    lang_buttons.clear()
    for i, code in enumerate(flag_images):
        btn = tk.Button(root, image=flag_images[code], command=lambda l=code: set_language(l), bd=0, bg="#0f172a", activebackground="#0f172a")
        btn.image = flag_images[code]
        btn.place(relx=0.98 - i * 0.03, rely=0.03, anchor="ne")
        lang_buttons.append(btn)

# === CUSTOM ROUNDED BUTTON ===
class RoundedButton(tk.Canvas):
    def __init__(self, parent, text, command=None,
                 bg1="#6EE7B7", bg2="#3B82F6", fg="white",
                 radius=25, width=200, height=50, font_size=None):
        super().__init__(parent, width=int(width), height=int(height),
                         highlightthickness=0, bg=parent["bg"])
        self.command = command
        self.radius = int(radius)
        self.bg1, self.bg2, self.fg = bg1, bg2, fg
        self.width, self.height = int(width), int(height)
        self.font_size = font_size    # optional preferred size
        self.text_value = text
        self.rect_id = None
        self.text_id = None
        self.hover_enabled = True
        self._font = None
        self.create_rounded_button()

    def _fit_font(self):
        """Pick the largest font that fits inside the button width."""
        # start from requested size or 28% of height
        size = self.font_size or max(12, int(self.height * 0.28))
        f = tkfont.Font(family="Segoe UI", size=size, weight="bold")
        max_w = self.width - 28  # horizontal padding
        while f.measure(self.text_value) > max_w and size > 10:
            size -= 1
            f.configure(size=size)
        self._font = f
        return f

    def create_rounded_button(self):
        self.delete("all")
        self.rect_id = self.create_round_rect(2, 2, self.width - 2, self.height - 2,
                                              r=self.radius, fill=self.bg1, outline="")
        f = self._fit_font()
        self.text_id = self.create_text(self.width // 2, self.height // 2,
                                        text=self.text_value, fill=self.fg,
                                        font=f)
        self.bind("<Button-1>", lambda e: self.command() if self.command else None)
        self.bind("<Enter>", lambda e: self.on_hover(True))
        self.bind("<Leave>", lambda e: self.on_hover(False))

    def on_hover(self, entering):
        if self.hover_enabled:
            current_color = self.itemcget(self.rect_id, "fill")
            new_color = self.bg2 if entering else self.bg1
            if current_color not in ("green", "red"):
                self.itemconfig(self.rect_id, fill=new_color)

    def set_fill_color(self, color):
        if self.rect_id:
            self.itemconfig(self.rect_id, fill=color)

    def lock_color(self): self.hover_enabled = False

    def flash_border(self, color="white", flashes=6, interval=100):
        def do_flash(count):
            if count < flashes * 2:
                self.itemconfig(self.rect_id,
                                outline=(color if count % 2 == 0 else ""),
                                width=(6 if count % 2 == 0 else 0))
                self.after(interval, lambda: do_flash(count + 1))
            else:
                self.itemconfig(self.rect_id, outline=color, width=5)
        do_flash(0)

    def set_text(self, new_text):
        self.text_value = new_text
        if self.text_id:
            self._fit_font()
            self.itemconfig(self.text_id, text=new_text, font=self._font)

    def disable_hover(self): self.hover_enabled = False

    def create_round_rect(self, x1, y1, x2, y2, r=25, **kwargs):
        if r <= 0:
            return self.create_rectangle(x1, y1, x2, y2, **kwargs)
        points = [
            x1+r, y1,   x2-r, y1,   x2, y1,   x2, y1+r,
            x2, y2-r,   x2, y2,     x2-r, y2, x1+r, y2,
            x1, y2,     x1, y2-r,   x1, y1+r, x1, y1
        ]
        return self.create_polygon(points, **kwargs, smooth=True)

    def flash_color(self, color, flashes=3, interval=200):
        def do_flash(count):
            if count < flashes * 2:
                self.itemconfig(self.rect_id, fill=(color if count % 2 == 0 else self.bg1))
                self.after(interval, lambda: do_flash(count + 1))
            else:
                self.itemconfig(self.rect_id, fill=self.bg1)
        do_flash(0)



# === RULE SCREEN ===
def show_rule_screen():
    current_mode="Standard Quiz"
    clear_frame(button_frame)
    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relx=0.5, rely=0.48, anchor="center")

    title_btn = RoundedButton(
        frame,
        #text="🎮 Modern Quiz Game 🎮",
        text="General Knowledge Quiz",
        command=None,
        bg1="#1e293b",
        bg2="#334155",
        width=500,
        height=80
    )
    title_btn.pack(pady=(70, 50))

    rules_container = RoundedButton(
        frame,
        text="",
        command=None,
        bg1="#3B82F6",
        bg2="#3B82F6",
        fg="white",
        width=700,
        height=460
    )
    rules_container.pack(pady=(0, 30))

    inner_frame = tk.Frame(rules_container, bg="#3B82F6")
    inner_frame.place(relx=0.5, rely=0.5, anchor="center")

    rules_text = tk.Label(
        inner_frame,
        text=(
            "The quiz consists of 5 multiple choice questions.\n"
            "There is one single correct answer to choose.\n"
            "You have ten seconds for each question to answer.\n"
            "Once you give a wrong answer or time is up, you fail the quiz.\n"
            "Good luck!"
        ),
        font=("Segoe UI", 16),
        fg="white",
        bg="#3B82F6",
        justify="center",
        wraplength=640
    )
    rules_text.pack(pady=(10, 40))

    def start_quiz():
        global current_mode, total_spent_credits, user_credit
        global questions, question_index

        current_mode = "Rapid Quiz"  # or "General Knowledge Quiz" if you prefer

        if user_credit < GAME_COST:
            messagebox.showwarning("Insufficient Credit", "You need more credit to start the game.")
            return

        total_spent_credits += GAME_COST
        user_credit -= GAME_COST
        update_credit_label()

        # start a *fresh* session and set the log context
        start_quiz_session(current_mode)
        set_current_log_context()

        # fetch questions for this run
        questions = fetch_questions(4)   # <-- make sure this returns 4
        question_index = 0

        if not questions:
            messagebox.showerror("No Questions", "Could not load questions.")
            return

        topic = questions[0].get("Topic", "First Question")
        show_topic_countdown(topic)


    start_btn = RoundedButton(
        inner_frame,
        text=f"Start Quiz ({GAME_COST} credits)",
        command=start_quiz,
        bg1="#10B981",
        bg2="#059669",
        width=300,
        height=60
    )
    start_btn.pack(pady=(0, 40))

    return_btn = RoundedButton(
        inner_frame,
        text="Return to Menu",
        command=show_menu,
        bg1="#EF4444",
        bg2="#DC2626",
        width=300,
        height=60
    )
    return_btn.pack()

    credit_display = RoundedButton(
        frame,
        text=f"Current Credit: {user_credit:.2f}RON",
        command=None,
        bg1="#1e293b",
        bg2="#334155",
        width=400,
        height=60
    )
    credit_display.pack(pady=(30, 0))

    track_credit_widget(credit_display)

    # Hide global credit label to avoid duplicate
    credit_label.place_forget()

def show_answer_transition(next_callback):
    clear_frame(button_frame)
    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relwidth=1, relheight=1)

    num_lbl = tk.Label(
        frame,
        text="3",
        font=("Segoe UI", 160, "bold"),
        fg="white",
        bg="#0f172a"
    )
    num_lbl.place(relx=0.5, rely=0.5, anchor="center")

    def show_num(n):
        if n == 0:
            next_callback()
        else:
            num_lbl.config(text=str(n))
            frame.after(1000, lambda: show_num(n - 1))

    show_num(3)
                                           # start animation

# === GAME OVER, CONGRATS, CLEAR FRAME ===
def show_game_over():
    hide_game()
    clear_frame(button_frame)
    result_code = end_quiz_session(won=False) or "L"


    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relx=0.5, rely=0.48, anchor="center")

   # Title Label above the button
    title_label = tk.Label(
        frame,
        text="❌ GAME OVER ❌",
        font=("Segoe UI", 38, "bold"),
        fg="red",
        bg="#0f172a"
    )
    title_label.pack(pady=(120, 100))

    # Add this review button
    review_btn = RoundedButton(
        frame,
        text="🧐 Review Your Answers",
        command=show_question_review_popup,
        bg1="#fbbf24",
        bg2="#f59e0b",
        width=400,
        height=60
    )
    review_btn.pack(pady=(0, 20))



    # Restart quiz button
    def restart_quiz():
        global total_spent_credits, user_credit, question_index, questions
        if user_credit >= GAME_COST:
            total_spent_credits += GAME_COST
            user_credit -= GAME_COST
            update_credit_label()
            questions = fetch_questions(4)  # ← Refetch new questions
            question_index = 0
            show_question()
        else:
            messagebox.showwarning("Insufficient Credit", "You need more credit to restart the game.")


    def restart_same_mode():
        if current_mode == "True or False":
            start_true_false_mode()
        elif current_mode == "Who am I?":
            start_who_mode()
        elif current_mode == "Country Sort":
            start_country_sort_mode()
        elif current_mode == "Put in Order":
            start_history_sort_mode()
        elif current_mode == "GeoGuess 360":
            start_geoguess_mode()
        else:
            show_rule_screen()

    restart_btn = RoundedButton(
        frame,
        text=f"Restart Quiz ({GAME_COST} credits)",
        command=restart_same_mode,
        bg1="#10B981",
        bg2="#059669",
        width=400,
        height=60
    )
    restart_btn.pack(pady=(10, 20))

    # Return to menu
    menu_btn = RoundedButton(
        frame,
        text="Return to Game Mode Selection",
        command=show_menu,
        bg1="#3B82F6",
        bg2="#2563EB",
        width=400,
        height=60
    )
    menu_btn.pack(pady=(0, 20))

    # Contact us
    contact_btn = RoundedButton(
        frame,
        text="Something went wrong? Contact Us",
        command=lambda: messagebox.showinfo("Contact", "Please reach out to support@example.com"),
        bg1="#EF4444",
        bg2="#DC2626",
        width=400,
        height=60
    )
    contact_btn.pack(pady=(0, 120))

    # Credit info
    credit_display = RoundedButton(
        frame,
        text=f"Current Credit: {user_credit:.2f}RON",
        command=None,
        bg1="#1e293b",
        bg2="#334155",
        width=400,
        height=60
    )
    credit_display.pack()
    track_credit_widget(credit_display)


def show_question_review_popup():
    popup = tk.Toplevel(root)
    popup.title("Review Quiz")
    popup.configure(bg="#0f172a")
    popup.geometry("1000x700+450+150")  # Approx center on 1920x1080, adjust as needed
    popup.transient(root)
    popup.grab_set()

    # Frame structure
    container = tk.Frame(popup, bg="#0f172a")
    container.pack(fill="both", expand=True, padx=20, pady=20)

    # Scrollable canvas
    canvas = tk.Canvas(container, bg="#0f172a", highlightthickness=0)
    scrollbar = tk.Scrollbar(container, orient="vertical", command=canvas.yview)
    scroll_frame = tk.Frame(canvas, bg="#0f172a")

    scroll_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.create_window((0, 0), window=scroll_frame, anchor="nw")
    canvas.configure(yscrollcommand=scrollbar.set)

    canvas.pack(side="left", fill="both", expand=True)
    scrollbar.pack(side="right", fill="y")

    # Questions Review
    for idx, q in enumerate(questions[:question_index + 1]):
        user_answer = q.get("User Answer", None)
        correct = parse_correct_index(q["Correct Answer"])
        q_frame = tk.Frame(scroll_frame, bg="#1e293b", bd=2, relief="flat", padx=10, pady=10)
        q_frame.pack(padx=10, pady=10, fill="x")

        q_label = tk.Label(q_frame, text=f"{idx+1}. {q[f'Question {selected_language}']}",
                           font=("Segoe UI", 14, "bold"), bg="#1e293b", fg="white", wraplength=900, justify="left")
        q_label.pack(anchor="w", pady=(0, 10))

        for i in range(4):
            opt_text = q.get(f"Option {chr(65+i)} {selected_language}", "---")
            is_correct = (i + 1) == correct
            is_selected = (user_answer == (i + 1))
            color = "green" if is_correct else ("red" if is_selected else "white")

            opt_label = tk.Label(
                q_frame,
                text=f"{chr(65+i)}. {opt_text}",
                font=("Segoe UI", 12),
                bg="#1e293b",
                fg=color,
                anchor="w",
                justify="left",
                wraplength=850
            )
            opt_label.pack(anchor="w", padx=20)

    # Bottom Buttons
    btn_container = tk.Frame(popup, bg="#0f172a")
    btn_container.pack(pady=20)

    close_btn = RoundedButton(
        btn_container,
        text="Return to Menu",
        command=popup.destroy,
        bg1="#EF4444",
        bg2="#DC2626",
        width=300,
        height=60
    )
    close_btn.pack(side="left", padx=30)

    contact_btn = RoundedButton(
        btn_container,
        text="Contact Us",
        command=lambda: messagebox.showinfo("Contact", "Please reach out to support@example.com"),
        bg1="#fbbf24",
        bg2="#f59e0b",
        width=300,
        height=60
    )
    contact_btn.pack(side="left", padx=30)


def show_congratulations(result_code: str):
    hide_game()
    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relwidth=1, relheight=1)

    title = tk.Label(
        frame,
        text="🎉 Congratulations!",
        font=("Segoe UI", 46, "bold"),
        fg="#34d399",
        bg="#0f172a"
    )
    title.pack(pady=(80, 10))

    code_lbl = tk.Label(
        frame,
        text=f"Result code: {result_code}",
        font=("Segoe UI", 24, "bold"),
        fg="#fbbf24",
        bg="#0f172a"
    )
    code_lbl.pack(pady=(0, 30))

    btn_row = tk.Frame(frame, bg="#0f172a"); btn_row.pack(pady=(10, 20))

    restart_btn = RoundedButton(
        btn_row, text="Restart",
        command=restart_current_mode,
        bg1="#3B82F6", bg2="#2563EB",
        width=300, height=70
    )
    restart_btn.pack(side="left", padx=16)

    menu_btn = RoundedButton(
        btn_row, text="Return to Mode Selection",
        command=show_menu,
        bg1="#14B8A6", bg2="#0D9488",
        width=380, height=70
    )
    menu_btn.pack(side="left", padx=16)

    credit_pill = RoundedButton(
        frame, text=f"Current Credit: {user_credit:.2f}RON",
        command=None, bg1="#1e293b", bg2="#334155",
        width=420, height=60
    )
    credit_pill.pack(pady=(40, 0))
    track_credit_widget(credit_pill)


def clear_frame(frame):
    for widget in frame.winfo_children():
        widget.destroy()


def show_menu():
    clear_frame(button_frame)

    # --- scaling tuned for bigger, denser layout ---
    BASE_W, BASE_H = 1920, 1080
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    scale_base = min(sw / BASE_W, sh / BASE_H)

    # Make everything larger than before and clamp it
    UI_DENSITY = 1.12          # > 1.0 = bigger buttons
    MIN_SCALE, MAX_SCALE = 0.80, 1.28
    scale = max(MIN_SCALE, min(MAX_SCALE, scale_base * UI_DENSITY))

    # Title
    title_label = tk.Label(
        button_frame, text="Select a Game Mode",
        font=("Segoe UI", int(38 * scale), "bold"),
        fg="#f8fafc", bg="#0f172a"
    )
    title_label.pack(pady=int(28 * scale))

    place_language_flags()

    # --- shrink gaps by pulling tiles toward center (less whitespace) ---
    tiles = sum(rows, [])
    center_x = 0.5
    center_y = sum(t[1] for t in tiles) / len(tiles)  # avg of your relies

    GAP_SHRINK_X = 0.90   # 0.90 = 10% closer to center horizontally
    GAP_SHRINK_Y = 0.92   # 0.92 = 8% closer vertically

    def shrink_rel(v, center, factor):
        return center + (v - center) * factor

    # Fit text inside each button
    def fit_font_size(text, px_w, px_h):
        fs = max(12, int(px_h * 0.36))  # slightly larger text because buttons are bigger
        pad = max(14, int(px_w * 0.06))
        f = tkfont.Font(family="Segoe UI", size=fs, weight="bold")
        while f.measure(text) > px_w - pad and fs > 10:
            fs -= 1
            f.configure(size=fs)
        return fs

    radius = max(12, int(26 * scale))

    for i, (relx, rely, w, h) in enumerate(tiles):
        if i >= len(MODE_NAMES):
            break

        # Larger buttons + reduced gaps
        relx_tight = shrink_rel(relx, center_x, GAP_SHRINK_X)
        rely_tight = shrink_rel(rely, center_y, GAP_SHRINK_Y)

        w_scaled = int(w * scale)
        h_scaled = int(h * scale)
        fs = fit_font_size(MODE_NAMES[i], w_scaled, h_scaled)

        bg1, bg2 = colors[i % len(colors)]
        btn = RoundedButton(
            button_frame,
            text=MODE_NAMES[i],
            command=lambda i=i: on_mode_click(i),
            bg1=bg1, bg2=bg2,
            width=w_scaled, height=h_scaled,
            radius=radius,
            font_size=fs,
        )
        btn.place(relx=relx_tight, rely=rely_tight, anchor="center")

    # footer credit
    credit_label.place(relx=0.5, rely=0.94, anchor="center")
    game_frame.pack_forget()


def _on_close():
    try:
        if _SV_PROC and _SV_PROC.poll() is None:
            _SV_PROC.terminate()
    except Exception:
        pass
    try:
        _destroy_cef_view()
    except Exception:
        pass
    _shutdown_cef()
    root.destroy()

root.protocol("WM_DELETE_WINDOW", _on_close)  # ensure this is called after the final definition



def hide_menu():
    clear_frame(button_frame)
    credit_label.place_forget()


def show_loading_screen(next_callback):
    clear_frame(button_frame)
    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relx=0.5, rely=0.48, anchor="center")

    message = random.choice(LOADING_MESSAGES)

    msg_label = tk.Label(
        frame,
        text=message,
        font=("Segoe UI", 28, "bold"),
        fg="#fbbf24",
        bg="#0f172a"
    )
    msg_label.pack(pady=40)

    # Animated loading dots
    loading_label = tk.Label(
        frame,
        text="Loading",
        font=("Segoe UI", 24, "bold"),
        fg="#60a5fa",
        bg="#0f172a"
    )
    loading_label.pack(pady=10)

    def animate_dots(count=0):
        dots = "." * (count % 4)
        loading_label.config(text=f"Loading{dots}")
        frame.after(500, lambda: animate_dots(count + 1))

    animate_dots()

    frame.after(4000, next_callback)  # Wait 4 seconds then call next screen

def parse_correct_index(val):
    """
    Accepts 'A'/'B'/'C'/'D' or '1'/'2'/'3'/'4' (or int).
    Returns 1..4. Falls back to 1 on anything unexpected.
    """
    s = str(val).strip().upper()
    if s in ("A", "B", "C", "D"):
        return "ABCD".index(s) + 1
    try:
        n = int(s)
        return n if 1 <= n <= 4 else 1
    except Exception:
        return 1

def show_game():
    hide_menu()
    game_frame.pack(fill="both", expand=True)
    place_language_flags()

def hide_game():
    game_frame.pack_forget()

# === MAIN QUIZ FUNCTIONS ===
def fetch_questions(count):
    global all_questions
    global question_fetch_cursor
    try:
        if not all_questions:
            values = worksheet.get("A:H")

            headers = values[0]
            rows = values[1:]

            all_questions = []
            for row in rows:
                if not any(str(cell).strip() for cell in row):
                    continue

                row = row + [""] * (len(headers) - len(row))
                record = dict(zip(headers, row))
                all_questions.append(record)

        lang = selected_language

        # deterministic pool of valid MCQs for the current language (preserve sheet order)
        valid_pool = [q for q in all_questions if is_mcq_valid(q, lang)]
        if not valid_pool:
            print(f"[MCQ] No valid questions for language {lang}.")
            return []

        # Ensure cursor exists
        try:
            question_fetch_cursor
        except NameError:
            question_fetch_cursor = 0

        selected = []
        pool_len = len(valid_pool)

        # If count >= pool_len, return the next `count` items cycling through the pool
        start = question_fetch_cursor % pool_len
        i = 0
        while len(selected) < count and pool_len > 0:
            idx = (start + i) % pool_len
            selected.append(valid_pool[idx])
            i += 1

        # advance the global cursor so next call continues where we left off
        question_fetch_cursor = (start + i) % pool_len if pool_len else 0

        return selected[:count]

    except Exception as e:
        print(f"Error fetching questions: {e}")
        return []

def update_timer():
    timer_label.config(text=f"Time left: {time_left}s")

def start_timer():
    global timer_id
    def countdown():
        global time_left
        time_left -= 1
        update_timer()
        if time_left <= 0:
            disable_answers()
            correct = parse_correct_index(question_data['Correct Answer'])
            for i, btn in enumerate(answer_buttons):
                if i + 1 == correct:
                    btn.set_fill_color("green")
            root.after(2000, show_game_over)
        else:
            global timer_id
            timer_id = root.after(1000, countdown)
    timer_id = root.after(1000, countdown)

def stop_timer():
    global timer_id
    if timer_id:
        root.after_cancel(timer_id)

def disable_answers():
    for btn in answer_buttons:
        btn.command = None

def check_answer(index):
    stop_timer()
    questions[question_index]["User Answer"] = index
    correct = parse_correct_index(question_data['Correct Answer'])
        # end log
    user_val    = question_data.get(f'Option {chr(64+index)} {selected_language}', '')
    correct_val = question_data.get(f'Option {chr(64+correct)} {selected_language}', '')
    log_q_end_normal(
        user_answer_index=index,
        user_answer_value=user_val,
        correct_index=correct,
        correct_value=correct_val,
        timed_out=False
    )

    disable_answers()

    for i, btn in enumerate(answer_buttons):
        if i + 1 == correct:
            btn.set_fill_color("green")
            btn.flash_border("green")
        elif i + 1 == index:
            btn.set_fill_color("red")
            btn.flash_border("red")
        btn.lock_color()

    if index != correct:
        root.after(2000, show_game_over)
    else:
        root.after(2000, next_question)


def show_topic_countdown(topic):
    clear_frame(button_frame)
    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relwidth=1, relheight=1)

    ack_msg = random.choice(TOPIC_ACK_MESSAGES)
    topic_lbl = tk.Label(frame, text=topic, font=("Segoe UI", 60, "bold"),
                         fg="#34d399", bg="#0f172a")
    topic_lbl.pack(pady=(60, 10))

    ack_lbl = tk.Label(frame, text=ack_msg, font=("Segoe UI", 32, "bold"),
                       fg="#fbbf24", bg="#0f172a")
    ack_lbl.pack(pady=(0, 40))

    num_lbl = tk.Label(frame, text="", font=("Segoe UI", 180, "bold"),
                       fg="white", bg="#0f172a")
    num_lbl.pack()

    def pulse(number, phase=0):
        if phase >= 10:                                # 10×20 ms = 200 ms pulse
            num_lbl.config(font=("Segoe UI", 180, "bold"))
            return
        size = 180 + (20 if phase % 2 == 0 else 0)    # grow / shrink
        num_lbl.config(font=("Segoe UI", size, "bold"))
        frame.after(20, lambda: pulse(number, phase+1))

    def show_num(n):
        if n == -1:
            num_lbl.config(text="GO!")
            pulse("GO")
            frame.after(600, show_question)            # start quiz again
        else:
            num_lbl.config(text=str(n))
            pulse(n)
            frame.after(1000, lambda: show_num(n-1))

    show_num(3)                                       # kick-off



def next_question():
    global question_index
    question_index += 1
    if question_index >= len(questions):
        # Player WON — commit the session and show the FRESH code we just wrote
        fresh_code = end_quiz_session(won=True) or "WIN"
        show_congratulations(fresh_code)
        return

    # Otherwise continue with a topic countdown, then the next question
    topic = questions[question_index].get('Topic', 'Next Question')
    show_topic_countdown(topic)


def flash_color(self, color, flashes=3, interval=200):
    def do_flash(count):
        if count < flashes * 2:
            new_color = color if count % 2 == 0 else self.bg1
            self.itemconfig(self.rect_id, fill=new_color)
            self.after(interval, lambda: do_flash(count + 1))
        else:
            self.itemconfig(self.rect_id, fill=self.bg1)  # Restore default color

    do_flash(0)

RoundedButton.flash_color = flash_color



def show_question():
    global question_data, time_left, timer_id, answer_buttons
    if question_index >= len(questions):
        _finish_and_show_win(); return

    time_left = QUESTION_TIME
    clear_frame(button_frame)

    # Reset answer_buttons
    answer_buttons = []

    game_frame = tk.Frame(button_frame, bg="#0f172a")
    game_frame.place(relwidth=1, relheight=1)


    # Title
    title_btn = RoundedButton(
        game_frame,
        text="General Knowledge Quiz",
        command=None,
        bg1="#1e293b",
        bg2="#334155",
        width=500,
        height=80
    )
    title_btn.pack(pady=(70, 30))  # Moved down slightly

    # Timer
    timer_display = RoundedButton(
        game_frame,
        text=f"Time left: {time_left}s | Question {question_index + 1}/{len(questions)}",
        command=None,
        bg1="#f59e0b",
        bg2="#f59e0b",
        fg="white",
        width=400,
        height=60
    )
    timer_display.pack(pady=20)

    # Question
    question_data = questions[question_index]
    # after: question_data = questions[question_index]
    q_txt = question_data.get(f'Question {selected_language}', 'Missing question')
    q_id  = question_data.get("ID", f"row{question_index+1}")  # fallback
    # record start
    log_q_start_normal(q_id, q_txt, options=[
        question_data.get(f'Option A {selected_language}',''),
        question_data.get(f'Option B {selected_language}',''),
        question_data.get(f'Option C {selected_language}',''),
        question_data.get(f'Option D {selected_language}',''),
    ])

    question_label = tk.Label(
        game_frame,
        text=question_data.get(f'Question {selected_language}', 'Missing question'),
        font=("Segoe UI", 20, "bold"),
        fg="white",
        bg="#0f172a",
        wraplength=900
    )
    question_label.pack(pady=30)

    # Answer grid
    grid_frame = tk.Frame(game_frame, bg="#0f172a")
    grid_frame.pack(pady=10)

    def make_answer_button(i):
        return RoundedButton(
            grid_frame,
            text=question_data.get(f'Option {chr(65+i)} {selected_language}', '---'),
            command=lambda idx=i: check_answer(idx + 1),
            bg1="#3B82F6",
            bg2="#2563EB",
            width=600,
            height=105
        )

    for i in range(4):
        row = i // 2
        col = i % 2
        btn = make_answer_button(i)
        btn.grid(row=row, column=col, padx=30, pady=20)
        answer_buttons.append(btn)  # << Store the button


    # Credit display
    credit_display = RoundedButton(
        game_frame,
        text=f"Current Credit: {user_credit:.2f}RON",
        command=None,
        bg1="#1e293b",
        bg2="#334155",
        width=400,
        height=60
    )
    credit_display.pack(pady=(60, 20))  # Moved down more
    track_credit_widget(credit_display)

    # Timer update
    def update_timer_display():
        timer_display.set_text(f"Time left: {time_left}s | Question {question_index + 1}/{len(questions)}")


    def countdown():
        global time_left, timer_id
        time_left -= 1
        update_timer_display()
        if time_left <= 0:
            disable_answers()
            # timeout end log
            correct = parse_correct_index(question_data['Correct Answer'])
            correct_val = question_data.get(f'Option {chr(64+correct)} {selected_language}', '')
            log_q_end_normal(
                user_answer_index=None,
                user_answer_value=None,
                correct_index=correct,
                correct_value=correct_val,
                timed_out=True
            )

            questions[question_index]["User Answer"] = None
            correct = parse_correct_index(question_data['Correct Answer'])
            for i, btn in enumerate(answer_buttons):
                if i + 1 == correct:
                    btn.set_fill_color("green")
                    btn.flash_border("green")
                btn.lock_color()
            root.after(2000, show_game_over)
        else:
            timer_id = root.after(1000, countdown)

    update_timer_display()
    if timer_id:
        root.after_cancel(timer_id)
    timer_id = root.after(1000, countdown)


# ===================== COUNTRY SORT FULL GAME =====================

# State for country sort game
country_rounds = []
country_index = 0
country_current = None

def start_country_sort_mode():
    global current_mode
    """Rules screen (same style as standard) then start the country sort game."""
    current_mode="Country Sort"
    clear_frame(button_frame)
    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relx=0.5, rely=0.48, anchor="center")

    title_btn = RoundedButton(
        frame,
        text="Country Sort",
        command=None,
        bg1="#1e293b",
        bg2="#334155",
        width=500,
        height=80
    )
    title_btn.pack(pady=(70, 50))

    rules_container = RoundedButton(
        frame, text="", command=None,
        bg1="#3B82F6", bg2="#3B82F6", fg="white",
        width=700, height=420
    )
    rules_container.pack(pady=(0, 30))

    inner = tk.Frame(rules_container, bg="#3B82F6")
    inner.place(relx=0.5, rely=0.5, anchor="center")

    lbl = tk.Label(
        inner,
        text=(
            "You’ll get 4 rounds.\n"
            "Each round: drag the 3 country flags into the boxes\n"
            "sorted by the shown metric (descending).\n"
            f"You have {QUESTION_TIME} seconds per round. A wrong order or timeout ends the game.\n"
            "Get all rounds correct to win. Good luck!"
        ),
        font=("Segoe UI", 16), fg="white", bg="#3B82F6",
        justify="center", wraplength=640
    )
    lbl.pack(pady=(10, 40))

    def start_game():
        global total_spent_credits, user_credit, country_rounds, country_index
        if user_credit < GAME_COST:
            messagebox.showwarning("Insufficient Credit", "You need more credit to start the game.")
            return
        total_spent_credits += GAME_COST
        user_credit -= GAME_COST
        update_credit_label()
        start_quiz_session(current_mode)
        set_current_log_context()
        country_rounds = build_country_rounds(4)  # 4 rounds, 3 flags each
        country_index = 0
        show_country_topic_countdown(country_rounds[country_index]["title"])

    start_btn = RoundedButton(
        inner, text=f"Start ({GAME_COST} credits)",
        command=start_game, bg1="#10B981", bg2="#059669",
        width=300, height=60
    )
    start_btn.pack(pady=(0, 40))

    return_btn = RoundedButton(
        inner, text="Return to Menu",
        command=show_menu, bg1="#EF4444", bg2="#DC2626",
        width=300, height=60
    )
    return_btn.pack()

    credit_display = RoundedButton(
        frame, text=f"Current Credit: {user_credit:.2f}RON",
        command=None, bg1="#1e293b", bg2="#334155",
        width=400, height=60
    )
    credit_display.pack(pady=(30, 0))
    track_credit_widget(credit_display)

    # hide global footer credit (menu shows it again)
    credit_label.place_forget()


def build_country_rounds(count):
    """Make rounds: pick 3 random countries + random aspect, compute correct order."""
    aspects = ["GDP", "Territory", "Population", "Highest Point"]
    try:
        sheet = client.open_by_key(SPREADSHEET_ID).worksheet("Countries")
        data = sheet.get_all_records()
    except Exception as e:
        print(f"Error reading countries sheet: {e}")
        data = []

    rounds = []
    if len(data) < 3:
        return rounds

    def to_num(v):
        try:
            return float(str(v).replace(",", "").strip())
        except:
            return float("-inf")

    for _ in range(count):
        sel = random.sample(data, 3)         # ← three countries per round
        aspect = random.choice(aspects)
        order = sorted(sel, key=lambda c: to_num(c[aspect]), reverse=True)
        rounds.append({
            "aspect": aspect,
            "selected": sel,
            "correct_names": [c["Country"] for c in order],
            "title": f"Sort by {aspect} (Descending)"
        })
    return rounds

def _init_cef_once():
    global CEF_INITIALIZED
    if CEF_INITIALIZED:
        return
    settings = {
        "multi_threaded_message_loop": False,   # we drive loop from Tk
        "context_menu": {"enabled": False},
    }
    cef.Initialize(settings=settings)
    CEF_INITIALIZED = True
    _pump_cef()

def _pump_cef():
    # drive CEF from Tk’s event loop
    cef.MessageLoopWork()
    root.after(10, _pump_cef)

def _shutdown_cef():
    try:
        cef.Shutdown()
    except Exception:
        pass


def _create_cef_view(parent_frame):
    """Create (or reparent) the CEF browser into a Tk frame."""
    global CEF_BROWSER, CEF_CONTAINER
    _init_cef_once()
    CEF_CONTAINER = parent_frame

    # Native window handle of the Tk frame
    embed_handle = CEF_CONTAINER.winfo_id()

    window_info = cef.WindowInfo()
    window_info.SetAsChild(embed_handle, [0, 0, CEF_CONTAINER.winfo_width(), CEF_CONTAINER.winfo_height()])
    CEF_BROWSER = cef.CreateBrowserSync(window_info=window_info, url="about:blank")

    # keep browser sized with frame
    def _on_resize(event):
        if CEF_BROWSER:
            CEF_BROWSER.SetBounds(0, 0, event.width, event.height)
    CEF_CONTAINER.bind("<Configure>", _on_resize)

def _destroy_cef_view():
    global CEF_BROWSER
    if CEF_BROWSER:
        try:
            CEF_BROWSER.CloseBrowser(True)
        except Exception:
            pass
        CEF_BROWSER = None



def show_country_topic_countdown(topic):
    clear_frame(button_frame)
    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relwidth=1, relheight=1)

    ack_msg = random.choice(TOPIC_ACK_MESSAGES)
    topic_lbl = tk.Label(frame, text=topic, font=("Segoe UI", 60, "bold"),
                         fg="#34d399", bg="#0f172a")
    topic_lbl.pack(pady=(60, 10))

    ack_lbl = tk.Label(frame, text=ack_msg, font=("Segoe UI", 32, "bold"),
                       fg="#fbbf24", bg="#0f172a")
    ack_lbl.pack(pady=(0, 40))

    num_lbl = tk.Label(frame, text="", font=("Segoe UI", 180, "bold"),
                       fg="white", bg="#0f172a")
    num_lbl.pack()

    def pulse(phase=0):
        if phase >= 10:
            num_lbl.config(font=("Segoe UI", 180, "bold"))
            return
        size = 180 + (20 if phase % 2 == 0 else 0)
        num_lbl.config(font=("Segoe UI", size, "bold"))
        frame.after(20, lambda: pulse(phase+1))

    def show_num(n):
        if n == -1:
            num_lbl.config(text="GO!")
            pulse(0)
            frame.after(600, show_country_round)  # <— go to the COUNTRY ROUND
        else:
            num_lbl.config(text=str(n))
            pulse(0)
            frame.after(1000, lambda: show_num(n-1))

    show_num(3)




if not GOOGLE_MAPS_API_KEY:
    # You can hardcode a fallback here if you want:
    # GOOGLE_MAPS_API_KEY = "YOUR_KEY_HERE"
    print("[GeoGuess] WARNING: GOOGLE_MAPS_API_KEY is not set. Street View will fail to load.")


# ---- CEF helpers (use your existing ones if already defined) ----
def _init_cef_once():
    global CEF_INITIALIZED
    if CEF_INITIALIZED:
        return
    settings = {
        "multi_threaded_message_loop": False,
        "context_menu": {"enabled": False},
    }
    cef.Initialize(settings=settings)
    CEF_INITIALIZED = True
    _pump_cef()

def _pump_cef():
    cef.MessageLoopWork()
    root.after(10, _pump_cef)

def _shutdown_cef():
    try:
        cef.Shutdown()
    except Exception:
        pass

def _create_cef_view(parent_frame):
    """Create (or reparent) the CEF browser into a Tk frame."""
    global CEF_BROWSER, CEF_CONTAINER
    _init_cef_once()
    CEF_CONTAINER = parent_frame
    embed_handle = CEF_CONTAINER.winfo_id()
    window_info = cef.WindowInfo()
    window_info.SetAsChild(embed_handle, [0, 0, CEF_CONTAINER.winfo_width(), CEF_CONTAINER.winfo_height()])
    CEF_BROWSER = cef.CreateBrowserSync(window_info=window_info, url="about:blank")

    def _on_resize(event):
        if CEF_BROWSER:
            CEF_BROWSER.SetBounds(0, 0, event.width, event.height)
    CEF_CONTAINER.bind("<Configure>", _on_resize)

def _destroy_cef_view():
    global CEF_BROWSER
    if CEF_BROWSER:
        try:
            CEF_BROWSER.CloseBrowser(True)
        except Exception:
            pass
        CEF_BROWSER = None


import http.server, socketserver, threading, time
from pathlib import Path
import tempfile

_HTTPD = None
_HTTP_PORT = None
_HTTP_ROOT = Path(tempfile.gettempdir()) / "geoguess_http"








APP_BG = "#0f172a"  # your window/bg color

def cover_and_round(src: Image.Image, box_w: int, box_h: int, *,
                    radius: int = 26, bg_hex: str = APP_BG) -> Image.Image:
    """
    Scale+crop the image to completely FILL (box_w x box_h) (like CSS object-fit: cover),
    then apply rounded corners and composite on a solid background (no alpha).
    Returns an RGB image ready for ImageTk.PhotoImage (no black corners).
    """
    # 1) cover fit (crop) — no letterboxing
    img = ImageOps.fit(src, (box_w, box_h), method=Image.LANCZOS)

    # 2) rounded mask
    mask = Image.new("L", (box_w, box_h), 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, box_w, box_h), radius=radius, fill=255)

    # 3) composite on solid bg (no alpha so Tk won't show black)
    bg = Image.new("RGB", (box_w, box_h), bg_hex)
    bg.paste(img, (0, 0), mask)
    return bg

import os

def safe_name(text):
    return str(text).strip().replace(" ", "_")

def _country_category_image_path(country, aspect):
    filename = f"{safe_name(country)}_{safe_name(aspect)}.png"
    return os.path.join(r"C:\Users\Quizgame001\Desktop\apart\country", filename)

def _render_country_explanations(
    *,
    canvas: tk.Canvas,
    centers,
    top_y,
    aspect,
    selected_records,
    name_to_val,
    drop_contents
):
    # keep Tk image references alive
    if not hasattr(canvas, "_card_img_refs"):
        canvas._card_img_refs = []

    # Card geometry FIRST (so we can use it below)
    CARD_W, CARD_H = 360, 330
    RADIUS = 18

    # --- screen-aware vertical placement (clamped) ---
    DESIRED_GAP_BELOW_ZONES = 22   # space between drop-zones and cards
    RESERVED_BOTTOM = 170          # keep for footer/credit
    SLIDE_EXTRA = 90         # start a bit lower, then slide up

    canvas.update_idletasks()
    H = canvas.winfo_height() or root.winfo_screenheight()

    candidate_center_y = top_y + DESIRED_GAP_BELOW_ZONES
    max_center_y = H - RESERVED_BOTTOM - (CARD_H // 2)
    min_center_y = 100 + (CARD_H // 2)

    # clamp where the cards will rest
    rest_center_y = max(min_center_y, min(candidate_center_y, max_center_y))
    # start a bit lower so they can slide up
    start_center_y = min(rest_center_y + SLIDE_EXTRA, max_center_y + SLIDE_EXTRA)

    meta = ASPECT_META.get(aspect, {})
    fact_key = meta.get("fact_key")
    unit_fmt = lambda c: _fmt_value(aspect, name_to_val.get(c, ""))

    # names in user's order; fill Nones
    names = drop_contents[:]
    for i, n in enumerate(names):
        if n is None:
            names[i] = str(selected_records[i].get("Country"))

    cards = []
    for cx, name in zip(centers, names):
        # card positioned using the animated start Y (center-based)
        x1 = cx - CARD_W // 2
        y1 = start_center_y - CARD_H // 2
        x2 = cx + CARD_W // 2
        y2 = start_center_y + CARD_H // 2

        # rounded card background
        def rounded_rect(x1, y1, x2, y2, r=RADIUS, **kw):
            pts = [
                x1+r, y1,   x2-r, y1,   x2, y1,   x2, y1+r,
                x2, y2-r,   x2, y2,     x2-r, y2, x1+r, y2,
                x1, y2,     x1, y2-r,   x1, y1+r, x1, y1
            ]
            return canvas.create_polygon(pts, smooth=True, **kw)

        bg_id = rounded_rect(x1, y1, x2, y2, r=RADIUS, fill="#1e293b", outline="")

        # --- vertical layout: VALUE (top), IMAGE (middle), FACT (bottom) ---
        PAD_TOP     = 16
        VAL_H       = 24
        GAP_VAL_IMG = 28
        GAP_IMG_DESC= 32   # was 24 → more space above the text
        PAD_BOTTOM  = 28   # was 16 → more space at the bottom

        max_img_box = CARD_H - (PAD_TOP + VAL_H + GAP_VAL_IMG + GAP_IMG_DESC + PAD_BOTTOM)
        IMG_BOX = max(120, min(180, max_img_box))  # cap at 180 so text never gets squeezed

        # value
        val_id = canvas.create_text(
            (x1 + x2) // 2, y1 + PAD_TOP,
            text=unit_fmt(name),
            fill="#facc15",
            font=("Segoe UI", 18, "bold"),
            anchor="n"
        )

        # image
        img_top_y = y1 + PAD_TOP + VAL_H + GAP_VAL_IMG
        img_cx = (x1 + x2) // 2
        img_cy = img_top_y + IMG_BOX // 2

        try:
            from PIL import Image
            img_path = _country_category_image_path(name, aspect)
            src = Image.open(img_path).convert("RGB")
            prepared = cover_and_round(src, IMG_BOX, IMG_BOX, radius=16, bg_hex="#1e293b")
        except Exception:
            from PIL import Image, ImageDraw
            prepared = Image.new("RGB", (IMG_BOX, IMG_BOX), (45, 55, 72))
            d = ImageDraw.Draw(prepared)
            d.text((10, IMG_BOX // 2 - 10), "N/A", fill=(240, 240, 240))

        ph = ImageTk.PhotoImage(prepared)
        canvas._card_img_refs.append(ph)
        img_id = canvas.create_image(img_cx, img_cy, image=ph)

        # fact/description
        rec = next((r for r in selected_records if str(r.get("Country")) == name), {})
        fact_text = str(rec.get(fact_key, "")).strip() if fact_key else ""
        if not fact_text:
            fact_text = " "

        desc_top_y = img_cy + IMG_BOX // 2 + GAP_IMG_DESC
        fact_id = canvas.create_text(
            (x1 + x2) // 2, desc_top_y,
            text=fact_text,
            fill="#e5e7eb",
            font=("Segoe UI", 11),
            width=CARD_W - 2 * 16,
            anchor="n",
            justify="center"
        )

        cards.append((bg_id, val_id, img_id, fact_id))

    # --- slide-up animation from start_center_y to rest_center_y ---
    target_dy = -(start_center_y - rest_center_y)
    steps = 16
    per = int(target_dy / steps) if steps else target_dy
    remainder = target_dy - steps * per

    def step(k=0):
        for ids in cards:
            for _id in ids:
                canvas.move(_id, 0, per)
        if k < steps:
            canvas.after(16, step, k + 1)
        else:
            if remainder:
                for ids in cards:
                    for _id in ids:
                        canvas.move(_id, 0, remainder)

    step()



def show_country_round():
    """Draw one sorting round (3 flags) with timer, Clear + Check Answer buttons, credit display.
       On result, title/timer float out, flags+zones+chevrons lift up, and explanation cards slide in below.
    """
    global country_current, time_left, timer_id

    # ---------- helpers ----------
    def to_num(v):
        try:
            return float(str(v).replace(",", "").strip())
        except:
            return float("-inf")

    # ---------- round data ----------
    country_current = country_rounds[country_index]
    sel       = list(country_current["selected"])
    sort_key  = country_current["aspect"]
    name_to_val = { str(c["Country"]): to_num(c.get(sort_key, "")) for c in sel }
    log_q_start_sort(kind="countries", items_list=[str(c["Country"]) for c in sel])
    # ---------- layout / canvas ----------
    clear_frame(button_frame)
    canvas = tk.Canvas(button_frame, bg="#0f172a", highlightthickness=0)
    canvas.place(relwidth=1, relheight=1)
    canvas._flag_photo_refs = []  # keep images alive

    W = root.winfo_screenwidth()
    H = root.winfo_screenheight()

    # Title
    title_lbl = tk.Label(
        canvas, text=f"Sort by {sort_key} (Descending)",
        font=("Segoe UI", 36, "bold"), fg="#facc15", bg="#0f172a"
    )
    title_id = canvas.create_window(W // 2, 70, window=title_lbl, anchor="n")

    # Timer
    timer_display = RoundedButton(
        canvas,
        text=f"Time left: {QUESTION_TIME}s | Round {country_index + 1}/{len(country_rounds)}",
        command=None, bg1="#f59e0b", bg2="#f59e0b", fg="white",
        width=520, height=60
    )
    timer_id_win = canvas.create_window(W // 2, 190, window=timer_display)

    # ---------- geometry ----------
    FLAG_W, FLAG_H = 240, 144
    NAME_PAD = 18
    BORDER_W = 4

    # ---------- geometry ----------
    # was: row1_y = int(H * 0.45); row2_y = int(H * 0.68)
    row1_y = int(H * 0.40)   # drop zones slightly higher
    row2_y = int(H * 0.63)   # flags follow


    gap = (W - 3 * FLAG_W) // 4
    centers_x = [int(gap + FLAG_W/2 + i*(FLAG_W + gap)) for i in range(3)]

    # ---------- drop zones + chevrons ----------
    drop_zones = []
    chevrons = []
    drop_contents = [None, None, None]

    def mk_zone(cx, cy):
        x1, y1 = cx - FLAG_W/2, cy - FLAG_H/2
        x2, y2 = cx + FLAG_W/2, cy + FLAG_H/2
        return canvas.create_rectangle(x1, y1, x2, y2, outline="#facc15", width=BORDER_W)

    for i, cx in enumerate(centers_x):
        drop_zones.append(mk_zone(cx, row1_y))
        if i < 2:
            ch = canvas.create_text((cx + centers_x[i+1])//2, row1_y, text=">>",
                                    fill="white", font=("Segoe UI", 26, "bold"))
            chevrons.append(ch)

    # ---------- draggable groups ----------
    drag_items, occupied_by = {}, [None, None, None]
    groups = []
    BASE_OUTLINE = "#facc15"

    def reset_zone_borders():
        for z in drop_zones:
            canvas.itemconfig(z, outline=BASE_OUTLINE, width=4)

    def glow_zone(i, color):
        canvas.itemconfig(drop_zones[i], outline=color, width=6)

    def register_group(img_id, rec, txt_id=None, rect_id=None):
        rec["img_id"] = img_id
        rec["txt_id"] = txt_id
        rec["rect_id"] = rect_id
        drag_items[img_id] = rec
        if txt_id is not None:
            drag_items[txt_id] = rec
        if rect_id is not None:
            drag_items[rect_id] = rec
        groups.append(rec)

    def flag_path_for(country): return f"C:\\Users\\Quizgame001\\Desktop\\apart\\{country}.png"

    def create_flag(country, cx, cy):
        try:
            img = Image.open(flag_path_for(country)).resize((FLAG_W, FLAG_H), Image.LANCZOS)
            ph = ImageTk.PhotoImage(img)
            canvas._flag_photo_refs.append(ph)
            img_id = canvas.create_image(cx, cy, image=ph, anchor="center")
            txt_id = canvas.create_text(cx, cy + FLAG_H/2 + NAME_PAD,
                                        text=country, fill="white",
                                        font=("Segoe UI", 16, "bold"))
            rec = {"country": country, "home_pos": (cx, cy), "is_box": False}
            register_group(img_id, rec, txt_id=txt_id)
            return img_id
        except Exception:
            x1, y1 = cx - FLAG_W/2, cy - FLAG_H/2
            x2, y2 = cx + FLAG_W/2, cy + FLAG_H/2
            rect = canvas.create_rectangle(x1, y1, x2, y2,
                                           fill="#2563EB", outline="#3B82F6", width=BORDER_W)
            txt_id = canvas.create_text(cx, cy + FLAG_H/2 + NAME_PAD,
                                        text=country, fill="white",
                                        font=("Segoe UI", 16, "bold"))
            rec = {"country": country, "home_pos": (cx, cy), "is_box": True}
            register_group(rect, rec, txt_id=txt_id, rect_id=rect)
            return rect

    random.shuffle(sel)
    _ = [create_flag(str(c["Country"]), cx, row2_y) for cx, c in zip(centers_x, sel)]

    # ---------- drag logic ----------
    drag_state = {"id": None, "dx": 0, "dy": 0}

    def group_center(rec):
        if rec.get("is_box"):
            x1, y1, x2, y2 = canvas.coords(rec["rect_id"])
            return (x1 + x2) / 2, (y1 + y2) / 2
        return canvas.coords(rec["img_id"])

    def move_group(rec, x, y):
        if rec.get("is_box"):
            x1, y1 = x - FLAG_W/2, y - FLAG_H/2
            x2, y2 = x + FLAG_W/2, y + FLAG_H/2
            canvas.coords(rec["rect_id"], x1, y1, x2, y2)
        else:
            canvas.coords(rec["img_id"], x, y)
        canvas.coords(rec["txt_id"], x, y + FLAG_H/2 + NAME_PAD)

    def snap_to_zone(rec, zi):
        x1, y1, x2, y2 = canvas.coords(drop_zones[zi])
        move_group(rec, (x1 + x2) / 2, (y1 + y2) / 2)

    def zone_at(x, y):
        for i, z in enumerate(drop_zones):
            x1, y1, x2, y2 = canvas.coords(z)
            if x1 <= x <= x2 and y1 <= y <= y2:
                return i
        return None

    def item_slot(rec):
        for i, occ in enumerate(occupied_by):
            if occ is rec:
                return i
        return None

    def free_slot(rec):
        i = item_slot(rec)
        if i is not None:
            occupied_by[i] = None
            drop_contents[i] = None

    def start_drag(evt):
        item = canvas.find_closest(evt.x, evt.y)[0]
        if item not in drag_items:
            return
        rec = drag_items[item]
        cx, cy = group_center(rec)
        drag_state.update(id=rec, dx=evt.x - cx, dy=evt.y - cy)

    def do_drag(evt):
        rec = drag_state["id"]
        if not rec:
            return
        nx, ny = evt.x - drag_state["dx"], evt.y - drag_state["dy"]
        move_group(rec, nx, ny)

    def end_drag(evt):
        rec = drag_state["id"]
        if not rec:
            return
        drag_state["id"] = None
        cx, cy = group_center(rec)
        zi = zone_at(cx, cy)
        if zi is None:
            free_slot(rec)
            hx, hy = rec["home_pos"]
            move_group(rec, hx, hy)
        else:
            if occupied_by[zi] and occupied_by[zi] is not rec:
                ev = occupied_by[zi]
                free_slot(ev)
                hx, hy = ev["home_pos"]
                move_group(ev, hx, hy)
            free_slot(rec)
            snap_to_zone(rec, zi)
            occupied_by[zi] = rec
            drop_contents[zi] = rec["country"]

    canvas.bind("<Button-1>", start_drag)
    canvas.bind("<B1-Motion>", do_drag)
    canvas.bind("<ButtonRelease-1>", end_drag)

    def lock_all():
        canvas.unbind("<Button-1>")
        canvas.unbind("<B1-Motion>")
        canvas.unbind("<ButtonRelease-1>")

    # ---------- timer ----------
    time_left = QUESTION_TIME

    def update_timer_text():
        timer_display.set_text(
            f"Time left: {time_left}s | Round {country_index+1}/{len(country_rounds)}"
        )

    # --- animation helpers for result phase ---
    def float_out_title_and_timer(on_done):
        """Slide title + timer up and hide them."""
        steps = 14
        dy = -10  # per step
        def step(k=0):
            nonlocal dy
            canvas.move(title_id, 0, dy)
            canvas.move(timer_id_win, 0, dy)
            if k < steps:
                canvas.after(16, step, k+1)
            else:
                # hide windows after moving out
                try:
                    canvas.itemconfigure(title_id, state="hidden")
                    canvas.itemconfigure(timer_id_win, state="hidden")
                except Exception:
                    pass
                on_done()
        step()

    def lift_flags_and_zones(up_pixels=90, on_done=None):
        """Move flags (images+labels), drop zones and chevrons up together."""
        up_pixels=170
        steps = 14
        per = -int(up_pixels / steps)

        # collect all objects to move
        move_calls = []

        # zones + chevrons
        for z in drop_zones:
            move_calls.append((canvas.move, (z, 0, per)))
        for ch in chevrons:
            move_calls.append((canvas.move, (ch, 0, per)))

        # flags + their labels
        for rec in groups:
            if rec.get("is_box"):
                move_calls.append((lambda rid: canvas.move(rid, 0, per), (rec["rect_id"],)))
            else:
                move_calls.append((lambda iid: canvas.move(iid, 0, per), (rec["img_id"],)))
            move_calls.append((lambda tid: canvas.move(tid, 0, per), (rec["txt_id"],)))

            # also update home_pos so future snaps use the new row
            hx, hy = rec["home_pos"]
            rec["home_pos"] = (hx, hy + per)

        def step(k=0):
            for fn, args in move_calls:
                fn(*args)
            if k < steps:
                canvas.after(16, step, k+1)
            else:
                if on_done:
                    on_done()
        step()

    def _auto_fill_unplaced_into_empty_zones(on_done):
        """
        Slide any flags not placed into any zone into the empty zones (left-to-right).
        Calls on_done() when finished (or immediately if nothing to do).
        """
        empty_idxs = [i for i, v in enumerate(drop_contents) if v is None]
        free_recs = [rec for rec in groups if item_slot(rec) is None]

        if not empty_idxs or not free_recs:
            on_done()
            return

        # pair up in order (leftmost empty gets first free flag, etc.)
        pairs = list(zip(free_recs, empty_idxs))

        def zone_center(zi):
            x1, y1, x2, y2 = canvas.coords(drop_zones[zi])
            return (x1 + x2) / 2, (y1 + y2) / 2

        def animate_move(rec, dest_x, dest_y, steps=12, on_end=None):
            # move smoothly to (dest_x, dest_y)
            cx, cy = group_center(rec)
            dx = (dest_x - cx) / steps
            dy = (dest_y - cy) / steps

            def step(k=0, x=cx, y=cy):
                nx, ny = x + dx, y + dy
                move_group(rec, nx, ny)
                if k < steps - 1:
                    canvas.after(16, step, k + 1, nx, ny)
                else:
                    # snap final pixel-perfect + book-keep drop state
                    move_group(rec, dest_x, dest_y)
                    if on_end:
                        on_end()

            step()

        def place_one(i=0):
            if i >= len(pairs):
                on_done()
                return
            rec, zi = pairs[i]
            dx, dy = zone_center(zi)
            animate_move(
                rec, dx, dy,
                steps=12,
                on_end=lambda: (
                    # mark occupancy & content, then do next
                    occupied_by.__setitem__(zi, rec),
                    drop_contents.__setitem__(zi, rec["country"]),
                    place_one(i + 1)
                )
            )

        place_one()


    def evaluate_and_feedback(from_timeout=False):
        lock_all()
        try:
            btn_row.place_forget()
        except Exception:
            pass

        correct_names = country_current["correct_names"]
        user_order = drop_contents[:]
        log_q_end_sort(end_slots=user_order)
        is_fully_filled = None not in user_order
        is_correct = is_fully_filled and (user_order == correct_names)
        # LOG: end-of-round answer snapshot
        log_q_end_sort(end_slots=user_order)

        # paint zones
        for i in range(3):
            glow_zone(i, "green" if is_correct else "red")

        def _continue_to_explanations():
            # 1) float out title+timer
            float_out_title_and_timer(
                on_done=lambda: lift_flags_and_zones(
                    up_pixels=140,
                    on_done=lambda: _render_country_explanations(
                        canvas=canvas,
                        centers=centers_x,
                        top_y=(row1_y - 10) + int(FLAG_H * 0.55) + 42,
                        aspect=sort_key,
                        selected_records=sel,
                        name_to_val=name_to_val,
                        drop_contents=drop_contents
                    ) or _add_footer(is_correct)
                )
            )

        # If we hit timeout and there are empties, float the remaining flags into them first.
        if from_timeout and (None in drop_contents):
            _auto_fill_unplaced_into_empty_zones(on_done=lambda: root.after(650, _continue_to_explanations))
        else:
            root.after(650, _continue_to_explanations)


    def _add_footer(is_correct):
        # place footer a bit higher so credit remains visible
        footer = tk.Frame(button_frame, bg="#0f172a")
        footer.place(relx=0.5, rely=0.85, anchor="center")  # was 0.92

        if is_correct:
            def go_next():
                show_loading_screen(next_country_round)
            RoundedButton(
                footer, text="Next round", command=go_next,
                bg1="#3B82F6", bg2="#2563EB",
                width=300, height=60
            ).pack()
        else:
            RoundedButton(
                footer, text="Finish", command=show_game_over,
                bg1="#EF4444", bg2="#DC2626",
                width=300, height=60
            ).pack()

    # ---------- timer countdown ----------
    def countdown():
        global time_left, timer_id
        time_left -= 1
        update_timer_text()
        if time_left <= 0:
            if timer_id:
                root.after_cancel(timer_id)
                timer_id = None
            evaluate_and_feedback(from_timeout=True)
        else:
            timer_id = root.after(1000, countdown)

    update_timer_text()
    if timer_id:
        root.after_cancel(timer_id)
        timer_id = None
    timer_id = root.after(1000, countdown)

    # ---------- bottom controls ----------
    btn_row = tk.Frame(button_frame, bg="#0f172a")
    btn_row.place(relx=0.5, rely=0.86, anchor="center")

    # Tooltip helper
    def show_bubble(anchor_widget, text, duration=1200):
        x = anchor_widget.winfo_rootx() + anchor_widget.winfo_width() // 2
        y = anchor_widget.winfo_rooty() - 10
        tip = tk.Toplevel(root)
        tip.overrideredirect(True)
        tip.attributes("-topmost", True)
        lbl = tk.Label(
            tip, text=text,
            bg="#111827", fg="#fca5a5",
            font=("Segoe UI", 11, "bold"),
            padx=10, pady=6,
            bd=1, relief="solid"
        )
        lbl.pack()
        tip.update_idletasks()
        tip.geometry(f"+{x - tip.winfo_width() // 2}+{y - tip.winfo_height()}")
        root.after(duration, tip.destroy)

    def clear_positions():
        for i in range(3):
            occupied_by[i] = None
            drop_contents[i] = None
        for rec in groups:
            hx, hy = rec["home_pos"]
            move_group(rec, hx, hy)
        reset_zone_borders()

    clear_btn = RoundedButton(
        btn_row, text="Clear", command=clear_positions,
        bg1="#14B8A6", bg2="#0D9488", width=220, height=60
    )
    clear_btn.pack(side="left", padx=18)

    check_btn = RoundedButton(
        btn_row, text="Check Answer", command=None,
        bg1="#3B82F6", bg2="#2563EB", width=260, height=60
    )
    check_btn.pack(side="left", padx=18)

    def check_answer():
        if None in drop_contents:
            show_bubble(check_btn, "Fill all the places")
            return
        global timer_id
        if timer_id:
            root.after_cancel(timer_id)
        evaluate_and_feedback()

    check_btn.command = check_answer

    # credit footer
    credit_display = RoundedButton(
        button_frame, text=f"Current Credit: {user_credit:.2f}RON",
        command=None, bg1="#1e293b", bg2="#334155",
        width=400, height=60
    )
    credit_display.place(relx=0.5, rely=0.94, anchor="center")
    track_credit_widget(credit_display)





def next_country_round():
    global country_index
    country_index += 1
    if country_index >= len(country_rounds):
        code = end_quiz_session(won=True) or "WIN"
        show_congratulations(code)
    else:
        show_country_topic_countdown(country_rounds[country_index]["title"])




# ---- webview bootstrap (run once at app start) ----
import webview
# Optional on Windows if blank white screens appear:
# webview.settings['use_edge'] = True

MAIN_STARTED = False
PANO_WIN = None  # global handle to the panorama window
PANO_UID = "geoguess_pano"  # tag so we can find just this window



def build_geoguess_rounds_from_sheet():
    # Sheet columns: lat, lng, correct, wrong1, wrong2, wrong3
    sheet = client.open_by_key(SPREADSHEET_ID).worksheet("geoguess_maps")
    recs = sheet.get_all_records()
    random.shuffle(recs)
    rounds = []
    for r in recs[:4]:
        options = [r["correct"], r["wrong1"], r["wrong2"], r["wrong3"]]
        rounds.append({
            "lat": float(r["lat"]),
            "lng": float(r["lng"]),
            "options": options,
            "correct": r["correct"],
        })
    return rounds



# === MODE CLICK ===
def on_mode_click(index):
    global questions, question_index, total_spent_credits, user_credit
    mode = MODE_NAMES[index]

    if mode in ("Rapid Quiz","Long Quiz","About Us"):
        # fallback to classic quiz (your original behaviour)
        questions.clear()
        questions.extend(fetch_questions(4))
        question_index = 0
        show_rule_screen()
        return
    
    if mode == "True or False":
        start_true_false_mode()
        return
    
    if mode == "Who am I?":
        start_who_mode()
        return
    

    if mode == "Country Sort":
        start_country_sort_mode()
        return
    
    
    if mode == "Put in Order":
        start_history_sort_mode(); return

    if mode in ("GeoGuess 360", "Where am I?"):   # <— map both names here
        start_geoguess_mode()
        return

    # default
    questions.clear()
    questions.extend(fetch_questions(4))
    question_index = 0
    show_rule_screen()


GEOGUESS_ROUNDS = 4  # how many rounds per game


def show_loading_screen_immediate(next_callback):
    clear_frame(button_frame)
    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relx=0.5, rely=0.48, anchor="center")

    message = random.choice(LOADING_MESSAGES)
    tk.Label(frame, text=message, font=("Segoe UI", 28, "bold"),
             fg="#fbbf24", bg="#0f172a").pack(pady=40)

    loading_label = tk.Label(frame, text="Loading", font=("Segoe UI", 24, "bold"),
                             fg="#60a5fa", bg="#0f172a")
    loading_label.pack(pady=10)

    def animate_dots(count=0):
        dots = "." * (count % 4)
        loading_label.config(text=f"Loading{dots}")
        frame.after(500, lambda: animate_dots(count + 1))
    animate_dots()

    # IMPORTANT: launch immediately; do NOT delay here
    next_callback()


def build_geoguess_rounds():
    """Read 'geoguess' sheet. Columns: correct, wrong1, wrong2, wrong3.
       JPG path is ./panos/<lowercase(correct)>.jpg
    """
    try:
        sheet = client.open_by_key(SPREADSHEET_ID).worksheet("geoguess")
        recs = sheet.get_all_records()
    except Exception as e:
        messagebox.showerror("GeoGuess", f"Couldn't read 'geoguess' sheet:\n{e}")
        return []

    rounds = []
    random.shuffle(recs)
    for row in recs:
        correct = str(row.get("correct", "")).strip()
        if not correct:
            continue
        options = [correct, str(row.get("wrong1","")).strip(),
                            str(row.get("wrong2","")).strip(),
                            str(row.get("wrong3","")).strip()]
        if any(x == "" for x in options):
            continue
        pano_file = os.path.join(GEOGUESS_PANO_DIR, f"{correct.lower()}.jpg")
        rounds.append({"correct": correct, "options": options, "pano_path": pano_file})
    return rounds[:GEOGUESS_ROUNDS]

# ----- replace _open_geoguess_viewer with this -----
# ----- drop-in replacement -----
from pathlib import Path
def _open_geoguess_viewer(pano_path):
    p = Path(pano_path)
    if not p.exists():
        messagebox.showerror("GeoGuess", f"Pano file not found:\n{p}")
        return

    # Write the HTML into the same ./panos folder
    panos_dir = Path(GEOGUESS_PANO_DIR)
    panos_dir.mkdir(parents=True, exist_ok=True)
    temp_html = panos_dir / "_viewer_temp.html"

    # IMPORTANT: reference the JPG by *filename only* so it’s relative to the HTML file
    html = _GG_HTML_TMPL.replace("%PANO_JSON%", json.dumps(p.name))
    temp_html.write_text(html, encoding="utf-8")

    # Serve via pywebview's HTTP server (fixes local-file blocking)
    def _run():
        w = webview.create_window(
            "GeoGuess 360 (pan only)",
            str(temp_html),            # path, not file:// URI
            width=1024, height=640,
            resizable=False,
            on_top=True
        )
        #webview.start(http_server=True)   # <<< this is the key
    threading.Thread(target=_run, daemon=True).start()



def start_geoguess_mode():
    global current_mode
    current_mode = "GeoGuess 360"
    clear_frame(button_frame)
    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relx=0.5, rely=0.48, anchor="center")

    RoundedButton(frame, text="GeoGuess 360", command=None,
                  bg1="#1e293b", bg2="#334155", width=500, height=80).pack(pady=(70,50))

    rules = RoundedButton(frame, text="", command=None, bg1="#3B82F6", bg2="#3B82F6",
                          fg="white", width=700, height=420)
    rules.pack(pady=(0,30))
    inner = tk.Frame(rules, bg="#3B82F6"); inner.place(relx=0.5, rely=0.5, anchor="center")
    tk.Label(inner,
             text=f"You’ll get {GEOGUESS_ROUNDS} panoramas.\nPan freely (360°), no movement.\nGuess the country from 4 choices.\nCosts {GAME_COST} credits.",
             font=("Segoe UI",16), fg="white", bg="#3B82F6", justify="center", wraplength=640).pack(pady=(10,40))


    def _start():
        global total_spent_credits, user_credit, _geoguess_rounds, _geoguess_index
        if user_credit < GAME_COST:
            messagebox.showwarning("Insufficient Credit", "You need more credit to start the game.")
            return
        total_spent_credits += GAME_COST
        user_credit -= GAME_COST
        update_credit_label()
        start_quiz_session(current_mode)
        set_current_log_context()
        _geoguess_rounds = build_geoguess_rounds_from_sheet()
        if not _geoguess_rounds:
            messagebox.showerror("GeoGuess", "No valid rows in 'geoguess'.")
            return
        _geoguess_index = 0
        show_loading_screen_immediate(show_geoguess_round)

    RoundedButton(inner, text=f"Start ({GAME_COST} credits)", command=_start,
                  bg1="#10B981", bg2="#059669", width=300, height=60).pack(pady=(0,40))
    RoundedButton(inner, text="Return to Menu", command=show_menu,
                  bg1="#EF4444", bg2="#DC2626", width=300, height=60).pack()

    cd = RoundedButton(frame, text=f"Current Credit: {user_credit:.2f} RON",
                       command=None, bg1="#1e293b", bg2="#334155",
                       width=400, height=60)
    cd.pack(pady=(30,0)); track_credit_widget(cd)
    credit_label.place_forget()

def _close_geoguess_viewer():
    try:
        if webview.windows:
            for w in list(webview.windows):
                try:
                    w.destroy()
                except Exception:
                    pass
    except Exception:
        pass


_SV_PROC = None  # child process handle

# ---- Fullscreen Street View launcher (answers inside pywebview) ----
from subprocess import PIPE, STDOUT  # at top where PIPE is imported

def launch_streetview_console(
    lat, lng, *,
    options=None,
    correct_index=0,
    seconds=10,
    heading=0, pitch=0, zoom=1,
    round_num=1, total_rounds=4,
    credit_text=None
):
    global _SV_PROC

    if not GOOGLE_MAPS_API_KEY:
        messagebox.showerror("GeoGuess", "GOOGLE_MAPS_API_KEY is not set.")
        return None

    script = Path(__file__).with_name("geostreet_console.py")
    if not script.exists():
        messagebox.showerror("GeoGuess", f"{script.name} not found next to {Path(__file__).name}")
        return None

    if not options:
        options = ["Option A", "Option B", "Option C", "Option D"]
        correct_index = 0

    cmd = [
        sys.executable, str(script),
        "--lat", str(lat),
        "--lng", str(lng),
        "--key", GOOGLE_MAPS_API_KEY,
        "--heading", str(heading),
        "--pitch", str(pitch),
        "--zoom", str(zoom),
        "--time", str(seconds),
        "--correct-index", str(int(correct_index)),
        "--round", str(int(round_num)),
        "--total-rounds", str(int(total_rounds)),
    ]
    for opt in options:
        cmd += ["--options", opt]

    try:
        # capture stdout to detect READY; merge stderr for simplicity
        _SV_PROC = subprocess.Popen(cmd, stdin=PIPE, stdout=PIPE, stderr=STDOUT, text=True, bufsize=1)
    except Exception as e:
        messagebox.showerror("GeoGuess", f"Failed to launch Street View:\n{e}")
        return None

    # send initial state to child
    try:
        init_msg = {"round": int(round_num), "total": int(total_rounds)}
        if credit_text is not None:
            init_msg["credit"] = credit_text
        _SV_PROC.stdin.write(json.dumps(init_msg) + "\n")
        _SV_PROC.stdin.flush()
    except Exception:
        pass

    return _SV_PROC



# ==== FULL-WINDOW ROUND LOCK (shown during Street View load) ====
_ROUND_LOCK = None
_ROUND_LOCK_DOTS_JOB = None

def _round_lock_show(text="Loading location…"):
    global _ROUND_LOCK, _ROUND_LOCK_DOTS_JOB
    if _ROUND_LOCK and _ROUND_LOCK.winfo_exists():
        return  # already visible

    _ROUND_LOCK = tk.Toplevel(root)
    _ROUND_LOCK.overrideredirect(True)
    _ROUND_LOCK.attributes("-topmost", True)
    # cover the whole screen
    _ROUND_LOCK.geometry(f"{root.winfo_screenwidth()}x{root.winfo_screenheight()}+0+0")
    _ROUND_LOCK.configure(bg="#0f172a")

    container = tk.Frame(_ROUND_LOCK, bg="#0f172a")
    container.place(relx=0.5, rely=0.48, anchor="center")

    title = tk.Label(container, text=text, font=("Segoe UI", 38, "bold"),
                     fg="#facc15", bg="#0f172a")
    title.pack(pady=(0, 8))

    sub = tk.Label(container, text="Please wait. The game is locked until the panorama is ready.",
                   font=("Segoe UI", 16, "bold"), fg="#e5e7eb", bg="#0f172a")
    sub.pack(pady=(0, 22))

    dots = tk.Label(container, text="Loading", font=("Segoe UI", 24, "bold"),
                    fg="#60a5fa", bg="#0f172a")
    dots.pack()

    def _animate(i=0):
        nonlocal dots
        txt = "Loading" + "." * (i % 4)
        dots.config(text=txt)
        # keep animating while overlay exists
        if _ROUND_LOCK and _ROUND_LOCK.winfo_exists():
            globals()["_ROUND_LOCK_DOTS_JOB"] = root.after(500, _animate, i+1)

    _animate()

def _round_lock_hide():
    global _ROUND_LOCK, _ROUND_LOCK_DOTS_JOB
    try:
        if _ROUND_LOCK_DOTS_JOB:
            root.after_cancel(_ROUND_LOCK_DOTS_JOB)
    except Exception:
        pass
    _ROUND_LOCK_DOTS_JOB = None

    if _ROUND_LOCK and _ROUND_LOCK.winfo_exists():
        try:
            _ROUND_LOCK.destroy()
        except Exception:
            pass
    _ROUND_LOCK = None


def show_geoguess_round():
    def _launch():
        clear_frame(button_frame)

        # show the hard lock now (parent-owned)
        _round_lock_show("Loading Street View…")

        r = _geoguess_rounds[_geoguess_index]
        round_num = _geoguess_index + 1
        total_rounds = len(_geoguess_rounds)

        options = list(r["options"])
        random.shuffle(options)
        correct_index = options.index(r["correct"])
        log_q_start_geoguess(r["lat"], r["lng"], options)

        proc = launch_streetview_console(
            r["lat"], r["lng"],
            options=options,
            correct_index=correct_index,
            seconds=QUESTION_TIME,
            heading=0, pitch=0, zoom=1,
            round_num=round_num,
            total_rounds=total_rounds,
            credit_text=f"Current Credit: {user_credit:.2f}RON"
        )
        if not proc:
            _round_lock_hide()
            log_q_end_geoguess(chosen_index=None, correct_index=correct_index, timed_out=True)
            show_game_over()
            return

        # SAFETY: auto-unlock if child never signals READY (e.g., network hiccup)
        safety_fired = {"v": False}
        def _safety():
            if not safety_fired["v"]:
                safety_fired["v"] = True
                _round_lock_hide()
        safety_timer = root.after(9000, _safety)  # 9s guard

        # Reader thread for READY
        result_box = {"chosen": None, "status": None}  # status ∈ {"correct","wrong","timeout"}

        def _reader():
            try:
                for line in proc.stdout:
                    if not line:
                        break
                    line = line.strip()
                    if "READY" in line:
                        def _unlock():
                            if not safety_fired["v"]:
                                safety_fired["v"] = True
                                try: root.after_cancel(safety_timer)
                                except Exception: pass
                                _round_lock_hide()
                        root.after(0, _unlock)
                    # Expect lines like:
                    # RESULT chosen=2 status=wrong
                    # or RESULT {"chosen":2,"status":"timeout"}
                    if line.startswith("RESULT"):
                        payload = line[6:].strip()
                        chosen = None
                        status = None
                        # try JSON first
                        try:
                            data = json.loads(payload)
                            chosen = data.get("chosen", None)
                            status = data.get("status", None)
                        except Exception:
                            # fallback: key=val tokens
                            parts = dict(
                                p.split("=",1) for p in payload.split() if "=" in p
                            )
                            if "chosen" in parts:
                                try: chosen = int(parts["chosen"])
                                except: pass
                            status = parts.get("status", None)
                        result_box["chosen"] = chosen
                        result_box["status"] = status
            except Exception:
                pass


        threading.Thread(target=_reader, daemon=True).start()

        # Wait thread for correct/wrong/timeout
        def _waiter():
            rc = proc.wait()
            def _done():
                _round_lock_hide()

                # Map status to timed_out + correctness
                chosen_idx = result_box["chosen"]
                status = (result_box["status"] or "").lower()

                # We already know correct_index from above
                timed_out = (status == "timeout")
                was_correct = (status == "correct") or (rc == 0)

                # LOG: end-of-round for GeoGuess
                try:
                    log_q_end_geoguess(
                        chosen_index=chosen_idx,
                        correct_index=correct_index,
                        timed_out=bool(timed_out)
                    )
                except Exception as e:
                    print("[GeoGuess] end-log failed:", e)

                if was_correct:
                    show_loading_screen_immediate(next_geoguess_round)
                else:
                    show_game_over()
            root.after(0, _done)

        threading.Thread(target=_waiter, daemon=True).start()


    # kick off immediately (no artificial delay here)
    show_loading_screen_immediate(_launch)





class _DisplayHandler(object):
    def OnConsoleMessage(self, browser, message, source, line):
        print(f"[CEF console] {source}:{line} {message}")
        return False

def _attach_handlers(browser):
    try:
        browser.SetClientHandler(_DisplayHandler())
    except Exception as e:
        print("Failed to attach display handler:", e)

def handle_geo_answer(chosen_idx, correct_idx, btns=None):
    # color the Tk buttons (if provided)
    if btns:
        for i, b in enumerate(btns):
            b.disable_hover()
            if i == correct_idx:
                b.set_fill_color("green"); b.flash_border("green")
            elif i == chosen_idx:
                b.set_fill_color("red"); b.flash_border("red")
            b.lock_color()
    # proceed
    if chosen_idx == correct_idx:
        button_frame.after(800, next_geoguess_round)
    else:
        button_frame.after(1000, show_game_over)


def next_geoguess_round():
    global _geoguess_index
    _geoguess_index += 1
    if _geoguess_index >= len(_geoguess_rounds):
        _finish_and_show_win()
    else:
        show_geoguess_round()
# ====== END GEO GUESS 360 ======


def reopen_streetview():
    if CEF_BROWSER and CEF_CONTAINER:
        CEF_BROWSER.Reload()

def close_streetview():
    _destroy_cef_view()

tf_rounds = []
tf_index = 0
tf_timer_id = None
tf_time_left = QUESTION_TIME

def load_tf_rounds(max_q=5):
    """
    Reads the 'TF' worksheet (columns as in your screenshot):
      A: ID, B: Fact, C: True/False (T/F), D: Explanation
    Returns a shuffled list of dicts with keys:
      id, fact, is_true(bool), explanation
    """
    try:
        sheet = client.open_by_key(SPREADSHEET_ID).worksheet("TF")
        rows = sheet.get_all_records()
    except Exception as e:
        messagebox.showerror("True/False", f"Couldn't read 'TF' sheet:\n{e}")
        return []

    cleaned = []
    for r in rows:
        # be forgiving about exact header spelling
        _id = r.get("ID", r.get("Id", r.get("id")))
        fact = r.get("Fact", "")
        tf   = str(r.get("True/False", r.get("TrueFalse", r.get("TF", "")))).strip().upper()
        expl = r.get("Explanation", "")
        if not _id or not fact or tf not in ("T", "F"):
            continue
        try:
            _id = int(_id)
        except Exception:
            # allow string IDs too; they’ll still map to tf/<ID>.jpg
            _id = str(_id)
        cleaned.append({
            "id": _id,
            "fact": fact,
            "is_true": (tf == "T"),
            "explanation": expl or ""
        })
    random.shuffle(cleaned)
    return cleaned[:max_q] if max_q else cleaned

def start_true_false_mode():
    global current_mode
    current_mode="True or False"
    """Rules screen, then start TF game."""
    clear_frame(button_frame)
    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relx=0.5, rely=0.48, anchor="center")

    title = RoundedButton(frame, text="True or False", command=None,
                          bg1="#1e293b", bg2="#334155", width=500, height=80)
    title.pack(pady=(70, 50))

    rules = RoundedButton(frame, text="", command=None,
                          bg1="#3B82F6", bg2="#3B82F6", fg="white",
                          width=700, height=420)
    rules.pack(pady=(0, 30))

    inner = tk.Frame(rules, bg="#3B82F6")
    inner.place(relx=0.5, rely=0.5, anchor="center")

    tk.Label(
        inner,
        text=(
            f"You’ll get 5 True/False facts.\n"
            f"Tap TRUE or FALSE within {QUESTION_TIME} seconds.\n"
            "A single wrong answer or a timeout ends the quiz.\n"
            "After each answer, the image stays and you’ll see an explanation.\n"
            "Good luck!"
        ),
        font=("Segoe UI", 16), fg="white", bg="#3B82F6",
        justify="center", wraplength=640
    ).pack(pady=(10, 40))

    def _start():
        global total_spent_credits, user_credit, tf_rounds, tf_index
        if user_credit < GAME_COST:
            messagebox.showwarning("Insufficient Credit", "You need more credit to start the game.")
            return
        total_spent_credits += GAME_COST
        user_credit -= GAME_COST
        update_credit_label()
        start_quiz_session(current_mode)
        set_current_log_context()
        tf_rounds = load_tf_rounds(5)
        if not tf_rounds:
            messagebox.showerror("True/False", "No valid rows found in the 'TF' sheet.")
            return
        tf_index = 0
        show_tf_question()

    RoundedButton(inner, text=f"Start ({GAME_COST} credits)", command=_start,
                  bg1="#10B981", bg2="#059669", width=300, height=60).pack(pady=(0, 40))

    RoundedButton(inner, text="Return to Menu", command=show_menu,
                  bg1="#EF4444", bg2="#DC2626", width=300, height=60).pack()

    cd = RoundedButton(frame, text=f"Current Credit: {user_credit:.2f}RON",
                       command=None, bg1="#1e293b", bg2="#334155",
                       width=400, height=60)
    cd.pack(pady=(30, 0))
    track_credit_widget(cd)

    # hide global footer credit to avoid duplicate
    credit_label.place_forget()

def _tf_image_path(qid):
    base = Path(__file__).resolve().parent / "tf"
    # try multiple common extensions
    candidates = [f"{qid}.jpg", f"{qid}.jpeg", f"{qid}.png", f"{qid}.JPG", f"{qid}.JPEG", f"{qid}.PNG"]
    for name in candidates:
        p = base / name
        if p.exists():
            return p
    return None

def _fit_and_round_image(src: Image.Image, box_w: int, box_h: int, radius: int = 26) -> Image.Image:
    """
    Scale `src` to fit within (box_w x box_h) while preserving aspect ratio,
    then apply rounded corners and return an RGBA image.
    """
    canvas = Image.new("RGBA", (box_w, box_h), (0, 0, 0, 0))

    sw, sh = src.size
    if sw == 0 or sh == 0:
        return canvas

    scale = min(box_w / sw, box_h / sh)
    nw, nh = max(1, int(sw * scale)), max(1, int(sh * scale))
    img = src.resize((nw, nh), Image.LANCZOS)

    # center it
    ox = (box_w - nw) // 2
    oy = (box_h - nh) // 2
    canvas.paste(img.convert("RGBA"), (ox, oy))

    # rounded mask
    mask = Image.new("L", (box_w, box_h), 0)
    d = ImageDraw.Draw(mask)
    d.rounded_rectangle([0, 0, box_w, box_h], radius=radius, fill=255)
    canvas.putalpha(mask)
    return canvas



def _hex_to_rgb(h: str):
    h = h.lstrip("#")
    return tuple(int(h[i:i+2], 16) for i in (0, 2, 4))

def _rounded_bitmap(src: Image.Image, box_w: int, box_h: int, *,
                    radius: int = 26, bg_hex: str = "#0f172a",
                    border_px: int = 0, border_hex: str = "#0f172a") -> Image.Image:
    """
    Scale `src` to fit box, center it, and return an RGB bitmap that *visually*
    has rounded corners (already composited on the given background color).
    Optionally draw a rounded border.
    """
    bg_rgb = _hex_to_rgb(bg_hex)
    base = Image.new("RGB", (box_w, box_h), bg_rgb)

    # Border (optional)
    if border_px > 0:
        d = ImageDraw.Draw(base)
        d.rounded_rectangle([0, 0, box_w-1, box_h-1],
                            radius=radius, outline=border_hex, width=border_px)

    # Fit source
    sw, sh = src.size
    scale = min(box_w / max(sw, 1), box_h / max(sh, 1))
    nw, nh = max(1, int(sw * scale)), max(1, int(sh * scale))
    img = src.resize((nw, nh), Image.LANCZOS)

    # Center
    ox = (box_w - nw) // 2
    oy = (box_h - nh) // 2

    # Rounded mask for the *content* area (inset if border is present)
    inset = max(border_px, 0)
    mask = Image.new("L", (box_w, box_h), 0)
    mdraw = ImageDraw.Draw(mask)
    mdraw.rounded_rectangle(
        [inset, inset, box_w - 1 - inset, box_h - 1 - inset],
        radius=max(1, radius - inset),
        fill=255
    )

    # Paste with mask onto the base
    tmp = Image.new("RGB", (box_w, box_h), bg_rgb)
    tmp.paste(img, (ox, oy))
    base.paste(tmp, (0, 0), mask)

    return base


def show_tf_question():
    """Main TF round UI: title, timer, fact, image, TF buttons, bottom credit."""
    global tf_time_left, tf_timer_id
    clear_frame(button_frame)

    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relwidth=1, relheight=1)

    # --- spacer to push content a bit lower ---
    tk.Frame(frame, bg="#0f172a", height=30).pack()  # << added spacer

    q = tf_rounds[tf_index]
    log_q_start_normal(q_id=q["id"], prompt_text=q["fact"], options=["TRUE","FALSE"])


    total = len(tf_rounds)

    # Timer (moved down a touch)
    timer_pill = RoundedButton(
        frame,
        text=f"Time left: {QUESTION_TIME}s | Question {tf_index+1}/{total}",
        command=None, bg1="#f59e0b", bg2="#f59e0b", fg="white",
        width=440, height=60
    )
    timer_pill.pack(pady=(42, 12))  # << was (30, 6)

    # Fact (moved down a bit)
    fact_lbl = tk.Label(
        frame, text=q["fact"], font=("Segoe UI", 20, "bold"),
        fg="white", bg="#0f172a", wraplength=1100, justify="center"
    )
    fact_lbl.pack(pady=(12, 16))  # << was (10, 12)

    # ----- image (same sizing) -----
    img_holder = tk.Frame(frame, bg="#0f172a")
    img_holder.pack(pady=(4, 16))  # << slightly lower

    BORDER_THICK = 8
    BORDER_COLOR = "#0f172a"
    INNER_BG = "#0f172a"

    border = tk.Frame(
        img_holder, bg=BORDER_THICK and BORDER_COLOR,
        width=TF_IMG_W + BORDER_THICK * 2,
        height=TF_IMG_H + BORDER_THICK * 2,
    )
    border.pack()
    border.pack_propagate(False)

    inner = tk.Frame(border, bg=INNER_BG)
    inner.pack(padx=BORDER_THICK, pady=BORDER_THICK)

    img_label = tk.Label(inner, bg=INNER_BG)
    img_label.pack()
    img_label._photo_ref = None

    def _load_img():
        from PIL import Image, ImageDraw
        p = _tf_image_path(q["id"])
        try:
            src = Image.open(p).convert("RGB") if p else Image.new("RGB", (TF_IMG_W, TF_IMG_H), (30, 41, 59))
        except Exception:
            src = Image.new("RGB", (TF_IMG_W, TF_IMG_H), (30, 41, 59))

        rounded_rgb = cover_and_round(src, TF_IMG_W, TF_IMG_H, radius=26, bg_hex=APP_BG)
        tkph = ImageTk.PhotoImage(rounded_rgb)
        img_label.config(image=tkph)
        img_label._photo_ref = tkph

    _load_img()

    # ----- TRUE / FALSE buttons (slightly lower) -----
    btn_row = tk.Frame(frame, bg="#0f172a")
    btn_row.pack(pady=20)  # << was 16

    true_btn = RoundedButton(
        btn_row, text="TRUE",
        command=lambda: _tf_check_answer(True),
        bg1="#10B981", bg2="#059669", width=320, height=90
    )
    true_btn.pack(side="left", padx=18)  # << a bit wider

    false_btn = RoundedButton(
        btn_row, text="FALSE",
        command=lambda: _tf_check_answer(False),
        bg1="#EF4444", bg2="#DC2626", width=320, height=90
    )
    false_btn.pack(side="left", padx=18)

    # Credit footer (kept)
    cd = RoundedButton(
        frame, text=f"Current Credit: {user_credit:.2f}RON",
        command=None, bg1="#1e293b", bg2="#334155", width=400, height=60
    )
    cd.pack(pady=(26, 0))  # << slightly lower
    track_credit_widget(cd)

    # ----- helpers -----
    def _update_timer_text():
        timer_pill.set_text(f"Time left: {tf_time_left}s | Question {tf_index+1}/{total}")

    def _lock_buttons():
        true_btn.command = None
        false_btn.command = None
        true_btn.lock_color()
        false_btn.lock_color()

    def _paint_both(correct_is_true: bool, flash=True):
        """Always paint green on the correct button and red on the incorrect one."""
        # correct
        if correct_is_true:
            true_btn.set_fill_color("green")
            if flash: true_btn.flash_border("green")
            false_btn.set_fill_color("red")
            if flash: false_btn.flash_border("red")
        else:
            false_btn.set_fill_color("green")
            if flash: false_btn.flash_border("green")
            true_btn.set_fill_color("red")
            if flash: true_btn.flash_border("red")

    def _tf_check_answer(user_says_true: bool):
        stop_tf_timer()
        log_q_end_normal(
            user_answer_index=0 if user_says_true else 1,
            user_answer_value="TRUE" if user_says_true else "FALSE",
            correct_index=0 if q["is_true"] else 1,
            correct_value="TRUE" if q["is_true"] else "FALSE",
            timed_out=False
        )   

        _lock_buttons()
        correct_is_true = q["is_true"]

        # Always show BOTH colors (green correct, red incorrect) + keep the green “emote”
        _paint_both(correct_is_true, flash=True)

        # Let the colors/emote be visible briefly, then go to result screen
        button_frame.after(
            900,
            lambda: _show_tf_result_screen(
                q,
                is_correct=(user_says_true == correct_is_true),
                on_next=next_tf_question
            )
        )

    # ----- timer -----
    tf_time_left = QUESTION_TIME

    def _countdown():
        global tf_timer_id, tf_time_left
        tf_time_left -= 1
        _update_timer_text()

        if tf_time_left <= 0:
            stop_tf_timer()
            log_q_end_normal(
                user_answer_index=None, user_answer_value=None,
                correct_index=0 if q["is_true"] else 1,
                correct_value="TRUE" if q["is_true"] else "FALSE",
                timed_out=True
            )
            _lock_buttons()
            # Timeout: still paint BOTH (green correct, red incorrect)
            _paint_both(q["is_true"], flash=True)

            # show the result screen after same short delay (timeout counts as incorrect)
            button_frame.after(
                900,
                lambda: _show_tf_result_screen(
                    q,
                    is_correct=False,
                    on_next=next_tf_question
                )
            )
        else:
            tf_timer_id = root.after(1000, _countdown)

    stop_tf_timer()
    _update_timer_text()
    tf_timer_id = root.after(1000, _countdown)




def stop_tf_timer():
    global tf_timer_id
    if tf_timer_id:
        try:
            root.after_cancel(tf_timer_id)
        except Exception:
            pass
    tf_timer_id = None

def next_tf_question():
    global tf_index
    tf_index += 1
    if tf_index >= len(tf_rounds):
        code = end_quiz_session(won=True) or "WIN"
        show_congratulations(code)
    else:
        show_tf_question()


def _show_tf_result_screen(q, *, is_correct: bool, on_next):
    clear_frame(button_frame)

    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relwidth=1, relheight=1)

    correct_title = "TRUE" if q.get("is_true") else "FALSE"
    tk.Label(
        frame, text=correct_title,
        font=("Segoe UI", 36, "bold"),
        fg="#facc15", bg="#0f172a"
    ).pack(pady=(36, 6))

    tk.Label(
        frame, text=q["fact"],
        font=("Segoe UI", 20, "bold"),
        fg="white", bg="#0f172a",
        wraplength=1100, justify="center"
    ).pack(pady=(6, 12))

    # ===== bigger image just for the RESULT screen =====
    RES_IMG_W, RES_IMG_H = 720, 405   # was TF_IMG_W/H (640x360)
    img_holder = tk.Frame(frame, bg="#0f172a"); img_holder.pack(pady=(4, 10))
    BORDER_THICK = 8; BORDER_COLOR = "#0f172a"; INNER_BG = "#0f172a"

    border = tk.Frame(
        img_holder, bg=BORDER_THICK and BORDER_COLOR,
        width=RES_IMG_W + BORDER_THICK*2, height=RES_IMG_H + BORDER_THICK*2
    )
    border.pack(); border.pack_propagate(False)
    inner = tk.Frame(border, bg=INNER_BG); inner.pack(padx=BORDER_THICK, pady=BORDER_THICK)
    img_label = tk.Label(inner, bg=INNER_BG); img_label.pack()
    img_label._photo_ref = None

    def _load_img_in_place():
        p = _tf_image_path(q["id"])
        try:
            src = Image.open(p).convert("RGB") if p else Image.new("RGB", (RES_IMG_W, RES_IMG_H), (30, 41, 59))
        except Exception:
            src = Image.new("RGB", (RES_IMG_W, RES_IMG_H), (30, 41, 59))
        rounded_rgb = cover_and_round(src, RES_IMG_W, RES_IMG_H, radius=26, bg_hex=APP_BG)
        tkph = ImageTk.PhotoImage(rounded_rgb)
        img_label.config(image=tkph); img_label._photo_ref = tkph

    _load_img_in_place()

    # ===== bigger explanation “button” (text block) =====
    explanation_text = q.get("explanation", "").strip() or "No explanation provided."
    expl_btn = RoundedButton(
        frame,
        text=explanation_text,
        command=lambda: None,
        bg1="#1e293b", bg2="#334155",
        width=1040,     # was 900
        height=160,     # was 90
        font_size=18    # force larger text inside the pill
    )
    expl_btn.pack(pady=(12, 6))

    # Buttons row (a touch higher; keep credit visible)
    btn_row = tk.Frame(frame, bg="#0f172a"); btn_row.pack(pady=(6, 4))
    if is_correct:
        def _go_next_with_loader():
            show_loading_screen(on_next)
        RoundedButton(
            btn_row, text="Next question", command=_go_next_with_loader,
            bg1="#3B82F6", bg2="#2563EB", width=300, height=60
        ).pack()
    else:
        RoundedButton(
            btn_row, text="Finish", command=show_game_over,
            bg1="#EF4444", bg2="#DC2626", width=300, height=60
        ).pack()

    cd = RoundedButton(
        frame, text=f"Current Credit: {user_credit:.2f}RON",
        command=None, bg1="#1e293b", bg2="#334155",
        width=400, height=60
    )
    cd.pack(pady=(10, 0))  # slightly tighter so it stays in view
    track_credit_widget(cd)


# ============== WHO AM I (Celeb) =================
who_rounds = []
who_index = 0
who_timer_id = None
who_time_left = QUESTION_TIME


def stop_who_timer():
    global who_timer_id
    if who_timer_id:
        try:
            root.after_cancel(who_timer_id)
        except Exception:
            pass
    who_timer_id = None

def _who_image_path(qid):
    """Images live in ./celeb/<ID>.png (accepts png/jpg/jpeg fallbacks)."""
    base = Path(__file__).resolve().parent / "celeb"
    candidates = [
        f"{qid}.png", f"{qid}.jpg", f"{qid}.jpeg",
        f"{qid}.PNG", f"{qid}.JPG", f"{qid}.JPEG"
    ]
    for name in candidates:
        p = base / name
        if p.exists():
            return p
    return None

def load_who_rounds(max_q=5):
    """
    Reads the 'WHO' worksheet even if the header row contains duplicate names
    (e.g., multiple 'Wrong' columns). We uniquify headers, then collect
    Correct + any Wrong* columns, shuffle options, and return up to max_q items.
    """
    try:
        sheet = client.open_by_key(SPREADSHEET_ID).worksheet("WHO")
        values = sheet.get_all_values()  # raw matrix, no header validation
    except Exception as e:
        messagebox.showerror("Who am I?", f"Couldn't read 'WHO' sheet:\n{e}")
        return []

    if not values or len(values) < 2:
        return []

    # 1) Make headers unique: ["Wrong","Wrong","Wrong2","Wrong3",...] etc.
    raw_headers = values[0]
    counts, headers = {}, []
    for h in raw_headers:
        name = (h or "").strip() or "col"
        counts[name] = counts.get(name, 0) + 1
        headers.append(name if counts[name] == 1 else f"{name}{counts[name]}")

    # 2) Turn rows into dicts using the unique headers
    rows = []
    for r in values[1:]:
        d = {headers[i]: (r[i] if i < len(r) else "") for i in range(len(headers))}
        rows.append(d)

    # 3) Build rounds
    cleaned = []
    for r in rows:
        # ID
        _id = r.get("ID") or r.get("Id") or r.get("id")
        if _id is None or str(_id).strip() == "":
            continue
        try:
            _id = int(_id)
        except Exception:
            _id = str(_id)

        # Correct
        correct = str(r.get("Correct", "")).strip()
        if not correct:
            continue

        # Collect any columns named like "Wrong", "Wrong2", "Wrong 3", etc.
        wrong_keys = [k for k in r.keys() if k.strip().lower().startswith("wrong")]
        wrongs = [str(r.get(k, "")).strip() for k in wrong_keys]
        wrongs = [w for w in wrongs if w][:3]  # need exactly 3 distractors
        if len(wrongs) < 3:
            continue

        explanation = str(r.get("Explanation", "")).strip()

        options = [correct] + wrongs[:3]
        random.shuffle(options)
        correct_index = options.index(correct)

        cleaned.append({
            "id": _id,
            "options": options,
            "correct_index": correct_index,
            "correct_text": correct,
            "explanation": explanation,
        })

    random.shuffle(cleaned)
    return cleaned[:max_q] if max_q else cleaned



def start_who_mode():
    global current_mode
    current_mode="Who am I?"
    """Rules screen (same style as TF), then start Who-am-I rounds."""
    clear_frame(button_frame)
    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relx=0.5, rely=0.48, anchor="center")
    ##log_q_start_who(q_id=q["id"], options=q["options"])
    title = RoundedButton(
        frame, text="Who am I?",
        command=None, bg1="#1e293b", bg2="#334155",
        width=500, height=80
    )
    title.pack(pady=(70, 50))

    rules = RoundedButton(
        frame, text="", command=None,
        bg1="#3B82F6", bg2="#3B82F6", fg="white",
        width=700, height=420
    )
    rules.pack(pady=(0, 30))
    inner = tk.Frame(rules, bg="#3B82F6"); inner.place(relx=0.5, rely=0.5, anchor="center")

    tk.Label(
        inner,
        text=(
            f"You’ll get 5 photos of celebrities.\n"
            f"Pick the correct name out of four choices within {QUESTION_TIME} seconds.\n"
            "A single wrong answer or a timeout ends the game.\n"
            "After each answer, the image stays and the correct answer is shown at the top.\n"
            "Good luck!"
        ),
        font=("Segoe UI", 16), fg="white", bg="#3B82F6",
        justify="center", wraplength=640
    ).pack(pady=(10, 40))

    def _start():
        global total_spent_credits, user_credit, who_rounds, who_index
        if user_credit < GAME_COST:
            messagebox.showwarning("Insufficient Credit", "You need more credit to start the game.")
            return
        total_spent_credits += GAME_COST
        user_credit -= GAME_COST
        start_quiz_session(current_mode)
        set_current_log_context()
        update_credit_label()

        who_rounds = load_who_rounds(5)
        if not who_rounds:
            messagebox.showerror("Who am I?", "No valid rows found in the 'WHO' sheet.")
            return
        who_index = 0
        show_who_question()

    RoundedButton(inner, text=f"Start ({GAME_COST} credits)", command=_start,
                  bg1="#10B981", bg2="#059669", width=300, height=60).pack(pady=(0, 40))
    RoundedButton(inner, text="Return to Menu", command=show_menu,
                  bg1="#EF4444", bg2="#DC2626", width=300, height=60).pack()

    cd = RoundedButton(frame, text=f"Current Credit: {user_credit:.2f}RON", command=None,
                       bg1="#1e293b", bg2="#334155", width=400, height=60)
    cd.pack(pady=(30, 0))
    track_credit_widget(cd)
    credit_label.place_forget()


def show_who_question():
    """Main 'Who am I?' round UI: timer, image, four options (more compact so credit is visible)."""
    global who_time_left, who_timer_id
    clear_frame(button_frame)
    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relwidth=1, relheight=1)

    q = who_rounds[who_index]
    # Log "who" question start
    log_q_start_who(q_id=q["id"], options=q["options"])

    total = len(who_rounds)

    # Timer (a bit narrower and closer to the top)
    timer_pill = RoundedButton(
        frame,
        text=f"Time left: {QUESTION_TIME}s | Question {who_index+1}/{total}",
        command=None, bg1="#f59e0b", bg2="#f59e0b", fg="white",
        width=420, height=56
    )
    timer_pill.pack(pady=(26, 8))

    # Prompt (slightly tighter margins)
    tk.Label(
        frame, text="Who is this celebrity?",
        font=("Segoe UI", 19, "bold"),
        fg="white", bg="#0f172a"
    ).pack(pady=(8, 10))

    # Image — smaller JUST for this screen so everything fits comfortably
    IMG_W, IMG_H = 560, 315  # was TF_IMG_W/H (640x360); this is more compact
    img_holder = tk.Frame(frame, bg="#0f172a"); img_holder.pack(pady=(2, 8))
    BORDER_THICK = 6; BORDER_COLOR = "#0f172a"; INNER_BG = "#0f172a"

    border = tk.Frame(
        img_holder, bg=BORDER_THICK and BORDER_COLOR,
        width=IMG_W + BORDER_THICK * 2,
        height=IMG_H + BORDER_THICK * 2,
    )
    border.pack()
    border.pack_propagate(False)

    inner = tk.Frame(border, bg=INNER_BG)
    inner.pack(padx=BORDER_THICK, pady=BORDER_THICK)

    img_label = tk.Label(inner, bg=INNER_BG)
    img_label.pack()
    img_label._photo_ref = None

    def _load_img():
        p = _who_image_path(q["id"])
        try:
            src = Image.open(p).convert("RGB") if p else Image.new("RGB", (IMG_W, IMG_H), (30, 41, 59))
        except Exception:
            src = Image.new("RGB", (IMG_W, IMG_H), (30, 41, 59))
        rounded_rgb = cover_and_round(src, IMG_W, IMG_H, radius=22, bg_hex=APP_BG)
        tkph = ImageTk.PhotoImage(rounded_rgb)
        img_label.config(image=tkph)
        img_label._photo_ref = tkph

    _load_img()

    # Options (2x2) — slightly smaller buttons and tighter spacing
    btn_grid = tk.Frame(frame, bg="#0f172a"); btn_grid.pack(pady=10)
    opts = q["options"]
    btns = []

    def _lock_buttons():
        for b in btns:
            b.command = None
            b.lock_color()

    def _paint(correct_idx, chosen_idx=None):
        for i, b in enumerate(btns):
            if i == correct_idx:
                b.set_fill_color("green"); b.flash_border("green")
            elif chosen_idx is not None and i == chosen_idx:
                b.set_fill_color("red"); b.flash_border("red")

    def _choose(i):
        log_q_end_who(chosen_index=i, correct_index=q["correct_index"])
        stop_who_timer()
        _lock_buttons()
        _paint(q["correct_index"], chosen_idx=i)
        button_frame.after(
            900,
            lambda: _show_who_result_screen(
                q, is_correct=(i == q["correct_index"]),
                on_next=next_who_question
            )
        )
    

    for i in range(4):
        r, c = divmod(i, 2)
        b = RoundedButton(
            btn_grid,
            text=opts[i],
            command=lambda i=i: _choose(i),
            bg1="#3B82F6", bg2="#2563EB",
            width=520,     # was 600
            height=80      # was 90
        )
        b.grid(row=r, column=c, padx=14, pady=10)
        btns.append(b)

    # Credit footer — pulled up slightly so it always shows
    cd = RoundedButton(
        frame,
        text=f"Current Credit: {user_credit:.2f}RON",
        command=None, bg1="#1e293b", bg2="#334155",
        width=380, height=56
    )
    cd.pack(pady=(12, 0))
    track_credit_widget(cd)

    # Timer logic (unchanged, just updates the smaller pill)
    who_time_left = QUESTION_TIME

    def _update_timer():
        timer_pill.set_text(f"Time left: {who_time_left}s | Question {who_index+1}/{total}")

    def _tick():
        global who_timer_id, who_time_left
        who_time_left -= 1
        _update_timer()
        if who_time_left <= 0:
            stop_who_timer()
            log_q_end_who(chosen_index=None, correct_index=q["correct_index"])
            _lock_buttons()
            _paint(q["correct_index"], chosen_idx=None)
            button_frame.after(
                900,
                lambda: _show_who_result_screen(q, is_correct=False, on_next=next_who_question)
            )
        else:
            who_timer_id = root.after(1000, _tick)

    stop_who_timer()
    _update_timer()
    who_timer_id = root.after(1000, _tick)

def next_who_question():
    global who_index
    who_index += 1
    if who_index >= len(who_rounds):
        code = end_quiz_session(won=True) or "WIN"
        show_congratulations(code)
    else:
        show_who_question()



def _show_who_result_screen(q, *, is_correct: bool, on_next):
    clear_frame(button_frame)
    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relwidth=1, relheight=1)

    tk.Label(
        frame, text=q["correct_text"],
        font=("Segoe UI", 36, "bold"),
        fg="#facc15", bg="#0f172a"
    ).pack(pady=(40, 6))

    # --- Image (kept) ---
    img_holder = tk.Frame(frame, bg="#0f172a"); img_holder.pack(pady=(8, 12))
    BORDER_THICK = 8; BORDER_COLOR = "#0f172a"; INNER_BG = "#0f172a"
    border = tk.Frame(img_holder, bg=BORDER_THICK and BORDER_COLOR,
                      width=TF_IMG_W + BORDER_THICK*2,
                      height=TF_IMG_H + BORDER_THICK*2)
    border.pack(); border.pack_propagate(False)
    inner = tk.Frame(border, bg=INNER_BG); inner.pack(padx=BORDER_THICK, pady=BORDER_THICK)
    img_label = tk.Label(inner, bg=INNER_BG); img_label.pack()
    img_label._photo_ref = None

    def _load_img():
        p = _who_image_path(q["id"])
        try:
            src = Image.open(p).convert("RGB") if p else Image.new("RGB", (TF_IMG_W, TF_IMG_H), (30, 41, 59))
        except Exception:
            src = Image.new("RGB", (TF_IMG_W, TF_IMG_H), (30, 41, 59))
        rounded_rgb = cover_and_round(src, TF_IMG_W, TF_IMG_H, radius=26, bg_hex=APP_BG)
        tkph = ImageTk.PhotoImage(rounded_rgb)
        img_label.config(image=tkph); img_label._photo_ref = tkph

    _load_img()

    # >>> ADD THIS BLOCK: show explanation <<<
    explanation_text = (q.get("explanation") or "").strip() or "No explanation provided."
    expl_btn = RoundedButton(
        frame,
        text=explanation_text,
        command=lambda: None,       # decorative
        bg1="#1e293b", bg2="#334155",
        width=900,
        height=120                  # a bit taller so long text isn’t clipped
    )
    expl_btn.pack(pady=(12, 8))
    # <<< END ADDED BLOCK

    btn_row = tk.Frame(frame, bg="#0f172a"); btn_row.pack(pady=(12, 6))
    if is_correct:
        def _go_next_with_loader():
            show_loading_screen(on_next)
        RoundedButton(btn_row, text="Next question", command=_go_next_with_loader,
                      bg1="#3B82F6", bg2="#2563EB", width=300, height=60).pack()
    else:
        RoundedButton(btn_row, text="Finish", command=show_game_over,
                      bg1="#EF4444", bg2="#DC2626", width=300, height=60).pack()

    cd = RoundedButton(frame, text=f"Current Credit: {user_credit:.2f}RON", command=None,
                       bg1="#1e293b", bg2="#334155", width=400, height=60)
    cd.pack(pady=(18, 0))
    track_credit_widget(cd)

# === EVENTS (Put in Order) ASSETS ===
EVENTS_IMG_DIR = "events"

from pathlib import Path
def _history_image_path(qid):
    base = Path(__file__).resolve().parent / EVENTS_IMG_DIR
    qid = str(qid)
    for ext in ("png","jpg","jpeg","PNG","JPG","JPEG"):
        p = base / f"{qid}.{ext}"
        if p.exists():
            return p
    return None


# ===================== PUT IN ORDER (HISTORY) =====================

history_rounds = []
history_index = 0
history_current = None

def build_history_rounds(count):
    """
    Build 'count' rounds, each with 3 events to be ordered by Year (ascending).
    Sheet: 'put_in_order' with columns: ID, Event, Year, Fact, Explanation
    """
    try:
        sheet = client.open_by_key(SPREADSHEET_ID).worksheet("put_in_order")
        rows = sheet.get_all_records()
    except Exception as e:
        print(f"Error reading put_in_order sheet: {e}")
        rows = []

    events = []
    for r in rows:
        try:
            _id   = r.get("ID")
            name  = str(r.get("Event", "")).strip()
            year  = float(str(r.get("Year", "")).replace(",", "").strip())
            fact  = str(r.get("Fact", "")).strip()
            expl  = str(r.get("Explanation", "")).strip()
            if not fact:  # fallback so older sheets still work
                fact = expl
            if _id is None or not name:
                continue
            events.append({
                "ID": _id,
                "Event": name,
                "Year": year,
                "Fact": fact,
                "Explanation": expl,
            })
        except Exception:
            continue

    random.shuffle(events)
    rounds = []
    if len(events) < 3:
        return rounds

    for _ in range(count):
        sel = random.sample(events, 3)
        order = sorted(sel, key=lambda e: e["Year"])  # earliest → latest
        rounds.append({
            "selected": sel,
            "correct_names": [e["Event"] for e in order],
            "title": "Arrange by Year (Earliest → Latest)"
        })
    return rounds



def start_history_sort_mode():
    global current_mode
    current_mode="Put in Order"
    """Rules screen then start the history 'Put in Order' game."""
    clear_frame(button_frame)
    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relx=0.5, rely=0.48, anchor="center")

    title_btn = RoundedButton(
        frame, text="Put in Order", command=None,
        bg1="#1e293b", bg2="#334155", width=500, height=80
    )
    title_btn.pack(pady=(70, 50))

    rules_container = RoundedButton(
        frame, text="", command=None,
        bg1="#3B82F6", bg2="#3B82F6", fg="white",
        width=700, height=420
    )
    rules_container.pack(pady=(0, 30))

    inner = tk.Frame(rules_container, bg="#3B82F6")
    inner.place(relx=0.5, rely=0.5, anchor="center")

    lbl = tk.Label(
        inner,
        text=(
            "You’ll get 4 rounds.\n"
            "Each round: drag the 3 event images into the boxes\n"
            "in chronological order (earliest → latest).\n"
            f"You have {QUESTION_TIME} seconds per round. A wrong order or timeout ends the game.\n"
            "Get all rounds correct to win. Good luck!"
        ),
        font=("Segoe UI", 16), fg="white", bg="#3B82F6",
        justify="center", wraplength=640
    )
    lbl.pack(pady=(10, 40))

    def start_game():
        global total_spent_credits, user_credit, history_rounds, history_index
        if user_credit < GAME_COST:
            messagebox.showwarning("Insufficient Credit", "You need more credit to start the game.")
            return
        total_spent_credits += GAME_COST
        user_credit -= GAME_COST
        update_credit_label()
        start_quiz_session(current_mode)
        set_current_log_context()
        history_rounds = build_history_rounds(4)
        history_index = 0
        if not history_rounds:
            messagebox.showerror("Put in Order", "Not enough valid events in the 'put_in_order' sheet.")
            return
        show_history_topic_countdown(history_rounds[history_index]["title"])

    RoundedButton(
        inner, text=f"Start ({GAME_COST} credits)",
        command=start_game, bg1="#10B981", bg2="#059669",
        width=300, height=60
    ).pack(pady=(0, 40))

    RoundedButton(
        inner, text="Return to Menu",
        command=show_menu, bg1="#EF4444", bg2="#DC2626",
        width=300, height=60
    ).pack()

    credit_display = RoundedButton(
        frame, text=f"Current Credit: {user_credit:.2f}RON",
        command=None, bg1="#1e293b", bg2="#334155",
        width=400, height=60
    )
    credit_display.pack(pady=(30, 0))
    track_credit_widget(credit_display)
    credit_label.place_forget()


def show_history_round():
    """One 'Put in Order' round (3 event thumbnails) with timer, Clear + Check, credit."""
    global history_current, time_left, timer_id

    history_current = history_rounds[history_index]
    sel = list(history_current["selected"])
    # Log round start with the three event names
    log_q_start_sort(kind="events", items_list=[str(e["Event"]) for e in sel])

    name_to_year = { str(e["Event"]): float(e["Year"]) for e in sel }

    clear_frame(button_frame)
    canvas = tk.Canvas(button_frame, bg="#0f172a", highlightthickness=0)
    canvas.place(relwidth=1, relheight=1)
    canvas._flag_photo_refs = []  # keep PhotoImage refs

    W = root.winfo_screenwidth()
    H = root.winfo_screenheight()

    # Title
    title_lbl = tk.Label(
        canvas, text="Arrange by Year (Earliest → Latest)",
        font=("Segoe UI", 36, "bold"), fg="#facc15", bg="#0f172a"
    )
    title_id = canvas.create_window(W // 2, 70, window=title_lbl, anchor="n")

    # Timer
    timer_display = RoundedButton(
        canvas,
        text=f"Time left: {QUESTION_TIME}s | Round {history_index + 1}/{len(history_rounds)}",
        command=None, bg1="#f59e0b", bg2="#f59e0b", fg="white",
        width=540, height=60
    )
    timer_id_win = canvas.create_window(W // 2, 190, window=timer_display)

    # geometry
    # geometry
    TH_W, TH_H = 300, 180     # was 240 x 144 -> a bit larger
    NAME_PAD   = 20
    BORDER_W   = 4

    row1_y = int(H * 0.40)
    row2_y = int(H * 0.63)

    gap = (W - 3 * TH_W) // 4
    centers_x = [int(gap + TH_W/2 + i*(TH_W + gap)) for i in range(3)]

    # drop zones + chevrons
    drop_zones, chevrons = [], []
    drop_contents = [None, None, None]
    BASE_OUTLINE = "#facc15"

    def mk_zone(cx, cy):
        x1, y1 = cx - TH_W/2, cy - TH_H/2
        x2, y2 = cx + TH_W/2, cy + TH_H/2
        return canvas.create_rectangle(x1, y1, x2, y2, outline=BASE_OUTLINE, width=BORDER_W)

    for i, cx in enumerate(centers_x):
        drop_zones.append(mk_zone(cx, row1_y))
        if i < 2:
            ch = canvas.create_text((cx + centers_x[i+1])//2, row1_y, text=">>",
                                    fill="white", font=("Segoe UI", 26, "bold"))
            chevrons.append(ch)

    # draggable groups
    drag_items, occupied_by, groups = {}, [None, None, None], []

    def reset_zone_borders():
        for z in drop_zones:
            canvas.itemconfig(z, outline=BASE_OUTLINE, width=4)

    def glow_zone(i, color):
        canvas.itemconfig(drop_zones[i], outline=color, width=6)

    def register_group(img_id, rec, txt_id=None, rect_id=None):
        rec["img_id"] = img_id
        rec["txt_id"] = txt_id
        rec["rect_id"] = rect_id
        drag_items[img_id] = rec
        if txt_id is not None: drag_items[txt_id] = rec
        if rect_id is not None: drag_items[rect_id] = rec
        groups.append(rec)

    def create_event_thumb(ev, cx, cy):
        # load the image directly — no grey border, no rounded corners
        p = _history_image_path(ev["ID"])
        if p:
            try:
                src = Image.open(p).convert("RGB")
            except Exception:
                src = Image.new("RGB", (45, 55, 72))  # fallback color
        else:
            src = Image.new("RGB", (45, 55, 72))

        # resize to exact thumbnail size
        bmp = src.resize((TH_W, TH_H), Image.LANCZOS)

        ph = ImageTk.PhotoImage(bmp)
        canvas._flag_photo_refs.append(ph)
        img_id = canvas.create_image(cx, cy, image=ph, anchor="center")

        # caption (event name)
        txt_id = canvas.create_text(
            cx, cy + TH_H/2 + NAME_PAD,
            text=ev["Event"], fill="white",
            font=("Segoe UI", 16, "bold")
        )

        # record reference for dragging
        rec = {"event": ev, "home_pos": (cx, cy), "is_box": False}
        register_group(img_id, rec, txt_id=txt_id)
        return img_id



    random.shuffle(sel)
    _ = [create_event_thumb(e, cx, row2_y) for cx, e in zip(centers_x, sel)]

    # drag helpers
    drag_state = {"id": None, "dx": 0, "dy": 0}
    def group_center(rec): return canvas.coords(rec["img_id"])
    def move_group(rec, x, y):
        canvas.coords(rec["img_id"], x, y)
        canvas.coords(rec["txt_id"], x, y + TH_H/2 + NAME_PAD)
        if "border_id" in rec:
            canvas.coords(rec["border_id"], *canvas.coords(rec["img_id"]))  # re-center by copying image center
            # The above line reuses image center. If your canvas coords for polygon differ,
            # replace with a helper similar to rounded_rect_center to redraw or move by delta.

    def snap_to_zone(rec, zi):
        x1, y1, x2, y2 = canvas.coords(drop_zones[zi])
        move_group(rec, (x1+x2)/2, (y1+y2)/2)
    def zone_at(x, y):
        for i, z in enumerate(drop_zones):
            x1, y1, x2, y2 = canvas.coords(z)
            if x1 <= x <= x2 and y1 <= y <= y2:
                return i
        return None
    def item_slot(rec):
        for i, occ in enumerate(occupied_by):
            if occ is rec: return i
        return None
    def free_slot(rec):
        i = item_slot(rec)
        if i is not None:
            occupied_by[i] = None
            drop_contents[i] = None

    def start_drag(evt):
        item = canvas.find_closest(evt.x, evt.y)[0]
        rec = drag_items.get(item)
        if not rec: return
        cx, cy = group_center(rec)
        drag_state.update(id=rec, dx=evt.x - cx, dy=evt.y - cy)

    def do_drag(evt):
        rec = drag_state["id"]
        if not rec: return
        move_group(rec, evt.x - drag_state["dx"], evt.y - drag_state["dy"])

    def end_drag(evt):
        rec = drag_state["id"]
        if not rec: return
        drag_state["id"] = None
        cx, cy = group_center(rec)
        zi = zone_at(cx, cy)
        if zi is None:
            free_slot(rec)
            hx, hy = rec["home_pos"]
            move_group(rec, hx, hy)
        else:
            if occupied_by[zi] and occupied_by[zi] is not rec:
                ev = occupied_by[zi]
                free_slot(ev)
                hx, hy = ev["home_pos"]
                move_group(ev, hx, hy)
            free_slot(rec)
            snap_to_zone(rec, zi)
            occupied_by[zi] = rec
            drop_contents[zi] = rec["event"]["Event"]

    canvas.bind("<Button-1>", start_drag)
    canvas.bind("<B1-Motion>", do_drag)
    canvas.bind("<ButtonRelease-1>", end_drag)

    def lock_all():
        canvas.unbind("<Button-1>")
        canvas.unbind("<B1-Motion>")
        canvas.unbind("<ButtonRelease-1>")

    # timer
    time_left = QUESTION_TIME
    def update_timer_text():
        timer_display.set_text(
            f"Time left: {time_left}s | Round {history_index+1}/{len(history_rounds)}"
        )

    # animations shared with country
    def float_out_title_and_timer(on_done):
        steps = 14; dy = -10
        def step(k=0):
            canvas.move(title_id, 0, dy)
            canvas.move(timer_id_win, 0, dy)
            if k < steps:
                canvas.after(16, step, k+1)
            else:
                try:
                    canvas.itemconfigure(title_id, state="hidden")
                    canvas.itemconfigure(timer_id_win, state="hidden")
                except Exception:
                    pass
                on_done()
        step()

    def lift_items(up_pixels=170, on_done=None):
        steps = 14
        per = -int(up_pixels / steps)

        movers = []
        for z in drop_zones: movers.append((canvas.move, (z, 0, per)))
        for ch in chevrons:  movers.append((canvas.move, (ch, 0, per)))
        for rec in groups:
            movers.append((lambda iid: canvas.move(iid, 0, per), (rec["img_id"],)))
            movers.append((lambda tid: canvas.move(tid, 0, per), (rec["txt_id"],)))
            hx, hy = rec["home_pos"]
            rec["home_pos"] = (hx, hy + per)

        def step(k=0):
            for fn, args in movers: fn(*args)
            if k < steps:
                canvas.after(16, step, k+1)
            else:
                if on_done: on_done()
        step()

    def _auto_fill_unplaced(on_done):
        empty_idxs = [i for i, v in enumerate(drop_contents) if v is None]
        free_recs = [rec for rec in groups if item_slot(rec) is None]
        if not empty_idxs or not free_recs:
            on_done(); return

        pairs = list(zip(free_recs, empty_idxs))
        def zone_center(zi):
            x1, y1, x2, y2 = canvas.coords(drop_zones[zi])
            return (x1+x2)/2, (y1+y2)/2

        def animate_move(rec, dx, dy, steps=12, on_end=None):
            cx, cy = group_center(rec)
            mx, my = (dx - cx)/steps, (dy - cy)/steps
            def step(k=0, x=cx, y=cy):
                nx, ny = x+mx, y+my
                move_group(rec, nx, ny)
                if k < steps-1:
                    canvas.after(16, step, k+1, nx, ny)
                else:
                    move_group(rec, dx, dy)
                    if on_end: on_end()
            step()

        def place_one(i=0):
            if i >= len(pairs): on_done(); return
            rec, zi = pairs[i]
            dx, dy = zone_center(zi)
            animate_move(rec, dx, dy,
                on_end=lambda: (
                    occupied_by.__setitem__(zi, rec),
                    drop_contents.__setitem__(zi, rec["event"]["Event"]),
                    place_one(i+1)
                )
            )
        place_one()

    def evaluate_and_feedback(from_timeout=False):
        lock_all()
        try: btn_row.place_forget()
        except Exception: pass

        correct_names = history_current["correct_names"]
        user_order = drop_contents[:]
        full = None not in user_order
        is_correct = full and (user_order == correct_names)

        for i in range(3):
            glow_zone(i, "green" if is_correct else "red")

        def _continue():
            float_out_title_and_timer(
                on_done=lambda: lift_items(
                    on_done=lambda: _render_history_explanations(
                        canvas=canvas,
                        centers=centers_x,
                        top_y=(row1_y - 10) + int(TH_H * 0.55) + 42,
                        selected_records=sel,
                        drop_contents=drop_contents
                    ) or _add_footer(is_correct)
                )
            )

        if from_timeout and (None in drop_contents):
            _auto_fill_unplaced(on_done=lambda: root.after(650, _continue))
        else:
            root.after(650, _continue)

    def _add_footer(is_correct):
        footer = tk.Frame(button_frame, bg="#0f172a")
        footer.place(relx=0.5, rely=0.85, anchor="center")
        if is_correct:
            RoundedButton(
                footer, text="Next round",
                command=lambda: show_loading_screen(next_history_round),
                bg1="#3B82F6", bg2="#2563EB", width=300, height=60
            ).pack()
        else:
            RoundedButton(
                footer, text="Finish",
                command=show_game_over, bg1="#EF4444", bg2="#DC2626",
                width=300, height=60
            ).pack()

    # countdown
    def countdown():
        global time_left, timer_id
        time_left -= 1
        update_timer_text()
        if time_left <= 0:
            if timer_id:
                root.after_cancel(timer_id); timer_id = None
            evaluate_and_feedback(from_timeout=True)
        else:
            timer_id = root.after(1000, countdown)

    update_timer_text()
    if timer_id:
        root.after_cancel(timer_id); timer_id = None
    timer_id = root.after(1000, countdown)

    # bottom controls
    btn_row = tk.Frame(button_frame, bg="#0f172a")
    btn_row.place(relx=0.5, rely=0.86, anchor="center")

    def clear_positions():
        for i in range(3):
            occupied_by[i] = None
            drop_contents[i] = None
        for rec in groups:
            hx, hy = rec["home_pos"]
            move_group(rec, hx, hy)
        reset_zone_borders()

    RoundedButton(
        btn_row, text="Clear",
        command=clear_positions, bg1="#14B8A6", bg2="#0D9488",
        width=220, height=60
    ).pack(side="left", padx=18)

    def check_answer():
        if None in drop_contents:
            # simple inline bubble
            show_bubble(check_btn, "Fill all the places")
            return
        global timer_id
        if timer_id: root.after_cancel(timer_id)
        evaluate_and_feedback()

    check_btn = RoundedButton(
        btn_row, text="Check Answer", command=check_answer,
        bg1="#3B82F6", bg2="#2563EB", width=260, height=60
    )
    check_btn.pack(side="left", padx=18)

    # bubble helper reused
    def show_bubble(anchor_widget, text, duration=1200):
        x = anchor_widget.winfo_rootx() + anchor_widget.winfo_width() // 2
        y = anchor_widget.winfo_rooty() - 10
        tip = tk.Toplevel(root); tip.overrideredirect(True); tip.attributes("-topmost", True)
        lbl = tk.Label(tip, text=text, bg="#111827", fg="#fca5a5",
                       font=("Segoe UI", 11, "bold"), padx=10, pady=6,
                       bd=1, relief="solid")
        lbl.pack(); tip.update_idletasks()
        tip.geometry(f"+{x - tip.winfo_width() // 2}+{y - tip.winfo_height()}")
        root.after(duration, tip.destroy)

    # credit footer
    credit_display = RoundedButton(
        button_frame, text=f"Current Credit: {user_credit:.2f}RON",
        command=None, bg1="#1e293b", bg2="#334155",
        width=400, height=60
    )
    credit_display.place(relx=0.5, rely=0.94, anchor="center")
    track_credit_widget(credit_display)

def next_history_round():
    global history_index
    history_index += 1
    if history_index >= len(history_rounds):
        code = end_quiz_session(won=True) or "WIN"
        show_congratulations(code)
    else:
        show_history_topic_countdown(history_rounds[history_index]["title"])




def show_history_topic_countdown(topic):
    clear_frame(button_frame)
    frame = tk.Frame(button_frame, bg="#0f172a")
    frame.place(relwidth=1, relheight=1)

    ack_msg = random.choice(TOPIC_ACK_MESSAGES)
    tk.Label(frame, text=topic, font=("Segoe UI", 60, "bold"),
             fg="#34d399", bg="#0f172a").pack(pady=(60, 10))
    tk.Label(frame, text=ack_msg, font=("Segoe UI", 32, "bold"),
             fg="#fbbf24", bg="#0f172a").pack(pady=(0, 40))

    num_lbl = tk.Label(frame, text="", font=("Segoe UI", 180, "bold"),
                       fg="white", bg="#0f172a")
    num_lbl.pack()

    def pulse(phase=0):
        if phase >= 10:
            num_lbl.config(font=("Segoe UI", 180, "bold")); return
        size = 180 + (20 if phase % 2 == 0 else 0)
        num_lbl.config(font=("Segoe UI", size, "bold"))
        frame.after(20, lambda: pulse(phase+1))

    def show_num(n):
        if n == -1:
            num_lbl.config(text="GO!")
            pulse(0)
            frame.after(600, show_history_round)
        else:
            num_lbl.config(text=str(n))
            pulse(0)
            frame.after(1000, lambda: show_num(n-1))

    show_num(3)


def _render_history_explanations(
    *, canvas: tk.Canvas, centers, top_y, selected_records, drop_contents
):
    """
    Show 3 text cards: BIG Year as title, then the Fact text.
    No event names appear here.
    """
    if not hasattr(canvas, "_card_img_refs"):
        canvas._card_img_refs = []

    CARD_W, CARD_H = 420, 220
    RADIUS = 18

    canvas.update_idletasks()
    H = canvas.winfo_height() or root.winfo_screenheight()

    DESIRED_GAP = 22
    RESERVED_BOTTOM = 170
    SLIDE_EXTRA = 90

    rest_center_y = min(max(100 + CARD_H//2, top_y + DESIRED_GAP),
                        H - RESERVED_BOTTOM - CARD_H//2)
    start_center_y = min(rest_center_y + SLIDE_EXTRA, H - RESERVED_BOTTOM)

    # Fill missing names with defaults from selected records
    names = drop_contents[:]
    for i, n in enumerate(names):
        if n is None:
            names[i] = str(selected_records[i].get("Event"))

    # map: Event → (Year, Fact)
    info = {
        str(r["Event"]): (r.get("Year", ""), r.get("Fact", "") or r.get("Explanation", ""))
        for r in selected_records
    }

    cards = []

    def rounded_rect(x1, y1, x2, y2, r=RADIUS, **kw):
        pts = [
            x1+r, y1,   x2-r, y1,   x2, y1,   x2, y1+r,
            x2, y2-r,   x2, y2,     x2-r, y2, x1+r, y2,
            x1, y2,     x1, y2-r,   x1, y1+r, x1, y1
        ]
        return canvas.create_polygon(pts, smooth=True, **kw)

    for cx, name in zip(centers, names):
        x1 = cx - CARD_W//2
        y1 = start_center_y - CARD_H//2
        x2 = cx + CARD_W//2
        y2 = start_center_y + CARD_H//2

        bg_id = rounded_rect(x1, y1, x2, y2, r=RADIUS, fill="#1e293b", outline="")

        year, fact = info.get(name, ("", ""))
        year_txt = "" if year == "" else f"{int(year)}"

        # BIG year title (no event name)
        year_id = canvas.create_text(
            (x1+x2)//2, y1+18,
            text=year_txt,
            fill="#facc15",
            font=("Segoe UI", 28, "bold"),
            anchor="n"
        )

        # Fact body below
        fact_id = canvas.create_text(
            (x1+x2)//2, y1+70,
            text=(fact or " "),
            fill="#e5e7eb",
            font=("Segoe UI", 12),
            width=CARD_W - 2*18,
            anchor="n",
            justify="center"
        )

        cards.append((bg_id, year_id, fact_id))

    # slide-up animation
    target_dy = -(start_center_y - rest_center_y)
    steps = 16
    per = int(target_dy/steps) if steps else target_dy
    remainder = target_dy - steps*per

    def step(k=0):
        for ids in cards:
            for _id in ids:
                canvas.move(_id, 0, per)
        if k < steps:
            canvas.after(16, step, k+1)
        else:
            if remainder:
                for ids in cards:
                    for _id in ids:
                        canvas.move(_id, 0, remainder)
    step()







# === BUTTON LAYOUT CONFIG ===
colors = [
    ("#6366F1", "#8B5CF6"), ("#10B981", "#059669"), ("#F59E0B", "#D97706"),
    ("#EF4444", "#DC2626"), ("#3B82F6", "#2563EB"), ("#EC4899", "#DB2777"),
    ("#14B8A6", "#0D9488"), ("#F97316", "#EA580C")
]

rows = [
    [(0.29, 0.25, 628, 130), (0.730, 0.25, 628, 130)],
    [(0.187, 0.48, 315, 200), (0.425, 0.48, 315, 200), (0.662, 0.48, 315, 200), (0.866, 0.5945, 205, 453)],
    [(0.2455, 0.725, 497, 175), (0.6035, 0.725, 497, 175)],
]

# === CREDIT TRACKING ===
credit_label = tk.Label(root, text="Credit: 0.00RON", font=("Segoe UI", 20), fg="#f8fafc", bg="#0f172a")
credit_label.place(relx=0.5, rely=0.94, anchor="center")

def update_credit_label():
    _prune_credit_widgets()
    credit_label.config(text=f"Credit: {user_credit:.2f}RON")
    for w in list(credit_widgets):
        try:
            if w.winfo_exists():
                w.set_text(f"Current Credit: {user_credit:.2f}RON")
        except Exception:
            credit_widgets.discard(w)


threading.Thread(target=monitor_credits, daemon=True).start()

# === QUIZ CONTAINER ===
game_frame = tk.Frame(root, bg="#0f172a")
question_label = tk.Label(game_frame, text="", font=("Segoe UI", 24, "bold"), fg="white", bg="#0f172a", wraplength=1000)
question_label.pack(pady=40)
timer_label = tk.Label(game_frame, text="", font=("Segoe UI", 20), fg="#f87171", bg="#0f172a")
timer_label.pack(pady=10)

answer_buttons = []
for _ in range(4):
    container = tk.Frame(game_frame, bg="#0f172a")
    container.pack(pady=10)
    btn = RoundedButton(container, text="", command=lambda: None, bg1="#3B82F6", bg2="#2563EB", width=600, height=80)
    btn.pack()
    answer_buttons.append(btn)



# === MAIN WRAP-UP ===
place_language_flags()
show_menu()
root.mainloop()