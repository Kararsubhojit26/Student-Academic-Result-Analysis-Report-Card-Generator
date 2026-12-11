#!/usr/bin/env python3
"""
Result Chatbot - an OFFLINE assistant for the
"Student Academic Result Analysis & Report Card Generator" workbook.

* Pure Python standard library (no pip install, no internet needed).
* Reads the workbook directly (Final_Data_Sheet + Rating sheets) and reloads it
  automatically whenever the .xlsx is saved, so answers always match the data.
* Chat window (Tkinter) or terminal chat:   python result_chatbot.py [--cli] [workbook.xlsx]
* Optional online AI mode (off by default, never needed): set the environment variable
  GEMINI_API_KEY and start a question with "/ai ". The key is NEVER stored in this file.
"""
import os, re, sys, json, zipfile, difflib, urllib.request
import xml.etree.ElementTree as ET

DEFAULT_BOOK = "Student_Academic_Result_Analysis_and_Report_Card.xlsx"
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}


# ----------------------------------------------------------------- workbook reader (stdlib only)
def _col(ref):
    letters = re.match(r"[A-Z]+", ref).group(0)
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def read_workbook(path):
    """Return {sheet name: {(row, col): value}} using the values Excel cached in the file."""
    import io
    with open(path, "rb") as fh:            # read once into memory so Excel keeping the file open is not a problem
        z = zipfile.ZipFile(io.BytesIO(fh.read()))
    shared = []
    if "xl/sharedStrings.xml" in z.namelist():
        for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall("m:si", NS):
            shared.append("".join(t.text or "" for t in si.iter("{%s}t" % NS["m"])))
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
    out = {}
    for sh in wb.find("m:sheets", NS):
        target = rels[sh.get("{%s}id" % NS["r"])].lstrip("/")
        target = target if target.startswith("xl/") else "xl/" + target
        cells = {}
        for c in ET.fromstring(z.read(target)).iter("{%s}c" % NS["m"]):
            v = c.find("m:v", NS)
            t = c.get("t")
            if t == "inlineStr":
                val = "".join(x.text or "" for x in c.iter("{%s}t" % NS["m"]))
            elif v is None or v.text is None:
                continue
            elif t == "s":
                val = shared[int(v.text)]
            elif t in ("str", "e"):
                val = v.text
            elif t == "b":
                val = bool(int(v.text))
            else:
                val = float(v.text)
                val = int(val) if val.is_integer() else val
            ref = c.get("r")
            cells[(int(re.search(r"\d+", ref).group(0)), _col(ref))] = val
        out[sh.get("name")] = cells
    return out


class Data:
    SUBJECT_ALIASES = {
        "dsa": ["dsa", "data structure", "data structures"],
        "java": ["java", "oops", "java oops", "oop"],
        "computer architecture": ["computer architecture", "architecture", "coa", "ca"],
        "mobile": ["mobile", "mobile computing"],
        "software": ["software", "software design", "sd"],
        "design": ["design & analysis", "design and analysis", "daa", "analysis", "design"],
    }

    def __init__(self, path):
        self.path = path
        self.mtime = None
        self.load()

    def load(self):
        self.mtime = os.path.getmtime(self.path)
        book = read_workbook(self.path)
        if "Final_Data_Sheet" not in book:
            raise ValueError("This workbook has no 'Final_Data_Sheet' sheet. Open the Report Card workbook.")
        fd, rt = book["Final_Data_Sheet"], book.get("Rating", {})
        self.pass_mark = rt.get((30, 3), 40)
        self.min_att = rt.get((31, 3), 0.75)
        self.subjects = [fd[(7, c)] for c in range(6, 12)]          # F..K
        self.branch = {rt[(r, 9)]: rt.get((r, 11), rt[(r, 9)]) for r in range(25, 29) if (r, 9) in rt}
        self.students = []
        r = 8
        while (r, 2) in fd and fd[(r, 2)] != "":
            g = lambda c: fd.get((r, c))
            self.students.append(dict(
                id=g(2), name=str(g(3)), cls=g(4), att=g(5),
                marks={s: g(6 + i) for i, s in enumerate(self.subjects)},
                total=g(12), pct=g(13), sgpa=g(15), backlogs=g(16), result=g(17),
                grade=g(18), rank=g(19), sec_rank=g(20), stars=g(21)))
            r += 1

    def refresh(self):
        try:
            if os.path.getmtime(self.path) != self.mtime:
                self.load()
                return True
        except Exception:
            pass                      # file busy / being saved: keep the data already loaded
        return False


# ----------------------------------------------------------------- understanding the question
def avg(xs):
    xs = [x for x in xs if isinstance(x, (int, float))]
    return sum(xs) / len(xs) if xs else 0


class Bot:
    HELP = ("You can ask me things like:\n"
            "  - tell me about Muskan Saini      (or: student 101)\n"
            "  - top 5 students                  /  top 3 in CSE\n"
            "  - who failed?                     /  who failed in IT\n"
            "  - pass percentage of EE\n"
            "  - average sgpa of ME              /  compare classes\n"
            "  - highest marks in DSA            /  average of java\n"
            "  - attendance shortage             /  how many students in CSE\n"
            "  - students with backlogs          /  lowest sgpa\n"
            "Type 'reload' to re-read the workbook, 'help' to see this again.")

    def __init__(self, data):
        self.d = data
        self.last_student = None

    # ---- entity finders
    def find_class(self, q):
        for full, code in self.d.branch.items():
            if re.search(r"\b%s\b" % re.escape(str(code).lower()), q) or full.lower() in q:
                return full
        return None

    def find_subject(self, q):
        best = None
        for s in self.d.subjects:
            low = s.lower()
            key = next((k for k in self.d.SUBJECT_ALIASES if k in low), None)
            names = [low] + (self.d.SUBJECT_ALIASES.get(key, []) if key else [])
            for n in names:
                if re.search(r"\b%s\b" % re.escape(n), q) and (best is None or len(n) > best[0]):
                    best = (len(n), s)
        return best[1] if best else None

    def find_student(self, q):
        m = re.search(r"\b(\d{3,4})\b", q)
        if m:
            for s in self.d.students:
                if str(s["id"]) == m.group(1):
                    return s
        hits = [s for s in self.d.students if s["name"].lower() in q]
        if hits:
            return max(hits, key=lambda s: len(s["name"]))
        words = [w for w in re.findall(r"[a-z]+", q) if len(w) > 2]
        names = {s["name"].lower(): s for s in self.d.students}
        for n, s in names.items():                      # first + last name typed together
            parts = n.split()
            if len(parts) >= 2 and parts[0] in words and parts[-1] in words:
                return s
        close = difflib.get_close_matches(q.strip(), list(names), n=1, cutoff=0.8)
        if close:
            return names[close[0]]
        # fuzzy: any two consecutive words
        for i in range(len(words) - 1):
            c = difflib.get_close_matches(words[i] + " " + words[i + 1], list(names), n=1, cutoff=0.85)
            if c:
                return names[c[0]]
        return None

    def pool(self, cls):
        return [s for s in self.d.students if cls is None or s["cls"] == cls]

    @staticmethod
    def label(cls):
        return cls if cls else "all classes"

    # ---- formatting
    def profile(self, s):
        self.last_student = s
        d = self.d
        lines = [f"{s['name']}  (Admission {s['id']}, {s['cls']})",
                 f"Result: {s['result']}   SGPA: {s['sgpa']:.2f}   Grade: {s['grade']}   Stars: {s['stars']}/5",
                 f"Total: {s['total']} / {100 * len(d.subjects)}  ({s['pct'] * 100:.1f}%)   Backlogs: {s['backlogs']}",
                 f"Overall rank: {s['rank']} of {len(d.students)}   Rank in class: {s['sec_rank']}",
                 f"Attendance: {s['att'] * 100:.0f}%" + ("   (below minimum %.0f%%)" % (d.min_att * 100) if s["att"] < d.min_att else ""),
                 "Marks:"]
        for sub, m in s["marks"].items():
            lines.append(f"   {sub:<24}{m:>4}" + ("   <- below pass mark" if m < d.pass_mark else ""))
        return "\n".join(lines)

    def table(self, rows, title):
        out = [title]
        for i, s in enumerate(rows, 1):
            out.append(f"{i:>2}. {s['name']:<20} {s['cls']:<11} SGPA {s['sgpa']:.2f}  Total {s['total']}  {s['result']}")
        return "\n".join(out) if rows else title + "\n   (none)"

    # ---- main entry
    def ask(self, text):
        if self.d.refresh():
            note = "(workbook changed - data reloaded)\n"
        else:
            note = ""
        q = " ".join(text.lower().strip().split())
        if not q:
            return ""
        if q in ("help", "?", "hi", "hello", "hey"):
            return note + "Hello! I answer questions from your result workbook, fully offline.\n" + self.HELP
        if q in ("reload", "refresh"):
            self.d.load()
            return f"Reloaded. {len(self.d.students)} students in the workbook."
        try:
            return note + self.answer(q)
        except Exception as e:        # never crash the chat window
            return f"Sorry, I hit a problem answering that ({type(e).__name__}: {e}). Try rephrasing, or type 'help'."

    def answer(self, q):
        d = self.d
        cls = self.find_class(q)
        sub = self.find_subject(q)
        stu = self.find_student(q)
        n = re.search(r"\b(?:top|best|first|bottom|last|lowest|worst)\s+(\d{1,2})\b", q)
        n = int(n.group(1)) if n else None
        pronoun = re.search(r"\b(he|she|his|her|him|this student)\b", q) and self.last_student

        # 1. one student
        if stu or (pronoun and not any(k in q for k in ("top", "who", "how many", "class"))):
            s = stu or self.last_student
            if sub and ("mark" in q or "score" in q or "in " in q):
                return f"{s['name']} scored {s['marks'][sub]} in {sub}."
            if "sgpa" in q and "rank" not in q:
                return f"{s['name']}'s SGPA is {s['sgpa']:.2f}."
            if "rank" in q:
                return f"{s['name']} is rank {s['rank']} overall and rank {s['sec_rank']} in {s['cls']}."
            if "attendance" in q:
                return f"{s['name']}'s attendance is {s['att'] * 100:.0f}%."
            if "result" in q or "pass" in q or "fail" in q:
                return f"{s['name']}: {s['result']} with {s['backlogs']} backlog(s)."
            return self.profile(s)

        # 2. counts
        if re.search(r"how many|number of|count|total students", q) and not any(k in q for k in ("fail", "pass", "backlog", "shortage")):
            p = self.pool(cls)
            return f"There are {len(p)} students in {self.label(cls)}."

        # 3. fail / backlog lists
        if any(k in q for k in ("fail", "backlog", "not pass", "arrear")):
            p = [s for s in self.pool(cls) if s["backlogs"]]
            if "how many" in q or "count" in q:
                return f"{len(p)} students have at least one failed subject in {self.label(cls)}."
            rows = sorted(p, key=lambda s: -s["backlogs"])
            out = [f"Students with backlogs in {self.label(cls)}: {len(rows)}"]
            for s in rows:
                bad = ", ".join(k for k, v in s["marks"].items() if v < d.pass_mark)
                out.append(f"  - {s['name']} ({s['cls']}): {bad}")
            return "\n".join(out)

        # 4. attendance shortage
        if "shortage" in q or ("attendance" in q and any(k in q for k in ("below", "low", "less", "short"))):
            p = sorted([s for s in self.pool(cls) if s["att"] < d.min_att], key=lambda s: s["att"])
            out = [f"Students below {d.min_att * 100:.0f}% attendance in {self.label(cls)}: {len(p)}"]
            out += [f"  - {s['name']} ({s['cls']}): {s['att'] * 100:.0f}%" for s in p[:25]]
            if len(p) > 25:
                out.append(f"  ... and {len(p) - 25} more")
            return "\n".join(out)

        # 5. pass percentage
        if "pass" in q and ("percent" in q or "%" in q or "rate" in q or "result" in q or "how many" in q):
            p = self.pool(cls)
            ok = sum(1 for s in p if s["result"] == "PASS")
            return f"{cls or 'All classes'}: {ok} of {len(p)} passed ({100 * ok / len(p):.1f}%), {len(p) - ok} failed."

        # 6. comparisons
        if "compare" in q or "each class" in q or "by class" in q or "all classes" in q:
            out = ["Class comparison:"]
            for c in d.branch:
                p = self.pool(c)
                ok = sum(1 for s in p if s["result"] == "PASS")
                out.append(f"  {c:<11} students {len(p):>3}   pass {100 * ok / len(p):5.1f}%   avg SGPA {avg([s['sgpa'] for s in p]):.2f}   avg attendance {avg([s['att'] for s in p]) * 100:.0f}%")
            return "\n".join(out)

        # 7. subject questions
        if sub:
            p = self.pool(cls)
            vals = [(s["marks"][sub], s) for s in p]
            if any(k in q for k in ("highest", "max", "top", "best", "topper")):
                hi = max(v for v, _ in vals)
                names = ", ".join(f"{s['name']} ({s['cls']})" for v, s in vals if v == hi)
                return f"Highest in {sub} ({self.label(cls)}): {hi} - {names}"
            if any(k in q for k in ("lowest", "min", "worst", "weak")):
                lo = min(v for v, _ in vals)
                names = ", ".join(f"{s['name']} ({s['cls']})" for v, s in vals if v == lo)
                return f"Lowest in {sub} ({self.label(cls)}): {lo} - {names}"
            nf = sum(1 for v, _ in vals if v < d.pass_mark)
            return (f"{sub} ({self.label(cls)}): average {avg([v for v, _ in vals]):.1f}, highest {max(v for v, _ in vals)}, "
                    f"lowest {min(v for v, _ in vals)}, {nf} below the pass mark of {d.pass_mark}.")

        # 8. averages
        if "average" in q or "avg" in q or "mean" in q:
            p = self.pool(cls)
            if "attendance" in q:
                return f"Average attendance in {self.label(cls)}: {avg([s['att'] for s in p]) * 100:.1f}%."
            if "mark" in q or "total" in q:
                return f"Average total marks in {self.label(cls)}: {avg([s['total'] for s in p]):.1f} out of {100 * len(d.subjects)}."
            if "subject" in q:
                return "Average marks by subject (%s):\n" % self.label(cls) + "\n".join(
                    f"  {s:<24}{avg([x['marks'][s] for x in p]):.1f}" for s in d.subjects)
            return f"Average SGPA in {self.label(cls)}: {avg([s['sgpa'] for s in p]):.2f}."

        # 9. rankings
        asc = any(k in q for k in ("bottom", "lowest", "worst", "last", "weakest"))
        if n or any(k in q for k in ("top", "topper", "best", "rank", "highest", "lowest", "leader", "toppers")):
            p = self.pool(cls)
            key = (lambda s: (s["sgpa"], s["total"])) if not asc else (lambda s: (-s["sgpa"], -s["total"]))
            k = n or (1 if ("topper" in q and "toppers" not in q) or "highest" in q or "lowest" in q else 5)
            rows = sorted(p, key=key, reverse=True)[:k]
            return self.table(rows, f"{'Bottom' if asc else 'Top'} {len(rows)} by SGPA in {self.label(cls)}:")

        # 10. a class on its own -> quick summary
        if cls:
            p = self.pool(cls)
            ok = sum(1 for s in p if s["result"] == "PASS")
            best = max(p, key=lambda s: (s["sgpa"], s["total"]))
            return (f"{cls}: {len(p)} students, {ok} passed ({100 * ok / len(p):.1f}%), average SGPA {avg([s['sgpa'] for s in p]):.2f}, "
                    f"average attendance {avg([s['att'] for s in p]) * 100:.0f}%. Topper: {best['name']} ({best['sgpa']:.2f}).")

        # 11. overall summary
        if any(k in q for k in ("summary", "overview", "overall", "dashboard", "statistics", "stats")):
            return self.answer("compare classes") + "\n\n" + self.answer("pass percentage")

        # fallback: suggest near matches
        names = [s["name"] for s in d.students]
        w = [x for x in re.findall(r"[a-z]+", q) if len(x) > 3]
        guess = {m for x in w for m in difflib.get_close_matches(x.title(), [n.split()[0] for n in names], n=2, cutoff=0.7)}
        extra = ("\nDid you mean a student named: " + ", ".join(sorted(guess)) + "?") if guess else ""
        return "Sorry, I could not understand that." + extra + "\n" + self.HELP


# ----------------------------------------------------------------- friendly AI mode (optional, needs a key)
HERE = os.path.dirname(os.path.abspath(__file__))
KEY_FILE = os.path.join(HERE, "gemini_key.txt")     # local only - listed in .gitignore, never commit it


def load_key():
    """Key comes from the GEMINI_API_KEY environment variable or a local gemini_key.txt. Never hard-coded."""
    k = os.environ.get("GEMINI_API_KEY", "").strip()
    if not k and os.path.exists(KEY_FILE):
        k = open(KEY_FILE, encoding="utf-8").read().strip()
    return k


def save_key(k):
    with open(KEY_FILE, "w", encoding="utf-8") as f:
        f.write(k.strip())
    try:
        os.chmod(KEY_FILE, 0o600)
    except OSError:
        pass


def data_digest(bot):
    """A compact, factual summary of the workbook that the AI is allowed to use."""
    d = bot.d
    out = [f"Students: {len(d.students)}. Pass mark per subject: {d.pass_mark}. Minimum attendance: {d.min_att * 100:.0f}%.",
           bot.answer("compare classes"), bot.answer("average marks by subject"),
           bot.answer("top 10 students"), bot.answer("who failed")]
    return "\n\n".join(out)


def gemini(prompt, key):
    last = None
    for model in (os.environ.get("GEMINI_MODEL", "gemini-2.0-flash"), "gemini-1.5-flash"):
        req = urllib.request.Request(
            f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent",
            data=json.dumps({"contents": [{"parts": [{"text": prompt}]}],
                             "generationConfig": {"temperature": 0.4}}).encode(),
            headers={"Content-Type": "application/json", "x-goog-api-key": key})
        try:
            with urllib.request.urlopen(req, timeout=30) as r:
                return json.load(r)["candidates"][0]["content"]["parts"][0]["text"].strip()
        except Exception as e:
            last = e
    raise last


FRIENDLY_RULES = ("You are 'Result Buddy', a warm, encouraging assistant for teachers and students using a result workbook. "
                  "Reply in a friendly, natural tone (short sentences, plain English, an occasional emoji is fine). "
                  "Use ONLY the facts below - never invent marks, names or numbers. If the answer is not in the facts, say so kindly and "
                  "suggest what you can answer. Keep it brief; use a short list when it helps.")


class Chat:
    """Routes every message: offline engine always works; friendly AI mode is added on top when a key is present."""

    SMALL = {r"^(hi|hello|hey|good (morning|afternoon|evening))\b": "Hello! I'm Result Buddy. Ask me about any student, class or subject.",
             r"\b(thanks|thank you|thx)\b": "You're welcome! Anything else you'd like to know?",
             r"\b(who are you|your name)\b": "I'm Result Buddy, your assistant for this result workbook.",
             r"^(bye|goodbye)\b": "Bye! Come back any time."}

    def __init__(self, bot):
        self.bot = bot
        self.ai_on = True

    def status(self):
        return "AI mode ON (friendly answers)" if (load_key() and self.ai_on) else "Offline mode (no key set)" if not load_key() else "AI mode OFF (offline answers)"

    def handle(self, text):
        t = text.strip()
        low = t.lower()
        if low.startswith("/key "):
            save_key(t[5:])
            return "Key saved on this computer only (gemini_key.txt). AI mode is ready - ask me anything!"
        if low in ("/ai on", "/ai off"):
            self.ai_on = low.endswith("on")
            return self.status()
        if low in ("/status", "status"):
            return self.status()
        if low.startswith("/ai "):
            t, low = t[4:], t[4:].lower()
        for pat, msg in self.SMALL.items():
            if re.search(pat, low):
                return msg
        offline = self.bot.ask(t)
        key = load_key()
        if not (key and self.ai_on) or low in ("help", "reload", "refresh"):
            return offline
        facts = "" if offline.startswith("Sorry, I could not understand") else offline
        prompt = (FRIENDLY_RULES + "\n\nWORKBOOK SUMMARY:\n" + data_digest(self.bot) +
                  ("\n\nFACTS FOR THIS QUESTION:\n" + facts if facts else "") + "\n\nUSER QUESTION: " + t)
        try:
            return gemini(prompt, key)
        except Exception as e:
            return offline + f"\n\n(AI mode could not reach Google: {type(e).__name__}. Showing the offline answer instead.)"


def reply(chat, text):
    return chat.handle(text)


# ----------------------------------------------------------------- user interfaces
def run_cli(bot):
    print(f"Result Chatbot - {bot.status()}. Type 'help' for examples, '/key YOUR_KEY' to enable AI, 'exit' to quit.\n")
    while True:
        try:
            t = input("You: ")
        except (EOFError, KeyboardInterrupt):
            break
        if t.strip().lower() in ("exit", "quit"):
            break
        print("Bot:", bot.handle(t), "\n")


def run_gui(bot):
    import tkinter as tk
    from tkinter import scrolledtext
    root = tk.Tk()
    root.title("Result Buddy - result chatbot")
    root.geometry("820x640")
    root.configure(bg="#EAF3FC")
    box = scrolledtext.ScrolledText(root, wrap="word", font=("Consolas", 10), bg="white", state="disabled")
    box.pack(fill="both", expand=True, padx=10, pady=(10, 4))
    box.tag_config("you", foreground="#123E7C", font=("Consolas", 10, "bold"))
    box.tag_config("bot", foreground="#1B2B45")

    def say(who, text):
        box.config(state="normal")
        box.insert("end", ("You: " if who == "you" else "Bot: ") + text + "\n\n", who)
        box.config(state="disabled")
        box.see("end")

    def send(event=None, text=None):
        t = (text or entry.get()).strip()
        if not t:
            return
        entry.delete(0, "end")
        say("you", t)
        say("bot", bot.handle(t))

    chips = tk.Frame(root, bg="#EAF3FC")
    chips.pack(fill="x", padx=10)
    for label, q in [("Top 5", "top 5 students"), ("Who failed", "who failed"), ("Pass %", "pass percentage"),
                     ("Compare classes", "compare classes"), ("Attendance shortage", "attendance shortage"), ("Help", "help")]:
        tk.Button(chips, text=label, command=lambda q=q: send(text=q), bg="#1F5FB5", fg="white", relief="flat",
                  padx=8).pack(side="left", padx=3, pady=4)
    bar = tk.Frame(root, bg="#EAF3FC")
    bar.pack(fill="x", padx=10, pady=(0, 10))
    entry = tk.Entry(bar, font=("Segoe UI", 11))
    entry.pack(side="left", fill="x", expand=True, ipady=5)
    entry.bind("<Return>", send)
    def set_key():
        from tkinter import simpledialog
        k = simpledialog.askstring("API key", "Paste your Gemini API key (stored only on this computer):", show="*", parent=root)
        if k and k.strip():
            say("bot", bot.handle("/key " + k.strip()))

    tk.Button(chips, text="Set AI key", command=set_key, bg="#4FA3E0", fg="white", relief="flat", padx=8).pack(side="right", padx=3)
    tk.Button(bar, text="Ask", command=send, bg="#123E7C", fg="white", relief="flat", padx=16).pack(side="left", padx=(6, 0))
    say("bot", f"Hello! {len(bot.bot.d.students)} students loaded from the workbook. Ask me anything about results.\n" + bot.bot.HELP + "\n\n" + bot.status())
    entry.focus()
    root.mainloop()


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    here = os.path.dirname(os.path.abspath(__file__))
    path = args[0] if args else os.path.join(here, DEFAULT_BOOK)
    if not os.path.exists(path):
        sys.exit(f"Workbook not found: {path}\nPut it next to this script or pass its path as an argument.")
    try:
        bot = Chat(Bot(Data(path)))
    except Exception as e:
        sys.exit(f"Could not read the workbook: {e}\nOpen it in Excel, press Ctrl+S to save it once, close it, and try again.")
    if not bot.bot.d.students:
        sys.exit("No student rows found. Open the workbook in Excel, let it calculate, save it (Ctrl+S) and run again.")
    if "--cli" in sys.argv:
        return run_cli(bot)
    try:
        run_gui(bot)
    except Exception as e:          # no display / no tkinter
        print(f"(Chat window unavailable: {e}) - using terminal chat.\n")
        run_cli(bot)


if __name__ == "__main__":
    main()
