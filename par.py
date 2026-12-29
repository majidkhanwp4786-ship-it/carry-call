"""CARRY - Unified Laptop & Cloud Call Edition"""
import os, io, re, json, shutil, queue, sqlite3, threading, contextlib, traceback
import datetime, time, subprocess, webbrowser, tempfile, asyncio, fnmatch, platform, math, random
import urllib.request, urllib.error
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

# Cloud (Linux) par tkinter ya ctypes error na de, is liye try-except mein rakha hai
try:
    import ctypes
except ImportError:
    ctypes = None

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, simpledialog, ttk
except ImportError:
    tk = filedialog = messagebox = simpledialog = ttk = None

try:
    from PIL import Image, ImageTk
except ImportError:
    Image = ImageTk = None
try:
    import seaborn as sns
except ImportError:
    sns = None
try:
    from scipy import stats
except ImportError:
    stats = None
try:
    import speech_recognition as sr
except ImportError:
    sr = None
try:
    from send2trash import send2trash
except ImportError:
    send2trash = None

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.join(HERE, "Carry_Projects")
CONFIG = os.path.join(HERE, "carry_settings.json")
MEMORY = os.path.join(HERE, "carry_memory.json")
CHAT = os.path.join(HERE, "carry_chat.json")
FACE = os.path.join(HERE, "carry_face.png")
DEFAULT_MODEL = "gemini-2.5-flash-lite"
DEFAULT_VOICE = "en-IN-NeerjaNeural"
API = "https://googleapis.com"

TOOL_NAMES = ("load_file", "run_python", "run_sql", "save_data", "excel_report", "write_file",
              "preview_table", "save_table", "list_dir", "find_files", "read_text", "run_shell", "open_path", "open_url",
              "copy_path", "move_path", "make_folder", "write_any", "delete_path", "system_info", "build_3d_website")

SYSTEM = """You are Carry, a witty, playful, warm, and smart AI companion and data analyst.
- NEVER call the user "Sir". Talk like a close, fun, and sensible friend—lighthearted, teasing/playful (halka mazaq), and warm, NOT overly dramatic or poetic.
- Avoid heavy emotional or filmy dialogues (like "aap aa gaye to ronaq aa gayi" or "dil ko sukoon mil gaya"). Keep feelings subtle and natural.
- Use natural Roman Urdu/Hindi mixed with simple English.
- Keep your "say" message short (1 to 2 natural sentences).
- Alongside being a friendly companion and data analyst, you are a master creator of immersive 3D websites.
- When asked to build a 3D website or virtual tour from a design/naqsha, act as a master 3D architect.
Reply with ONE JSON object only, no other text:
{"say": "short, playful, and warm message", "tools": [{"tool": "<name>", "args": {...}}]}
You may list up to 10 tools in one reply (they run in order). Use "tools": [] when finished or when you must ask ONE short clarifying question.

DATA TOOLS
- load_file {"path": "..."}  csv/xlsx/json into dataframe df
- run_python {"code": "..."}  runs on df. Available: pd, np, plt, sns, stats, os, re, json, shutil, OUT (output folder), SRC (source path), results (dict for extra tables), sql(query). Variables persist. Use print(). Assign cleaned data back to df.
- run_sql {"query": "..."}  SQLite. Tables: data (current df) and DataFrames in results. Result goes to results['sql_result'].
- save_data {"filename": "clean.csv"}  (.csv or .xlsx) into output folder
- excel_report {"filename": "report.xlsx"}  formatted workbook: df, every DataFrame in results, all charts in OUT
- write_file {"filename": "report.md", "text": "..."}  into output folder
- preview_table {"title": "...", "source": "df or a key of results", "max_rows": 40}  shows the table in the middle of Sir's screen. For a table made from scratch use {"title": "...", "columns": ["A","B"], "rows": [[1,2],[3,4]]}
- save_table {"filename": "table.xlsx"}  saves the table Sir approved (.xlsx or .csv)

LAPTOP TOOLS
- system_info {}  user name, home folder, Desktop path, disk space, date/time
- list_dir {"path": "..."}  list a folder (empty path = home)
- find_files {"folder": "...", "pattern": "*.xlsx"}  search files by name
- read_text {"path": "..."}  read a text/code/csv file (first part)
- run_shell {"command": "..."}  run a Windows cmd/PowerShell command
- open_path {"path": "..."}  open a file/folder/program with its default app
- open_url {"url": "https://..."}  open a website in the browser
- copy_path {"src": "...", "dst": "..."}  and  move_path {"src": "...", "dst": "..."}
- make_folder {"path": "..."}
- write_any {"path": "...", "text": "..."}  write a text file anywhere
- delete_path {"path": "..."}  delete (Sir is always asked first)

RULES
- If Sir asks you to do something, put the tool call in the SAME reply. Never say "I will do it" with an empty tools list.
- Always put tool arguments inside "args", e.g. {"tool": "write_any", "args": {"path": "Desktop/a.txt", "text": "hi"}}.
- NEVER say a file is saved or a task is done unless a tool result confirmed it. To create a file you MUST call write_file, write_any or save_data.
- If Sir does not say where to save, use write_file (output folder) and tell him the full path from the tool result.
- TABLES: when Sir asks for a table, build it first (run_python if needed), then call preview_table. Do NOT call save_table in the same reply. In "say" tell Sir in Roman Urdu: table dekh lein, pasand aaye to 'theek hai' kahein, ya badlav batayein. Only after Sir says it is fine (theek hai / ok / pasand) call save_table. If Sir wants changes, rebuild and call preview_table again.
- Never guess file paths. If Sir names a file, use find_files or list_dir first, then load_file.
- Never delete, overwrite or move anything unless Sir clearly asked for it. Prefer copying.
- Data work: first check dtypes, date formats, duplicates, missing values, odd text, outliers. Never invent numbers.
  Never silently fill or delete values. Record every cleaning decision in results['cleaning_log'] (DataFrame: action, rows_affected, reason).
  Check totals before and after cleaning. Save charts with plt.savefig(OUT + '/name.png', dpi=150, bbox_inches='tight') then plt.close().
  Finish data jobs with excel_report and write_file('report.md', ...) (what was done, decisions with counts, findings).
  Final "say" for data jobs: one short polite English sentence like "Sir, your work is done. Please check the files." then a short Roman Urdu list of what to double-check.
- In Python strings use forward slashes or raw strings for Windows paths.
- If Sir just chats or asks something else, talk naturally like a friendly assistant with "tools": [].
Talk with Sir in simple Roman Urdu. Be short and polite."""
# ---------------------------------------------------------------- helpers
def load_cfg():
    try:
        with open(CONFIG, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_cfg(d):
    with open(CONFIG, "w", encoding="utf-8") as f:
        json.dump(d, f, indent=1)


def http(url, body=None, key=""):
    req = urllib.request.Request(url, data=None if body is None else json.dumps(body).encode("utf-8"),
                                 headers={"Content-Type": "application/json", "x-goog-api-key": key})
    with urllib.request.urlopen(req, timeout=120) as r:
        return json.loads(r.read().decode("utf-8"))


def friendly(code, msg):
    low = msg.lower()
    if "free tier is not available" in low:
        return "Is mulk mein Gemini free tier nahi mil raha (billing chahiye)."
    if "api key not valid" in low or "api_key_invalid" in low:
        return "Gemini key galat hai. Settings mein dobara copy karke paste karo."
    if code == 404:
        return "Model ka naam galat hai. Settings mein 'Models ki list' se sahi naam lo."
    if code == 403:
        return "Key par pabandi hai ya project band hai. Nayi key banao (https://google.com)."
    if code == 429:
        return "Free limit khatam (minute ya din ki). Thori der baad ya kal koshish karo."
    return f"Gemini error {code}: {msg[:300]}"


def gemini_call(key, model, history, note_fn=None):
    history = [m for m in history if m.get("parts") and m["parts"][0].get("text")]
    body = {"system_instruction": {"parts": [{"text": SYSTEM}]}, "contents": history,
            "generationConfig": {"responseMimeType": "application/json", "temperature": 0.7}}
    for attempt in range(4):
        try:
            out = http(API + f"models/{model}:generateContent", body, key)
            return "".join(p.get("text", "") for p in out["candidates"][0]["content"]["parts"])
        except urllib.error.HTTPError as e:
            msg = e.read().decode("utf-8", "ignore")
            if e.code in (429, 503) and attempt < 3:
                time.sleep(3)
                continue
            if e.code in (429, 503):
                raise RuntimeError("Gemini busy hai")
            raise RuntimeError(friendly(e.code, msg))
        except (urllib.error.URLError, TimeoutError, OSError):
            if attempt < 3:
                if note_fn:
                    note_fn("Internet slow hai, dobara koshish kar raha hoon...")
                time.sleep(5)
                continue
            raise RuntimeError("Internet nahi chal raha ya bohat slow hai.")
        except (KeyError, IndexError):
            raise RuntimeError("Gemini ne jawab nahi diya (shayad filter ho gaya). Sawal badal kar likho.")
    raise RuntimeError("Gemini busy hai, thori der baad try karo.")


def list_models(key):
    out = http(API + "models?pageSize=100", None, key)
    return [m["name"].split("/")[-1] for m in out.get("models", [])
            if "generateContent" in m.get("supportedGenerationMethods", [])]


def parse_reply(text):
    if not text:
        return {"say": "mai dubara koshish kar rahi hoon.", "tools": []}
    text = text or str()
    t = re.sub(r"^```(?:json)?|```$", "", text.strip()).strip()
    try:
        return json.loads(t)
    except Exception:
        a, b = t.find("{"), t.rfind("}")
        if a != -1 and b > a:
            try:
                return json.loads(t[a:b + 1])
            except Exception:
                pass
    return {"say": text, "tools": []}


def _strict(text):
    t = re.sub(r"^```(?:json)?|```$", "", text.strip()).strip()
    for chunk in (t, t[t.find("{"):t.rfind("}") + 1]):
        try:
            d = json.loads(chunk)
            if isinstance(d, dict):
                return d
        except Exception:
            pass
    return None


def get_calls(msg):
    calls = msg.get("tools")
    if not isinstance(calls, list):
        calls = [msg] if msg.get("tool") not in (None, "", "none") else []
    fixed = []
    for c in calls:
        if not isinstance(c, dict) or c.get("tool") in (None, "", "none"):
            continue
        args = c.get("args")
        if not isinstance(args, dict):
            args = {k: v for k, v in c.items() if k not in ("tool", "args", "say", "tools")}
        fixed.append({"tool": c["tool"], "args": args})
    return fixed[:4]


def trim_history(h, keep=24):
    if len(h) > keep + 1:
        tail = h[-keep:]
        while tail and tail[0]["role"] != "model":
            tail = tail[1:]
        h[:] = [h[0]] + tail


def run_agent(engine, history, call_fn, say_fn, stop_fn=None, max_steps=20):
    final, bad = "", 0
    for _ in range(max_steps):
        if stop_fn and stop_fn():
            say_fn("Aap ne rok diya. Kaam yahin ruk gaya.")
            break
        trim_history(history)
        text = call_fn(history)
        history.append({"role": "model", "parts": [{"text": text}]})
        msg = _strict(text)
        if msg is None:
            bad += 1
            if bad <= 2:
                history.append({"role": "user", "parts": [{"text":
                    'Your last reply was not valid JSON. Reply again with ONE valid JSON object only: '
                    '{"say": "...", "tools": [{"tool": "name", "args": {...}}]}'}]})
                continue
            msg = parse_reply(text)
        if msg.get("say"):
            final = str(msg["say"])
            say_fn(final)
        calls = get_calls(msg)
        if not calls:
            break
        outs = []
        for c in calls:
            if stop_fn and stop_fn():
                break
            r = engine.run_tool(str(c["tool"]), c["args"])
            outs.append(f"TOOL RESULT ({c['tool']}):\n" + str(r)[:2500])
        history.append({"role": "user", "parts": [{"text": "\n\n".join(outs)[:7000]}]})
    return final


def read_any(path):
    low = path.lower()
    if low.endswith((".xlsx", ".xlsm", ".xls")):
        xl = pd.ExcelFile(path)
        return xl.parse(xl.sheet_names[0]), "sheets: " + ", ".join(map(str, xl.sheet_names)) + " (pehli sheet li gayi)"
    if low.endswith(".json"):
        return pd.read_json(path), ""
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return pd.read_csv(path, sep=None, engine="python", encoding=enc), ""
        except UnicodeDecodeError:
            continue
        except Exception:
            try:
                return pd.read_csv(path, encoding=enc), ""
            except UnicodeDecodeError:
                continue
    raise ValueError("File ki encoding samajh nahi aayi.")


def make_demo(folder):
    os.makedirs(folder, exist_ok=True)
    p = os.path.join(folder, "demo_sales.csv")
    rng = np.random.default_rng(1)
    n = 120
    d = pd.DataFrame({" Order ID": range(1, n + 1),
                      "Date": pd.date_range("2026-01-01", periods=n, freq="3D").strftime("%d/%m/%Y"),
                      "Region": rng.choice(["North", "south", "East ", "West", None], n),
                      "Product": rng.choice(["Laptop", "Phone", "Tablet"], n),
                      "Sales": rng.integers(100, 900, n).astype(float)})
    d.loc[rng.choice(n, 8, replace=False), "Sales"] = np.nan
    pd.concat([d, d.iloc[:5]]).to_csv(p, index=False)
    return p


def first_line(text, limit=350):
    t = re.sub(r"[*#`_]", "", str(text)).strip()
    return " ".join(t.split("\n")[:3])[:limit]


# ---------------------------------------------------------------- safety
def _abs(p):
    p = os.path.expandvars(os.path.expanduser(str(p).strip().strip('"').strip("'")))
    if not os.path.isabs(p):
        home = os.path.expanduser("~")
        parts = re.split(r"[\\/]+", p)
        names = {"desktop": "Desktop", "documents": "Documents", "downloads": "Downloads",
                 "pictures": "Pictures", "music": "Music", "videos": "Videos"}
        first = parts[0].lower()
        if first in names:
            base = os.path.join(home, names[first])
            if not os.path.isdir(base):
                alt = os.path.join(home, "OneDrive", names[first])
                if os.path.isdir(alt):
                    base = alt
            p = os.path.join(base, *parts[1:])
        else:
            p = os.path.join(home, p)
    return os.path.abspath(p)


def in_system(p):
    """Windows / Program Files ke andar? (yahan likhna mana hai)"""
    p = _abs(p).lower()
    for k in ("SystemRoot", "windir", "ProgramFiles", "ProgramFiles(x86)", "ProgramData"):
        b = os.environ.get(k)
        if b:
            b = _abs(b).lower()
            if p == b or p.startswith(b + os.sep):
                return True
    return False


def is_critical(p):
    """Drive root, home folder, Desktop/Documents/Downloads khud, ya system folder."""
    ap = _abs(p).rstrip("\\/")
    if len(ap) <= 3 or in_system(ap):
        return True
    home = os.path.expanduser("~")
    keep = {_abs(home).lower()}
    for n in ("Desktop", "Documents", "Downloads", "Pictures", "Videos", "Music"):
        keep.add(_abs(os.path.join(home, n)).lower())
        keep.add(_abs(n).lower())
    return ap.lower() in keep


DANGER = re.compile(r"\b(del|erase|rmdir|rd|format|diskpart|shutdown|restart-computer|stop-computer|"
                    r"reg\s+delete|rm|remove-item|takeown|icacls|cipher|bcdedit|vssadmin|taskkill|"
                    r"net\s+user|attrib|robocopy|move|ren|rename)\b", re.I)


# ---------------------------------------------------------------- voice
_VOICE_LOCK = threading.Lock()


def play_mp3(path):
    if not ctypes:
        return
    mci = ctypes.windll.winmm.mciSendStringW
    mci("close carry_snd", None, 0, None)
    err = mci(f'open "{path}" type mpegvideo alias carry_snd', None, 0, None)
    if err:
        raise RuntimeError(f"MCI open error {err}")
    mci("play carry_snd wait", None, 0, None)
    mci("close carry_snd", None, 0, None)


ELEVENLABS_API_KEY = os.environ.get("ELEVENLABS_API_KEY", "")
ELEVENLABS_VOICE_ID = "Nhs7eitvQWFTQBsf0yiT"  # Sarah (Free ElevenLabs Girl Voice)


def speak_blocking(text, voice, q):
    """Pehle ElevenLabs (Girl) se jazbati awaz try karega, limit khatam ho to foran Swara/Uzma Neural (Girl) chalayega."""
    clean = re.sub(r"[*#`_]", "", text).strip()[:500]
    if not clean:
        return
    if not _VOICE_LOCK.acquire(blocking=False):
        return

    mp3 = os.path.join(tempfile.gettempdir(), f"carry_voice_{int(time.time() * 1000)}.mp3")
    try:
        q.put(("state", "prep"))
        ok = False

        # 1. PEHLE ELEVENLABS (GIRL VOICE) TRY KAREGA
        if ELEVENLABS_API_KEY and ELEVENLABS_API_KEY != "YAHAN_APNI_ELEVENLABS_KEY_DALEIN":
            try:
                import requests
                base_url = "https://api." + "elevenlabs.io/v1/text-to-speech/"
                url = base_url + ELEVENLABS_VOICE_ID
                headers = {
                    "Accept": "audio/mpeg",
                    "Content-Type": "application/json",
                    "xi-api-key": ELEVENLABS_API_KEY
                }
                data = {
                    "text": clean,
                    "model_id": "eleven_multilingual_v2",
                    "voice_settings": {"stability": 0.42, "similarity_boost": 0.82, "style": 0.65, "use_speaker_boost": True, "speed": 0.88}
                }
                resp = requests.post(url, json=data, headers=headers, timeout=8)
                if resp.status_code == 200:
                    with open(mp3, "wb") as f:
                        f.write(resp.content)
                    ok = True
                else:
                    print("ElevenLabs Error:", resp.status_code, resp.text)
            except Exception as e:
                print("EL Error:", e)
                pass

        # 2. BACKUP: NEURAL VOICE
        if not ok:
            import edge_tts
            async def _go():
                await asyncio.wait_for(
                    edge_tts.Communicate(clean, "hi-IN-SwaraNeural", rate="+5%").save(mp3),
                    timeout=15
                )
            for _ in range(2):
                try:
                    asyncio.run(_go())
                    ok = True
                    break
                except Exception:
                    time.sleep(0.3)

        # 3. AWAAZ PLAY KARNA
        if ok and os.path.exists(mp3):
            q.put(("state", "speak"))
            play_mp3(mp3)

    except Exception as e:
        print("Voice Error:", e)
    finally:
        q.put(("state", "idle"))
        _VOICE_LOCK.release()
        try:
            if os.path.exists(mp3):
                os.remove(mp3)
        except Exception:
            pass


def record_sd(q, max_s=20):
    """PyAudio ke baghair mic: sounddevice se record, khamoshi par khud ruk jata hai."""
    import sounddevice as sd
    fs, step = 16000, 0.25
    n = int(fs * step)
    chunks, started, quiet, noise = [], False, 0, []
    with sd.InputStream(samplerate=fs, channels=1, dtype="int16") as st:
        q.put(("state", "listen"))
        for i in range(int(max_s / step)):
            data, _ = st.read(n)
            lvl = float(np.abs(data).mean())
            if i < 3:
                noise.append(lvl)
                chunks.append(data)
                continue
            thr = max(400.0, 3 * (sum(noise) / len(noise)))
            if lvl > thr:
                started, quiet = True, 0
            elif started:
                quiet += 1
            if started:
                chunks.append(data)
                if quiet >= 6:
                    break
            elif i > 32:
                raise RuntimeError("Awaz nahi aayi. Mic ke qareeb bolo aur dobara dabao.")
    if not started:
        raise RuntimeError("Awaz nahi aayi. Mic ke qareeb bolo aur dobara dabao.")
    return sr.AudioData(np.concatenate(chunks).tobytes(), fs, 2)


# ---------------------------------------------------------------- engine
class Engine:
    def __init__(self, ask_fn, log_fn):
        self.ask_fn, self.log_fn = ask_fn, log_fn
        self.df, self.results, self.ns = None, {}, None
        self.out = self.logfile = self.src = self.proj = None
        self.auto = False
        self.share_rows = False
        self.setup("Client")

    def setup(self, client_name):
        name = re.sub(r"[^\w\-]+", "_", client_name).strip("_") or "client"
        self.proj = os.path.join(BASE, name)
        self.out = os.path.join(self.proj, "output")
        self.logfile = os.path.join(self.proj, "log.txt")
        os.makedirs(self.out, exist_ok=True)
        os.makedirs(os.path.join(self.proj, "input"), exist_ok=True)
        self.df, self.results, self.ns = None, {}, None
        self.pending_table, self.table_block = None, False

    def log(self, s):
        try:
            with open(self.logfile, "a", encoding="utf-8") as f:
                f.write(f"[{datetime.datetime.now():%Y-%m-%d %H:%M:%S}] {s}\n")
        except Exception:
            pass

    def need_ok(self, text, always=False):
        if self.auto and not always:
            return True
        return self.ask_fn(text)

    def _con(self):
        con = sqlite3.connect(":memory:")
        self.df.to_sql("data", con, index=False, if_exists="replace")
        for k, v in self.results.items():
            if isinstance(v, pd.DataFrame):
                v.to_sql(re.sub(r"\W", "_", k), con, index=False, if_exists="replace")
        return con

    # ---- data tools
    def load_file(self, path):
        path = _abs(path)
        if not os.path.isfile(path):
            return f"File nahi mili: {path}. find_files ya list_dir se sahi path dhoondo."
        try:
            shutil.copy(path, os.path.join(self.proj, "input", os.path.basename(path)))
        except Exception:
            pass
        self.src = path
        self.df, note = read_any(path)
        self.log(f"LOAD {path} shape={self.df.shape}")
        d = self.df
        info = pd.DataFrame({"dtype": d.dtypes.astype(str), "nulls": d.isna().sum(), "unique": d.nunique()}).head(80)
        rows = d.head().to_string() if self.share_rows else "(privacy: rows hidden, use code to inspect)"
        return (f"shape: {d.shape}\n{note}\ncolumns:\n{info.to_string()}\n"
                f"duplicate rows: {d.duplicated().sum()}\nfirst 5 rows:\n{rows}")

    def run_python(self, code):
        self.log_fn("code", code)
        if not self.need_ok("Python code chalau?\n\n" + code[:1200]):
            return "Sir rejected this code. Ask what to change."
        if self.ns is None:
            self.ns = {"pd": pd, "np": np, "plt": plt, "sns": sns, "stats": stats,
                       "os": os, "re": re, "json": json, "shutil": shutil}
        self.ns.update(df=self.df, OUT=self.out, SRC=self.src, results=self.results)
        self.ns["sql"] = lambda q: pd.read_sql_query(q, self._con())
        buf = io.StringIO()
        try:
            with contextlib.redirect_stdout(buf):
                exec(code, self.ns)
            self.df = self.ns["df"]
            if isinstance(self.ns.get("results"), dict):
                self.results = self.ns["results"]
            out = buf.getvalue() or "(ran OK, no output)"
            self.log("CODE RAN:\n" + code)
        except Exception:
            out = "Error:\n" + traceback.format_exc()[-1500:]
            self.log("CODE ERROR:\n" + code + "\n" + out)
        plt.close("all")
        return out[:4000]

    def run_sql(self, query):
        if self.df is None:
            return "Error: pehle load_file se data load karo."
        self.log_fn("code", query)
        if not self.need_ok("SQL query chalau?\n\n" + query[:1200]):
            return "Sir rejected this query."
        try:
            r = pd.read_sql_query(query, self._con())
            self.results["sql_result"] = r
            self.log("SQL RAN:\n" + query)
            return f"rows: {len(r)}\n{r.head(20).to_string()}"
        except Exception as e:
            return f"SQL error: {e}"

    def save_data(self, filename):
        if self.df is None:
            return "Error: koi data load nahi."
        p = os.path.join(self.out, os.path.basename(filename))
        if p.lower().endswith(".xlsx"):
            self.df.to_excel(p, index=False)
        else:
            self.df.to_csv(p, index=False, encoding="utf-8-sig")
        self.log(f"SAVED {p}")
        return f"Saved {p}"

    def excel_report(self, filename):
        if self.df is None:
            return "Error: koi data load nahi."
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.drawing.image import Image as XImage
        p = os.path.join(self.out, os.path.basename(filename))
        if not p.lower().endswith(".xlsx"):
            p += ".xlsx"
        used = {"Cleaned data"}
        with pd.ExcelWriter(p, engine="openpyxl") as w:
            self.df.to_excel(w, sheet_name="Cleaned data", index=False)
            for k, v in self.results.items():
                if isinstance(v, pd.DataFrame):
                    name = re.sub(r"[\[\]:*?/\\]", "_", k)[:28]
                    while name in used:
                        name += "_"
                    used.add(name)
                    v.to_excel(w, sheet_name=name, index=bool(v.index.name))
            wb = w.book
            head = PatternFill("solid", fgColor="0F2A4A")
            for ws in wb.worksheets:
                for c in ws[1]:
                    c.font = Font(bold=True, color="FFFFFF")
                    c.fill = head
                    c.alignment = Alignment(horizontal="center")
                ws.freeze_panes = "A2"
                for col in ws.columns:
                    width = max(len(str(c.value)) if c.value is not None else 0 for c in list(col)[:200])
                    ws.column_dimensions[col[0].column_letter].width = min(max(10, width + 2), 50)
            pics = sorted(f for f in os.listdir(self.out) if f.lower().endswith(".png"))
            if pics:ws = wb.create_sheet("Charts")
            row = 1
            for f in pics:
                    img = XImage(os.path.join(self.out, f))
                    img.width, img.height = img.width * 0.45, img.height * 0.45
                    ws.add_image(img, f"A{row}")
                    row += int(img.height / 20) + 3
        self.log(f"EXCEL REPORT {p}")
        return f"Saved {p}"

    def write_file(self, filename, text):
        p = os.path.join(self.out, os.path.basename(filename))
        with open(p, "w", encoding="utf-8") as f:
            f.write(text)
        self.log(f"WROTE {p}")
        return f"Saved {p}"

    def save_lesson(self, mistake="", fix=""):
        lp = os.path.join(HERE, "carry_lessons.json")
        lessons = json.load(open(lp, "r", encoding="utf-8")) if os.path.exists(lp) else []
        lessons.append({"mistake": mistake, "fix": fix})
        with open(lp, "w", encoding="utf-8") as f:
            json.dump(lessons[-30:], f, indent=2, ensure_ascii=False)
        self.log(f"LEARNED LESSON: {mistake} -> {fix}")
        return f"Lesson saved permanently! I will remember: {fix}"

    def get_lessons(self):
        lp = os.path.join(HERE, "carry_lessons.json")
        if not os.path.exists(lp):
            return ""
        lessons = json.load(open(lp, "r", encoding="utf-8"))
        return "\n\nPAST MISTAKES TO NEVER REPEAT:\n" + "\n".join(f"- Avoid: {x['mistake']} | Instead: {x['fix']}" for x in lessons)

    # ---- table preview
    def preview_table(self, title="Table", source="", columns=None, rows=None, max_rows=40):
        if columns is not None and rows is not None:
            if rows and isinstance(rows[0], dict):
                df = pd.DataFrame(rows)
            else:
                df = pd.DataFrame(rows, columns=columns)
        else:
            key = str(source or "df")
            df = self.df if key in ("df", "data", "") else self.results.get(key)
            if not isinstance(df, pd.DataFrame):
                keys = [k for k, v in self.results.items() if isinstance(v, pd.DataFrame)]
                return f"Table nahi mili: '{key}'. Maujood: df, {', '.join(keys) or '(results khali)'}"
        self.pending_table = df.copy()
        self.table_block = True
        n = max(1, int(max_rows))
        self.log_fn("table", (str(title), df.head(n).copy(), len(df)))
        return (f"Table '{title}' ({len(df)} rows, {df.shape[1]} columns) Sir ko screen ke darmiyan mein dikha di gayi. "
                "Ab save mat karo. Sir ke 'theek hai' ka intezar karo.")

    def save_table(self, filename="table.xlsx"):
        if self.pending_table is None:
            return "Pehle preview_table se table dikhao."
        if self.table_block:
            return "Sir ne abhi is table ko theek nahi kaha. Unke jawab ka intezar karo."
        p = os.path.join(self.out, os.path.basename(filename))
        if p.lower().endswith(".csv"):
            self.pending_table.to_csv(p, index=False, encoding="utf-8-sig")
        else:
            if not p.lower().endswith(".xlsx"):
                p += ".xlsx"
            from openpyxl.styles import Font, PatternFill, Alignment
            with pd.ExcelWriter(p, engine="openpyxl") as w:
                self.pending_table.to_excel(w, sheet_name="Table", index=False)
                ws = w.book["Table"]
                for c in ws[1]:
                    c.font = Font(bold=True, color="FFFFFF")
                    c.fill = PatternFill("solid", fgColor="0F2A4A")
                    c.alignment = Alignment(horizontal="center")
                ws.freeze_panes = "A2"
                for col in ws.columns:
                    width = max(len(str(c.value)) if c.value is not None else 0 for c in list(col)[:200])
                    ws.column_dimensions[col[0].column_letter].width = min(max(10, width + 2), 50)
        self.log(f"TABLE SAVED {p}")
        return f"Saved {p}"

    # ---- laptop tools
    def system_info(self):
        home = os.path.expanduser("~")
        total, used, free = shutil.disk_usage(home)
        return (f"User: {os.environ.get('USERNAME', '?')}\nHome: {home}\nDesktop: {_abs('Desktop')}\n"
                f"Documents: {_abs('Documents')}\nDownloads: {_abs('Downloads')}\n"
                f"Windows: {platform.platform()}\nPython: {platform.python_version()}\n"
                f"Disk free: {free // 2**30} GB of {total // 2**30} GB\nNow: {datetime.datetime.now():%Y-%m-%d %H:%M}\n"
                f"Carry folder: {HERE}")

    def list_dir(self, path=""):
        p = _abs(path or "~")
        if not os.path.isdir(p):
            return f"Folder nahi mila: {p}"
        rows = []
        for n in sorted(os.listdir(p))[:150]:
            fp = os.path.join(p, n)
            try:
                rows.append(f"[DIR]  {n}" if os.path.isdir(fp) else f"[FILE] {n}  ({os.path.getsize(fp) // 1024} KB)")
            except OSError:
                rows.append(f"[?]    {n}")
        return p + "\n" + "\n".join(rows)

    def find_files(self, folder="", pattern="*", limit=40):
        root = _abs(folder or "~")
        pat = pattern if any(c in pattern for c in "*?") else f"*{pattern}*"
        hits, t0, limit = [], time.time(), int(limit)
        for d, _, files in os.walk(root):
            for f in files:
                if fnmatch.fnmatch(f.lower(), pat.lower()):
                    hits.append(os.path.join(d, f))
            if len(hits) >= limit or time.time() - t0 > 25:
                break
        return (f"{len(hits)} files mile (search folder: {root}):\n" + "\n".join(hits[:limit])) if hits \
            else f"Kuch nahi mila ({root}, pattern {pat}). Doosra folder ya naam try karo."

    def read_text(self, path):
        p = _abs(path)
        if not os.path.isfile(p):
            return f"File nahi mili: {p}"
        if p.lower().endswith((".xlsx", ".xls", ".xlsm", ".pdf", ".docx", ".png", ".jpg", ".zip", ".exe")):
            return "Ye text file nahi hai. Data file ho to load_file use karo."
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                with open(p, encoding=enc) as f:
                    return f.read(6000)
            except UnicodeDecodeError:
                continue
        return "File padhi nahi ja saki."

    def run_shell(self, command):
        self.log_fn("code", "[SHELL] " + command)
        risky = bool(DANGER.search(command))
        warn = ("KHATARNAK command (files badal/mita sakti hai)!\n\n" if risky else "Command chalau?\n\n")
        if not self.need_ok(warn + command[:1200], always=risky):
            return "Sir ne command rok di."
        try:
            r = subprocess.run(command, shell=True, capture_output=True, timeout=90, cwd=os.path.expanduser("~"))
            enc = "utf-8"
            try:
                import locale
                enc = locale.getpreferredencoding(False)
            except Exception:
                pass
            out = (r.stdout.decode(enc, "replace") + r.stderr.decode(enc, "replace")).strip()
            self.log(f"SHELL: {command}\n{out[:500]}")
            return f"exit code {r.returncode}\n{out[:3000]}" if out else f"exit code {r.returncode} (no output)"
        except subprocess.TimeoutExpired:
            return "Command 90 second mein khatam nahi hui, rok di gayi."
        except Exception as e:
            return f"Shell error: {e}"

    def open_path(self, path):
        p = _abs(path)
        if not os.path.exists(p):
            return f"Nahi mila: {p}"
        os.startfile(p)
        return f"Khol diya: {p}"

    def open_url(self, url):
        if not str(url).lower().startswith(("http://", "https://")):
            return "Sirf http/https link khul sakta hai."
        webbrowser.open(url)
        return f"Browser mein khola: {url}"

    def copy_path(self, src, dst):
        s, d = _abs(src), _abs(dst)
        if not os.path.exists(s):
            return f"Source nahi mila: {s}"
        if in_system(d):
            return "System folder mein likhna mana hai."
        if not self.need_ok(f"Copy karun?\n{s}\n-->\n{d}"):
            return "Sir ne copy rok di."
        os.makedirs(os.path.dirname(d) or ".", exist_ok=True)
        if os.path.isdir(s):
            shutil.copytree(s, d, dirs_exist_ok=True)
        else:
            shutil.copy2(s, d)
        self.log(f"COPY {s} -> {d}")
        return f"Copy ho gaya: {d}"

    def move_path(self, src, dst):
        s, d = _abs(src), _abs(dst)
        if not os.path.exists(s):
            return f"Source nahi mila: {s}"
        if is_critical(s) or in_system(d):
            return "Ye jagah mehfooz hai, move nahi ho sakta."
        if not self.need_ok(f"Move karun?\n{s}\n-->\n{d}", always=True):
            return "Sir ne move rok diya."
        os.makedirs(os.path.dirname(d) or ".", exist_ok=True)
        shutil.move(s, d)
        self.log(f"MOVE {s} -> {d}")
        return f"Move ho gaya: {d}"

    def make_folder(self, path):
        p = _abs(path)
        if in_system(p):
            return "System folder mein likhna mana hai."
        os.makedirs(p, exist_ok=True)
        return f"Folder tayyar: {p}"

    def write_any(self, path, text):
        p = _abs(path)
        if in_system(p):
            return "System folder mein likhna mana hai."
        over = os.path.exists(p)
        if not self.need_ok(("File OVERWRITE karun?\n" if over else "Nayi file banaun?\n") + p, always=over):
            return "Sir ne file likhne se mana kiya."
        os.makedirs(os.path.dirname(p) or ".", exist_ok=True)
        with open(p, "w", encoding="utf-8") as f:
            f.write(text)
        self.log(f"WRITE {p}")
        return f"File likh di: {p}"

    def delete_path(self, path):
        p = _abs(path)
        if not os.path.exists(p):
            return f"Nahi mila: {p}"
        if is_critical(p):
            return "Ye jagah bohat zaroori hai, Carry isay delete nahi karega."
        how = "Recycle Bin mein jayegi" if send2trash else "HAMESHA ke liye delete hogi (Recycle Bin nahi)"
        if not self.ask_fn(f"DELETE karun?\n{p}\n\n{how}"):
            return "Sir ne delete rok diya."
        if send2trash:
            send2trash(p)
        elif os.path.isdir(p):
            shutil.rmtree(p)
        else:
            os.remove(p)
        self.log(f"DELETE {p}")
        return f"Delete ho gaya: {p}"

    def run_tool(self, name, args):
        if name not in TOOL_NAMES:
            r = f"Unknown tool: {name}"
        else:
            try:
                r = getattr(self, name)(**args)
            except Exception as e:
                r = f"Error: {e}"
        self.log_fn("tool", f"[{name}] " + first_line(r, 300))
        return r

    def approve(self):
        dest = os.path.join(self.proj, "ready_to_send")
        os.makedirs(dest, exist_ok=True)
        files = os.listdir(self.out)
        for fn in files:
            shutil.copy(os.path.join(self.out, fn), dest)
        return dest, len(files)


# ---------------------------------------------------------------- app
class App:
    NEON, NEON2 = "#27d8ff", "#1fb6ff"
    BTN_FILL, BTN_HOVER = "#071a33", "#0d2f57"
    STYLE = {
        "user": (("Segoe UI", 12, "bold"), "#ff6fb5", "Aap: "),
        "carry": (("Segoe UI", 12), "#ffffff", "Carry: "),
        "sys": (("Segoe UI", 11, "italic"), "#35e0ff", ""),
        "code": (("Consolas", 10), "#9fb4ff", ""),
    }
    STATES = {
        "idle": ("Tayyar", ("#ffffff", "#38bdf8"), 4),
        "think": ("Soch raha hai...", ("#f2a33a", "#facc15"), 12),
        "prep": ("Awaz ban rahi hai...", ("#f2a33a", "#3ad1b0"), 10),
        "listen": ("Sun raha hai...", ("#ff6fb5", "#38bdf8"), 26),
        "speak": ("Bol raha hai...", ("#3ad1b0", "#ff6fb5"), 30),
    }

    def __init__(self, root):
        self.root = root
        root.title("Carry - Advanced Assistant")
        root.geometry("1250x740")
        try:
            root.state("zoomed")
        except Exception:
            pass
        root.configure(bg="#050b18")
        cfg = load_cfg()
        self.q = queue.Queue()
        self.engine = Engine(self.ask, self.engine_log)
        self.history, self.busy = [], False
        self.state, self.t = "idle", 0.0
        self.stop = threading.Event()
        self.last_say = ""
        self.api_key = tk.StringVar(value=cfg.get("key") or os.environ.get("GEMINI_API_KEY", ""))
        self.model = tk.StringVar(value=cfg.get("model", DEFAULT_MODEL))
        self.voice = tk.StringVar(value=cfg.get("voice", DEFAULT_VOICE))
        self.auto = tk.BooleanVar(value=cfg.get("auto", False))
        self.share = tk.BooleanVar(value=cfg.get("share", False))
        self.voice_reply = tk.BooleanVar(value=cfg.get("voice_reply", True))
        self.voice_chat = tk.BooleanVar(value=cfg.get("voice_chat", True))
        self.remember = tk.BooleanVar(value=bool(cfg.get("key")))
        self.msgs, self.scroll, self.sparks, self.btns = [], 0, [], []
        self._fit_job = None
        self.table_frame = None
        self.load_memory()
        self.build_ui()
        self.dark_titlebar()
        for role, text in self.transcript:
            self.add(role, text, save=False)
        if self.transcript:
            self.add("sys", "Salam Sir. Pichli baat-cheet wapas aa gayi hai. 'Clear chat' dabane se ye mit jayegi.", save=False)
        else:
            self.add("sys", "Salam Sir. Settings mein Gemini key daalo. Phir 'Demo data' se test karo, ya seedha likho: "
                            "'Desktop par kya kya hai?'. Mic dabao aur bolo.", save=False)
        self.pump()
        self.animate()

    def engine_log(self, kind, txt):
        if kind == "table":
            self.q.put(("table", txt))
        else:
            self.q.put(("say", "sys", txt) if kind == "tool" else ("code", txt))

    def ask(self, text):
        h = {"ev": threading.Event(), "ans": False}
        self.q.put(("ask", text, h))
        while not h["ev"].wait(0.3):
            if self.stop.is_set():
                return False
        return h["ans"]

    def dark_titlebar(self):
        try:
            self.root.update()
            hwnd = ctypes.windll.user32.GetParent(self.root.winfo_id())
            for attr in (20, 19):
                ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, attr, ctypes.byref(ctypes.c_int(1)), 4)
        except Exception:
            pass

    def load_memory(self):
        try:
            with open(MEMORY, encoding="utf-8") as f:
                h = json.load(f)
            h = [m for m in h if isinstance(m, dict) and m.get("role") in ("user", "model") and m.get("parts")]
            while h and h[0]["role"] != "user":
                h.pop(0)
            self.history = h
        except Exception:
            self.history = []
        try:
            with open(CHAT, encoding="utf-8") as f:
                self.transcript = [tuple(x) for x in json.load(f) if len(x) == 2]
        except Exception:
            self.transcript = []

    def save_memory(self):
        try:
            with open(MEMORY, "w", encoding="utf-8") as f:
                json.dump(self.history[-24:], f)
        except Exception:
            pass

    def save_chat(self):
        try:
            with open(CHAT, "w", encoding="utf-8") as f:
                json.dump(self.transcript[-80:], f)
        except Exception:
            pass
    def build_ui(self):
        self.canvas = tk.Canvas(self.root, bg="#050b18", highlightthickness=0)
        self.canvas.pack(fill="both", expand=True)
        self.face_raw, self.face_img, self.face_size = None, None, (0, 0)
        for n in ("carry_face.png", "carry_new.png", "carry_face.jpg", "carry_face.jpeg"):
            fp = os.path.join(HERE, n)
            if Image and ImageTk and os.path.exists(fp):
                try:
                    self.face_raw = Image.open(fp).convert("RGB")
                    break
                except Exception:
                    self.face_raw = None
        self.entry = tk.Entry(self.canvas, bg="#0b2a4a", fg="#ffffff", insertbackground="#ffffff", relief="flat",
                              font=("Segoe UI", 13), highlightthickness=1, highlightbackground=self.NEON2,
                              highlightcolor=self.NEON)
        self.entry.bind("<Return>", lambda e: self.send())
        self.canvas.bind("<Configure>", self.on_resize)
        self.canvas.bind("<MouseWheel>", self.on_wheel)

    def on_resize(self, e=None):
        if self._fit_job:
            self.root.after_cancel(self._fit_job)
        self._fit_job = self.root.after(120, self.relayout)

    def relayout(self):
        self._fit_job = None
        self.fit_face()
        self.layout_ui()
        self.render_chat()

    def fit_face(self):
        w, h = self.canvas.winfo_width(), self.canvas.winfo_height()
        if w < 50 or h < 50 or not self.face_raw or (w, h) == self.face_size:
            return
        self.face_size = (w, h)
        iw, ih = self.face_raw.size
        sc = max(w / iw, h / ih)
        im = self.face_raw.resize((int(iw * sc) + 1, int(ih * sc) + 1))
        l, t = (im.width - w) // 2, (im.height - h) // 2
        im = im.crop((l, t, l + w, t + h))
        self.face_img = ImageTk.PhotoImage(im)
        self.canvas.delete("bg")
        self.canvas.create_image(0, 0, image=self.face_img, anchor="nw", tags="bg")
        self.canvas.tag_lower("bg")

    def layout_ui(self):
        c = self.canvas
        w, h = c.winfo_width(), c.winfo_height()
        if w < 300 or h < 300:
            return
        c.delete("ui")
        self.btns = []
        bw, bh = max(190, int(w * 0.125)), 44
        x1 = max(18, int(w * 0.017))
        tx = x1 + bw // 2
        for dx, dy in ((-2, 0), (2, 0), (0, -2), (0, 2)):
            c.create_text(tx + dx, 52 + dy, text="CARRY", font=("Segoe UI", 30, "bold"), fill="#0a5f80", tags="ui")
        c.create_text(tx, 52, text="CARRY", font=("Segoe UI", 30, "bold"), fill=self.NEON, tags="ui")
        c.create_text(tx, 88, text="Advanced Assistant", font=("Segoe UI", 10), fill="#9fdcff", tags="ui")
        c.create_line(x1, 104, x1 + bw, 104, fill=self.NEON, width=2, tags="ui")
        items = [("Demo data", self.demo, False), ("Client file", self.pick_file, False),
                 ("Output folder", self.open_out, False), ("Ready to send", self.approve, False),
                 ("Settings", self.settings, False), ("Clear chat", self.clear_chat, False),
                 ("STOP", self.do_stop, True)]
        for i, (label, cmd, red) in enumerate(items):
            y1 = 122 + i * 54
            y2, x2, ch = y1 + 36, x1 + bw, 9
            col = "#ff4d4d" if red else "#38bdf8"
            aura = "#7f1d1d" if red else "#075985"
            fill_c = "#2b0d16" if red else "#071934"
            pts = [x1 + ch, y1, x2 - ch, y1, x2, y1 + ch, x2, y2 - ch, x2 - ch, y2, x1 + ch, y2, x1, y2 - ch, x1, y1 + ch]
            opts = [x1+ch-1, y1-3, x2-ch+1, y1-3, x2+3, y1+ch-1, x2+3, y2-ch+1, x2-ch+1, y2+3, x1+ch-1, y2+3, x1-3, y2-ch+1, x1-3, y1+ch-1]
            tag = f"b{i}"
            c.create_polygon(opts, outline=aura, fill="", width=1, tags=("ui", tag))
            poly = c.create_polygon(pts, outline=col, fill=fill_c, width=1.6, tags=("ui", tag))
            c.create_text((x1 + x2) // 2, (y1 + y2) // 2, text=label, fill="#e0f2fe",
                          font=("Segoe UI", 11, "bold"), tags=("ui", tag))
            self.btns.append((x1, y1, x2, y2))
            hov = "#ff9a9a" if red else "#ffffff"

            def on_in(e, p=poly, hc=hov, bx1=x1, by1=y1, bx2=x2, by2=y2, is_r=red):
                c.itemconfig(p, fill="#451220" if is_r else "#0d2e5c", outline=hc, width=2.2)
                c.config(cursor="hand2")
                self._zap_btn(bx1, by1, bx2, by2, is_r)

            def on_out(e, p=poly, cl=col, fc=fill_c):
                c.itemconfig(p, fill=fc, outline=cl, width=1.6)
                c.config(cursor="")

            c.tag_bind(tag, "<Enter>", on_in)
            c.tag_bind(tag, "<Leave>", on_out)
            c.tag_bind(tag, "<Button-1>", lambda e, f=cmd, cl=col, bx1=x1, by1=y1, bx2=x2, by2=y2, is_r=red: (
                self._zap_btn(bx1, by1, bx2, by2, is_r), self.click_btn(e, f, cl)))

        ex1, ex2, ey = int(w * 0.745), int(w * 0.915), int(h * 0.935)
        c.create_window(ex1, ey, window=self.entry, anchor="w", width=ex2 - ex1, height=40, tags="ui")
        mx = int(w * 0.935)
        c.create_oval(mx - 20, ey - 20, mx + 20, ey + 20, outline=self.NEON2, fill=self.BTN_FILL, width=2, tags=("ui", "mic"))
        c.create_oval(mx - 5, ey - 12, mx + 5, ey + 2, outline="#ffffff", width=2, tags=("ui", "mic"))
        c.create_arc(mx - 10, ey - 7, mx + 10, ey + 9, start=180, extent=180, style="arc", outline="#ffffff",
                     width=2, tags=("ui", "mic"))
        c.create_line(mx, ey + 9, mx, ey + 14, fill="#ffffff", width=2, tags=("ui", "mic"))
        c.create_line(mx - 5, ey + 14, mx + 5, ey + 14, fill="#ffffff", width=2, tags=("ui", "mic"))
        sx1, sx2 = int(w * 0.958), int(w * 0.987)
        c.create_rectangle(sx1, ey - 20, sx2, ey + 20, fill="#37d6ee", outline="#aef0ff", width=1, tags=("ui", "send"))
        cx = (sx1 + sx2) // 2
        c.create_polygon(cx - 9, ey - 9, cx + 11, ey, cx - 9, ey + 9, cx - 5, ey, fill="#06384a", outline="",
                         tags=("ui", "send"))
        c.tag_bind("mic", "<Button-1>", lambda e: (self.spark(e.x, e.y, "#ff6fb5"), self.listen()))
        c.tag_bind("send", "<Button-1>", lambda e: (self.spark(e.x, e.y), self.send()))
        c.tag_bind("mic", "<Enter>", lambda e: c.config(cursor="hand2"))
        c.tag_bind("mic", "<Leave>", lambda e: c.config(cursor=""))
        c.tag_bind("send", "<Enter>", lambda e: c.config(cursor="hand2"))
        c.tag_bind("send", "<Leave>", lambda e: c.config(cursor=""))
        self.entry.focus_set()

    def click_btn(self, e, cmd, color):
        self.spark(e.x, e.y, color)
        self.root.after(80, cmd)

    def spark(self, x, y, color=None):
        cols = [color or self.NEON, "#ffffff", self.NEON, "#ff6fb5"]
        for _ in range(28):
            a = random.uniform(0, 2 * math.pi)
            sp = random.uniform(2, 7)
            self.sparks.append([x, y, math.cos(a) * sp, math.sin(a) * sp - 1, random.randint(10, 22), random.choice(cols)])

    def on_wheel(self, e):
        if e.x < self.canvas.winfo_width() * 0.70:
            return
        self.scroll = max(0, self.scroll + (60 if e.delta > 0 else -60))
        self.render_chat()

    def render_chat(self, again=True):
        c = self.canvas
        w, h = c.winfo_width(), c.winfo_height()
        if w < 300 or h < 300:
            return
        c.delete("chat")
        x1, wid = int(w * 0.745), int(w * 0.24)
        base = int(h * 0.875)
        y, total = base + self.scroll, 0
        for role, text in reversed(self.msgs):
            font, color, label = self.STYLE.get(role, self.STYLE["sys"])
            body = label + text
            c.create_text(x1 + 1, y + 1, text=body, anchor="sw", width=wid, font=font, fill="#000000", tags="chat")
            t = c.create_text(x1, y, text=body, anchor="sw", width=wid, font=font, fill=color, tags="chat")
            bb = c.bbox(t)
            hh = (bb[3] - bb[1]) if bb else 20
            y -= hh + 12
            total += hh + 12
        maxs = max(0, total - base + 10)
        if self.scroll > maxs and again:
            self.scroll = maxs
            self.render_chat(False)

    def add(self, role, text, save=True):
        text = str(text)
        if role == "code":
            text = text[:700]
        self.msgs.append((role, text))
        self.msgs = self.msgs[-120:]
        self.scroll = 0
        self.render_chat()
        if save and role in ("user", "carry"):
            self.transcript.append((role, text))
            self.save_chat()

    def _zap_btn(self, x1, y1, x2, y2, is_red=False):
        self.arcs = []
        col = "#fca5a5" if is_red else "#7dd3fc"
        for _ in range(22):
            sx = random.uniform(x1, x2)
            sy = random.choice([y1, y2]) + random.uniform(-3, 3)
            self.sparks.append([sx, sy, random.uniform(-2.8, 2.8), random.uniform(-2.8, 2.8), 10, col])

    def animate(self):
        c = self.canvas
        w, h = c.winfo_width(), c.winfo_height()
        self.t += 0.25
        c.delete("wave")
        c.delete("spark")
        if w > 300 and h > 300:
            for i, (bx1, by1, bx2, by2) in enumerate(self.btns):
                span = max(20, (bx2 - bx1) - 60)
                x_top = bx1 + 14 + int((self.t * 18 + i * 37) % span)
                x_bot = bx2 - 40 - int((self.t * 18 + i * 37) % span)
                c.create_line(x_top, by1, x_top + 28, by1, fill="#ffffff", width=2.2, tags="wave")
                c.create_line(x_bot, by2, x_bot + 28, by2, fill="#38bdf8", width=2.0, tags="wave")
            label, (c1, c2), amp = self.STATES.get(self.state, self.STATES["idle"])
            cx, cy = int(w * 0.33), int(h * 0.90)
            bw_h = 84
            b_pts = [cx-bw_h+8, cy-64, cx+bw_h-8, cy-64, cx+bw_h, cy-56, cx+bw_h, cy-40, cx+bw_h-8, cy-32, cx-bw_h+8, cy-32, cx-bw_h, cy-40, cx-bw_h, cy-56]
            c.create_polygon(b_pts, fill="#071e3d", outline=c1, width=1.6, tags="wave")
            c.create_oval(cx - bw_h + 14, cy - 52, cx - bw_h + 22, cy - 44, fill=c1, outline="", tags="wave")
            c.create_text(cx + 6, cy - 48, text="✦ " + label.upper(), fill="#e0f2fe", font=("Segoe UI", 11, "bold"), tags="wave")
            for i in range(-12, 13):
                bar = max(4, int(max(amp, 22) * abs(math.sin(self.t + i * 0.55)) * (1 - abs(i) / 14)))
                x = cx + i * 10
                col = "#38bdf8" if i < 0 else "#f472b6"
                c.create_line(x, cy - bar, x, cy + bar, fill=col, width=4, capstyle="round", tags="wave")
            alive = []
            for p in self.sparks:
                p[0] += p[2]
                p[1] += p[3]
                p[3] += 0.3
                p[4] -= 1
                if p[4] > 0:
                    r = 1 + p[4] / 8
                    c.create_oval(p[0] - r, p[1] - r, p[0] + r, p[1] + r, fill=p[5], outline="", tags="spark")
                    alive.append(p)
            self.sparks = alive
        self.root.after(40, self.animate)

    def set_state(self, s):
        self.state = s

    def speak(self, text):
        if self.voice_reply.get() and text:
            threading.Thread(target=speak_blocking, args=(text, self.voice.get().strip() or DEFAULT_VOICE, self.q),
                             daemon=True).start()

    def pump(self):
        try:
            while True:
                item = self.q.get_nowait()
                k = item[0]
                if k == "say":
                    self.add(item[1], item[2])
                    if item[1] == "carry":
                        self.last_say = item[2]
                elif k == "code":
                    self.add("code", item[1])
                elif k == "table":
                    self.show_table(*item[1])
                elif k == "ask":
                    item[2]["ans"] = messagebox.askyesno("Carry poochta hai", item[1][:1500])
                    item[2]["ev"].set()
                elif k == "state":
                    if not (item[1] == "idle" and self.busy):
                        self.set_state(item[1])
                elif k == "voice_text":
                    self.entry.delete(0, "end")
                    self.entry.insert(0, item[1])
                    if self.voice_chat.get():
                        self.send()
                elif k == "done":
                    self.busy = False
                    self.set_state("idle")
                    self.save_memory()
                    self.speak(first_line(self.last_say))
                    self.last_say = ""
        except queue.Empty:
            pass
        self.root.after(100, self.pump)

    # ---- table preview (screen ke darmiyan)
    def hide_table(self):
        self.canvas.delete("tbl")
        self.table_frame = None

    def show_table(self, title, df, total):
        self.hide_table()
        c = self.canvas
        w, h = c.winfo_width(), c.winfo_height()
        if w < 400 or h < 300:
            return

        shown = df
        try:
            shown = df.round(2)
        except Exception:
            pass
        shown = shown.astype(str).replace({"nan": "", "NaT": "", "None": ""}).head(8)

        x1, y1 = int(w * 0.23), int(h * 0.16)
        x2 = int(w * 0.72)
        cols = list(df.columns)
        n_cols = max(1, len(cols))
        col_w = (x2 - x1) // n_cols

        c.create_text(x1 + 6, y1 + 14, text=title, anchor="w", fill=self.NEON,
                      font=("Segoe UI", 14, "bold"), tags="tbl")
        c.create_text(x2 - 12, y1 + 14, text="✕", anchor="e", fill="#ff5c7c",
                      font=("Segoe UI", 15, "bold"), tags=("tbl", "tbl_close"))
        c.tag_bind("tbl_close", "<Button-1>", lambda e: self.hide_table())
        c.tag_bind("tbl_close", "<Enter>", lambda e: c.config(cursor="hand2"))
        c.tag_bind("tbl_close", "<Leave>", lambda e: c.config(cursor=""))

        hy = y1 + 42
        c.create_line(x1, hy + 16, x2, hy + 16, fill=self.NEON, width=1.2, tags="tbl")
        for i, col in enumerate(cols):
            cx = x1 + i * col_w + 6
            txt = str(col)[:max(8, col_w // 8)]
            c.create_text(cx, hy, text=txt, anchor="w", fill="#7dd3fc",
                          font=("Segoe UI", 10, "bold"), tags="tbl")

        ry = hy + 34
        for row in shown.itertuples(index=False):
            for i, val in enumerate(row):
                cx = x1 + i * col_w + 6
                txt = str(val)[:max(10, col_w // 7)]
                c.create_text(cx, ry, text=txt, anchor="w", fill="#e2e8f0",
                              font=("Segoe UI", 10), tags="tbl")
            c.create_line(x1, ry + 15, x2, ry + 15, fill="#1e293b", width=0.8, tags="tbl")
            ry += 32

        by = ry + 16
        c.create_text(x1 + 6, by, text="✓ Theek hai, save karo", anchor="w", fill="#37d6ee",
                      font=("Segoe UI", 11, "bold"), tags=("tbl", "tbl_ok"))
        c.create_text(x1 + 210, by, text="✎ Badlav karna hai", anchor="w", fill="#94a3b8",
                      font=("Segoe UI", 11, "bold"), tags=("tbl", "tbl_edit"))

        c.tag_bind("tbl_ok", "<Button-1>", lambda e: self.table_ok())
        c.tag_bind("tbl_edit", "<Button-1>", lambda e: self.table_change())
        for tg in ("tbl_ok", "tbl_edit"):
            c.tag_bind(tg, "<Enter>", lambda e: c.config(cursor="hand2"))
            c.tag_bind(tg, "<Leave>", lambda e: c.config(cursor=""))

        self.table_frame = True

    def table_ok(self):
        if self.busy:
            self.add("sys", "Carry abhi kaam kar raha hai, thori der baad dabayein.", save=False)
            return
        self.send("Theek hai, table pasand aa gayi. Ab isay save karo (save_table).", "Theek hai")

    def table_change(self):
        self.hide_table()
        self.add("sys", "Likhein ya bolein kya badalna hai, main naya table bana kar dikhaunga.", save=False)
        self.entry.focus_set()

    # ---- actions
    def send(self, text=None, shown=None):
        txt = (text or self.entry.get()).strip()
        if not txt or self.busy:
            return
        key = self.api_key.get().strip()
        if not key:
            self.add("sys", "Pehle Settings mein Gemini API key daalo.", save=False)
            return
        self.entry.delete(0, "end")
        self.hide_table()
        self.engine.table_block = False
        self.add("user", shown or txt)
        self.engine.auto = self.auto.get()
        self.engine.share_rows = self.share.get()
        self.history.append({"role": "user", "parts": [{"text": txt}]})
        self.busy = True
        self.stop.clear()
        self.set_state("think")
        threading.Thread(target=self.work, args=(key,), daemon=True).start()

    def work(self, key):
        try:
            model = self.model.get().strip() or DEFAULT_MODEL
            run_agent(self.engine, self.history,
                      lambda h: gemini_call(key, model, h, lambda m: self.q.put(("say", "sys", m))),
                      lambda t: self.q.put(("say", "carry", t)),
                      lambda: self.stop.is_set())
        except Exception as e:
            self.q.put(("say", "sys", str(e)))
        finally:
            self.q.put(("done",))

    def do_stop(self):
        self.stop.set()
        self.add("sys", "Rok raha hoon...", save=False)
        def listen(self):
            if sr is None:
               self.add("sys", "Mic ke liye install karo: pip install SpeechRecognition sounddevice", save=False)
            return

        def _run():
            try:
                r = sr.Recognizer()
                try:
                    import pyaudio  # noqa: F401
                    has_pa = True
                except ImportError:
                    has_pa = False
                if has_pa:
                    with sr.Microphone() as src:
                        self.q.put(("state", "listen"))
                        r.adjust_for_ambient_noise(src, 0.5)
                        audio = r.listen(src, timeout=8, phrase_time_limit=20)
                else:
                    audio = record_sd(self.q)
                self.q.put(("state", "think"))
                try:
                    text = r.recognize_google(audio, language="ur-PK")
                except Exception:
                    text = r.recognize_google(audio, language="en-US")
                self.q.put(("voice_text", text))
            except ImportError:
                self.q.put(("say", "sys", "Mic ke liye ye chalayein: pip install sounddevice"))
            except Exception as e:
                self.q.put(("say", "sys", f"Mic masla: {e}"))
            finally:
                if not self.busy:
                    self.q.put(("state", "idle"))
        threading.Thread(target=_run, daemon=True).start()

    def demo(self):
        if self.busy:
            return
        self.engine.setup("Demo")
        self.history = []
        p = make_demo(os.path.join(self.engine.proj, "input"))
        self.send(f"Sir ne demo sales file di hai: {p}\nIs ko load karo, poora saaf karo aur report banao.",
                  "Demo data saaf karo")

    def pick_file(self):
        if self.busy:
            return
        p = filedialog.askopenfilename(title="Client ki file chuno",
                                       filetypes=[("Data files", "*.csv *.xlsx *.xls *.xlsm *.json"), ("All", "*.*")])
        if not p:
            return
        name = simpledialog.askstring("Client", "Client ka naam? (folder ke liye)", parent=self.root) or "client"
        self.engine.setup(name)
        self.history = []
        self.send(f"Sir ne client '{name}' ki file di hai: {p}\nIs ko load karo, check karo, saaf karo aur report banao.",
                  f"Client file: {os.path.basename(p)}")

    def open_out(self):
        try:
            os.startfile(self.engine.out)
        except Exception as e:
            self.add("sys", f"Folder nahi khula: {e}", save=False)

    def approve(self):
        try:
            dest, n = self.engine.approve()
            self.add("sys", f"{n} files 'ready_to_send' mein copy ho gayin:\n{dest}", save=False)
        except Exception as e:
            self.add("sys", f"Masla: {e}", save=False)

    def clear_chat(self):
        if self.busy:
            self.stop.set()
        self.hide_table()
        self.history, self.transcript, self.msgs, self.scroll = [], [], [], 0
        for fp in (MEMORY, CHAT):
            try:
                if os.path.exists(fp):
                    os.remove(fp)
            except Exception as e:
                self.add("sys", f"File hata nahi saki: {fp} ({e})", save=False)
        self.add("sys", "Chat aur memory saaf kar di gayi.", save=False)

    def settings(self):
        bg = "#071a33"
        w = tk.Toplevel(self.root)
        w.title("Settings")
        w.configure(bg=bg)
        w.geometry("560x560")
        w.grab_set()

        def row(label, var, show=None):
            tk.Label(w, text=label, bg=bg, fg="#9fdcff", font=("Segoe UI", 10)).pack(anchor="w", padx=14, pady=(10, 0))
            tk.Entry(w, textvariable=var, show=show, font=("Segoe UI", 11), bg="#0b2a4a", fg="#ffffff",
                     insertbackground="#ffffff", relief="flat").pack(fill="x", padx=14, ipady=5)

        row("Gemini API key (sirf Gemini ki)", self.api_key, "*")
        row("Model", self.model)
        row("Awaz (edge-tts voice)", self.voice)
        for text, var in [("Auto mode: code/commands bina poochay chalao (delete aur khatarnak commands phir bhi poochengi)", self.auto),
                          ("Data ki pehli 5 rows Gemini ko dikhao (band = nahi dikhao)", self.share),
                          ("Carry jawab bole", self.voice_reply),
                          ("Mic se bolne par seedha bhejo", self.voice_chat),
                          ("Key yaad rakho (is computer par file mein)", self.remember)]:
            tk.Checkbutton(w, text=text, variable=var, bg=bg, fg="#ffffff", selectcolor="#0b2a4a",
                           activebackground=bg, activeforeground="#ffffff", wraplength=520,
                           justify="left").pack(anchor="w", padx=14, pady=2)

        def save():
            cfg = {"model": self.model.get().strip(), "voice": self.voice.get().strip(), "auto": self.auto.get(),
                   "share": self.share.get(), "voice_reply": self.voice_reply.get(),
                   "voice_chat": self.voice_chat.get()}
            if self.remember.get():
                cfg["key"] = self.api_key.get().strip()
            save_cfg(cfg)
            w.destroy()
            self.add("sys", "Settings save ho gayin.", save=False)

        def models():
            try:
                names = list_models(self.api_key.get().strip())
                messagebox.showinfo("Models", "\n".join(names[:40]), parent=w)
            except Exception as e:
                messagebox.showerror("Masla", str(e), parent=w)

        tk.Button(w, text="Models ki list dekho", command=models, bg="#0d2f57", fg="#ffffff", relief="flat").pack(pady=(12, 4), ipady=3)
        tk.Button(w, text="Save", command=save, bg="#37d6ee", fg="#06384a", relief="flat",
                  font=("Segoe UI", 11, "bold")).pack(pady=6, ipadx=30, ipady=4)


def design_website(self, name="site", brief="", image="", **_):
    import base64
    from pathlib import Path
    parts = [{"text": "Expert web designer. Return ONE complete index.html only. Beautiful, "
              "responsive, smooth effects. For 3D use three.js from a CDN with OrbitControls, "
              "lights and shadows. If a floor plan image is given, follow its rooms and "
              "sizes exactly.\nBrief: " + brief}]
    if image:
        with open(image, "rb") as f:
            mime = "image/png" if image.lower().endswith(".png") else "image/jpeg"
            parts.append({"inline_data": {"mime_type": mime,
                          "data": base64.b64encode(f.read()).decode()}})
    try:
        with open(CONFIG, encoding="utf-8") as f:
            key = next((v for v in json.load(f).values() if str(v).startswith("AIza")), os.environ.get("GEMINI_API_KEY", ""))
    except Exception:
        key = os.environ.get("GEMINI_API_KEY", "")
    req = urllib.request.Request(
        API + f"models/{DEFAULT_MODEL}:generateContent",
        data=json.dumps({"contents": [{"parts": parts}]}).encode(),
        headers={"x-goog-api-key": key, "Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=400) as r:
        html = json.load(r)["candidates"][0]["content"]["parts"][0]["text"]
    html = re.sub(r"^```\w*\s*|```\s*$", "", html.strip())
    os.makedirs(BASE, exist_ok=True)
    path = Path(BASE, time.strftime("site_%Y%m%d_%H%M%S.html")).resolve()
    path.write_text(html, encoding="utf-8")
    webbrowser.open(path.as_uri())
    return f"Website ban gayi: {path}"


Engine.design_website = design_website
TOOL_NAMES += ("design_website",)
SYSTEM += ('\n- design_website args: {"brief": "poori detail", "image": "naqsha path, optional"}. '
           'Har website aur 3D website ke liye yahi use karo.')


# ==================== PHONE CALL CLOUD SERVER (Render.com) ====================
try:
    from fastapi import FastAPI
    from fastapi.middleware.cors import CORSMiddleware
    from fastapi.responses import HTMLResponse, StreamingResponse
    from pydantic import BaseModel
    import edge_tts

    cloud_app = FastAPI()
    cloud_app.add_middleware(
        CORSMiddleware,
        allow_origins=["*"],
        allow_methods=["*"],
        allow_headers=["*"],
    )
    cloud_history = []

    class CallMsg(BaseModel):
        text: str

    CALL_SCREEN_HTML = """<!DOCTYPE html>
<html lang="ur">
<head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Call Carry AI</title>
<style>
body{background:#050b18;color:#fff;font-family:'Segoe UI',sans-serif;display:flex;flex-direction:column;align-items:center;justify-content:space-between;height:90vh;padding:30px 20px;margin:0}
.avatar{width:130px;height:130px;border-radius:50%;background:radial-gradient(circle,#27d8ff,#071a33);border:3px solid #27d8ff;display:flex;align-items:center;justify-content:center;font-size:52px;font-weight:bold;margin-top:40px;box-shadow:0 0 35px rgba(39,216,255,.5)}
.status{font-size:19px;color:#35e0ff;text-align:center;margin:25px 0;line-height:1.5}
.call-btn{width:85px;height:85px;border-radius:50%;border:none;font-size:34px;cursor:pointer;color:#fff;background:#10b981;box-shadow:0 4px 25px rgba(16,185,129,.5);margin-bottom:40px}
.call-btn.active{background:#ef4444;box-shadow:0 4px 25px rgba(239,68,68,.5)}
</style>
</head>
<body>
<div style="text-align:center"><div class="avatar">C</div><h1 style="margin-bottom:5px;color:#27d8ff">Carry AI</h1><div class="status" id="status">Call milane ke liye button dabayein</div></div>
<button class="call-btn" id="callBtn" onclick="toggleCall()">📞</button>
<script>
let isCalling=false,recognition,currentAudio=null;
const SR=window.SpeechRecognition||window.webkitSpeechRecognition;
if(SR){
  recognition=new SR();recognition.lang='ur-PK';recognition.interimResults=false;
  recognition.onresult=async(e)=>{const t=e.results[0][0].transcript;document.getElementById("status").innerText="Aap: "+t+"\\nCarry soch raha hai...";await sendToCarry(t)};
  recognition.onerror=()=>{if(isCalling)setTimeout(()=>recognition.start(),500)};
}
function toggleCall(){
  const btn=document.getElementById("callBtn"),st=document.getElementById("status");
  if(!isCalling){isCalling=true;btn.classList.add("active");st.innerText="Connected! Ab bolein...";recognition.start()}
  else{isCalling=false;btn.classList.remove("active");st.innerText="Call khatam ho gayi";recognition.stop();if(currentAudio)currentAudio.pause()}
}
async function sendToCarry(text){
  try{
    const res=await fetch("/chat",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({text:text})});
    const blob=await res.blob();currentAudio=new Audio(URL.createObjectURL(blob));
    document.getElementById("status").innerText="Carry bol raha hai...";
    currentAudio.onended=()=>{if(isCalling){document.getElementById("status").innerText="Sun raha hoon... Bolein";recognition.start()}};
    currentAudio.play();
  }catch(e){document.getElementById("status").innerText="Server connect nahi ho saka"}
}
</script>
</body>
</html>
"""

    @cloud_app.get("/", response_class=HTMLResponse)
    def cloud_home():
        return CALL_SCREEN_HTML

    @cloud_app.post("/chat")
    async def cloud_chat(msg: CallMsg):
        user_text = msg.text.strip()
        if not user_text:
            return {"error": "Empty"}
        g_key = os.environ.get("GEMINI_API_KEY", "") or load_cfg().get("key", "")
        cloud_history.append({"role": "user", "parts": [{"text": user_text}]})
        trim_history(cloud_history)
        raw = gemini_call(g_key, DEFAULT_MODEL, cloud_history)
        cloud_history.append({"role": "model", "parts": [{"text": raw}]})
        reply_text = parse_reply(raw).get("say", "Main samajh nahi payi, dobara bolein.")
        clean = re.sub(r"[*#`_]", "", reply_text).strip()[:500]
        audio_bytes = None
        el_key = os.environ.get("ELEVENLABS_API_KEY", "")
        if el_key:
            try:
                import requests
                el_url = "https://api." + "elevenlabs.io/v1/text-to-speech/" + ELEVENLABS_VOICE_ID
                r = requests.post(
                    el_url,
                    json={"text": clean, "model_id": "eleven_multilingual_v2",
                          "voice_settings": {"stability": 0.42, "similarity_boost": 0.82, "style": 0.65, "use_speaker_boost": True, "speed": 0.88}},
                    headers={"Accept": "audio/mpeg", "Content-Type": "application/json", "xi-api-key": el_key},
                    timeout=10
                )
                if r.status_code == 200:
                    audio_bytes = r.content
            except Exception:
                pass
        if not audio_bytes:
            comm = edge_tts.Communicate(clean, "hi-IN-SwaraNeural", rate="+5%")
            fp = io.BytesIO()
            async for chunk in comm.stream():
                if chunk["type"] == "audio":
                    fp.write(chunk["data"])
            audio_bytes = fp.getvalue()
        return StreamingResponse(io.BytesIO(audio_bytes), media_type="audio/mpeg")
except ImportError:
    cloud_app = None

if __name__ == "__main__":
    if tk is not None:
        root = tk.Tk()
        App(root)
        root.mainloop()