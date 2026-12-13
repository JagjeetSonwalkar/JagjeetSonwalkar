#!/usr/bin/env python3
"""
Auto-updating GitHub profile README.

Reads every file in every public repo of a user, detects languages, tools and
techniques, builds SVG charts and rewrites the marked sections of README.md.

Modes
  python scripts/update_profile.py                  # GitHub mode (clones repos)
  python scripts/update_profile.py --local ./repos  # test on local folders
"""
import argparse, json, math, os, re, shutil, subprocess, sys, tempfile
import urllib.request
from collections import defaultdict
from datetime import datetime, timezone
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
ASSETS = ROOT / "assets"
README = ROOT / "README.md"
USERNAME = os.getenv("PROFILE_USER", "JagjeetSonwalkar")
PROFILE_REPO = USERNAME  # the special profile repo; excluded from the scan

SKIP_DIRS = {".git", "node_modules", "venv", ".venv", "env", "site-packages",
             "__pycache__", ".ipynb_checkpoints", "dist", "build", "out",
             ".idea", ".vscode", "target", "migrations"}
MAX_TEXT = 2_000_000
MAX_NB = 25_000_000

EXT_LANG = {".py": "Python", ".ipynb": "Python", ".java": "Java", ".c": "C",
            ".cpp": "C++", ".cc": "C++", ".hpp": "C++", ".h": "C++",
            ".sql": "SQL", ".js": "JavaScript", ".html": "HTML", ".css": "CSS"}
LANG_COLOR = {"Python": "#3776AB", "Java": "#E76F00", "C": "#6E7B8B", "C++": "#00599C",
              "SQL": "#CC8A00", "JavaScript": "#F7DF1E", "HTML": "#E34F26",
              "CSS": "#2965F1", "DAX": "#F2C811"}
KIND = {".py": "py", ".ipynb": "py", ".java": "java", ".c": "cpp", ".cpp": "cpp",
        ".cc": "cpp", ".hpp": "cpp", ".h": "cpp", ".sql": "sql", ".js": "js",
        ".html": "web", ".css": "web", ".md": "doc", ".txt": "doc"}

AREAS = {
    "Data Analysis & BI": "#2F81F7",
    "Machine Learning": "#A371F7",
    "Computer Vision & Deep Learning": "#F778BA",
    "Databases & SQL": "#F0883E",
    "Backend & Web": "#3FB950",
    "Systems & Networking": "#39C5CF",
    "Core Programming & DSA": "#D29922",
}

# (name, area, kind-set, regex, type)   type: tool | technique
R = []
def rule(name, area, kinds, pattern, typ="tool", flags=re.I):
    R.append((name, area, set(kinds.split()), re.compile(pattern, flags), typ))

# ---- Python data stack
rule("pandas", "Data Analysis & BI", "py", r"\b(import|from)\s+pandas\b")
rule("NumPy", "Data Analysis & BI", "py", r"\b(import|from)\s+numpy\b")
rule("Matplotlib", "Data Analysis & BI", "py", r"\b(import|from)\s+matplotlib\b")
rule("Seaborn", "Data Analysis & BI", "py", r"\b(import|from)\s+seaborn\b")
rule("SciPy", "Data Analysis & BI", "py", r"\b(import|from)\s+scipy\b")
rule("ydata-profiling", "Data Analysis & BI", "py", r"ydata_profiling|pandas_profiling")
rule("Plotly", "Data Analysis & BI", "py", r"\b(import|from)\s+plotly\b")
rule("Excel", "Data Analysis & BI", "py doc", r"read_excel|openpyxl|\bMicrosoft Excel\b|\bExcel\b")
rule("Power BI", "Data Analysis & BI", "doc", r"\bPower\s?BI\b")
rule("DAX", "Data Analysis & BI", "doc", r"\bDAX\b")
rule("Power Query", "Data Analysis & BI", "doc", r"\bPower Query\b")
rule("Tableau", "Data Analysis & BI", "doc", r"\bTableau\b")
rule("Exploratory Data Analysis", "Data Analysis & BI", "py", r"\.describe\(|\.info\(\)|\.value_counts\(|\.corr\(|\bpairplot\b", "technique")
rule("Data Cleaning", "Data Analysis & BI", "py", r"\.dropna\(|\.fillna\(|drop_duplicates\(|\.isnull\(\)|\.isna\(\)", "technique")
rule("Data Visualization", "Data Analysis & BI", "py", r"\bplt\.|\bsns\.", "technique")
rule("Statistics & Hypothesis Testing", "Data Analysis & BI", "py", r"scipy\.stats|ttest|chi2|confidence interval|\bp-value\b", "technique")
rule("Feature Engineering", "Machine Learning", "py", r"get_dummies|OneHotEncoder|LabelEncoder|PolynomialFeatures|\.apply\(lambda", "technique")
# ---- ML
rule("scikit-learn", "Machine Learning", "py", r"\b(import|from)\s+sklearn\b")
rule("Random Forest", "Machine Learning", "py", r"RandomForest", "technique")
rule("Gradient Boosting / AdaBoost", "Machine Learning", "py", r"GradientBoosting|AdaBoost|XGB", "technique")
rule("Decision Trees & Bagging", "Machine Learning", "py", r"DecisionTree|BaggingClassifier", "technique")
rule("K-Means Clustering", "Machine Learning", "py", r"KMeans", "technique")
rule("Regression Models", "Machine Learning", "py", r"LinearRegression|LogisticRegression|Ridge\(|Lasso\(", "technique")
rule("ML Pipelines", "Machine Learning", "py", r"\bPipeline\(|ColumnTransformer", "technique")
rule("Hyperparameter Tuning", "Machine Learning", "py", r"GridSearchCV|RandomizedSearchCV", "technique")
rule("Cross-Validation", "Machine Learning", "py", r"cross_val|StratifiedKFold|\bKFold\b", "technique")
rule("Feature Scaling", "Machine Learning", "py", r"StandardScaler|MinMaxScaler", "technique")
rule("Model Evaluation", "Machine Learning", "py", r"classification_report|confusion_matrix|silhouette|roc_auc|f1_score", "technique")
rule("Model Persistence (joblib)", "Machine Learning", "py", r"\bjoblib\b|\bpickle\b", "technique")
rule("PCA / Dimensionality Reduction", "Machine Learning", "py", r"\bPCA\b", "technique")
# ---- CV / DL
rule("OpenCV", "Computer Vision & Deep Learning", "py", r"\bcv2\b|import opencv")
rule("YOLOv8 (Ultralytics)", "Computer Vision & Deep Learning", "py", r"ultralytics|\bYOLO\(")
rule("TensorFlow / Keras", "Computer Vision & Deep Learning", "py", r"\b(import|from)\s+(tensorflow|keras)\b")
rule("PyTorch", "Computer Vision & Deep Learning", "py", r"\bimport torch\b")
rule("Object Tracking", "Computer Vision & Deep Learning", "py", r"ByteTrack|bytetrack|\.track\(", "technique")
# ---- Databases
rule("MySQL", "Databases & SQL", "py sql java doc", r"mysql", "tool")
rule("JDBC", "Databases & SQL", "java", r"java\.sql|DriverManager")
rule("SQL Joins", "Databases & SQL", "sql", r"\bJOIN\b", "technique")
rule("CTEs", "Databases & SQL", "sql", r"\bWITH\s+\w+\s+AS\s*\(", "technique")
rule("Window Functions", "Databases & SQL", "sql", r"\bOVER\s*\(", "technique")
rule("Aggregation & Grouping", "Databases & SQL", "sql", r"\bGROUP BY\b", "technique")
rule("Conditional Logic (CASE WHEN)", "Databases & SQL", "sql", r"\bCASE\s+WHEN\b", "technique")
rule("Stored Procedures", "Databases & SQL", "sql", r"CREATE\s+PROCEDURE", "technique")
rule("Schema Design & Constraints", "Databases & SQL", "sql", r"CREATE\s+TABLE|FOREIGN KEY|PRIMARY KEY", "technique")
# ---- Backend / web
rule("Streamlit", "Backend & Web", "py", r"\b(import|from)\s+streamlit\b")
rule("Django", "Backend & Web", "py", r"\b(import|from)\s+django\b")
rule("Flask", "Backend & Web", "py", r"\b(import|from)\s+flask\b")
rule("Spring Boot", "Backend & Web", "java", r"org\.springframework")
rule("Lombok", "Backend & Web", "java", r"lombok")
rule("REST APIs", "Backend & Web", "java py", r"@RestController|@GetMapping|@PostMapping|requests\.(get|post)|HttpURLConnection", "technique")
rule("JSON Handling", "Backend & Web", "java py", r"org\.json|import json\b", "technique")
rule("HTML", "Backend & Web", "web", r"<html|<!doctype", "tool")
rule("JavaScript", "Backend & Web", "js", r"function|const |let ", "tool")
# ---- Systems / networking
rule("Socket Programming", "Systems & Networking", "py java", r"import socket\b|java\.net\.(Server)?Socket")
rule("Multithreading", "Systems & Networking", "py java", r"import threading|extends Thread|implements Runnable|ReentrantLock|synchronized", "technique")
rule("Encryption (AES / PBKDF2)", "Systems & Networking", "py java", r"Crypto\.Cipher|PBKDF2|javax\.crypto", "technique")
rule("File Handling", "Systems & Networking", "py java cpp", r"java\.io\.File|FileInputStream|FileOutputStream|open\([^)]*['\"][rwab]b?['\"]|\bfopen\b|\bshutil\b|\bos\.listdir", "technique")
rule("OS / File-System Concepts", "Systems & Networking", "cpp", r"unistd\.h|\binode\b|lseek", "technique")
rule("Compression (zlib)", "Systems & Networking", "py", r"import zlib", "technique")
rule("CLI Design (argparse)", "Systems & Networking", "py", r"\bargparse\b|sys\.argv", "technique")
# ---- Core programming
rule("Object-Oriented Programming", "Core Programming & DSA", "java cpp py", r"\b(extends|implements|abstract class|interface|virtual)\b|\bclass\s+\w+\s*(\(|:|\{)", "technique")
rule("Java Collections", "Core Programming & DSA", "java", r"java\.util\.(ArrayList|HashMap|LinkedList|HashSet|TreeMap|Vector|Stack|Hashtable|Collection)|\bimport java\.util\.\*")
rule("Generics & Templates", "Core Programming & DSA", "java cpp", r"template\s*<|class\s+\w+\s*<\s*\w+\s*>", "technique")
rule("GUI (AWT / Swing)", "Core Programming & DSA", "java", r"java\.awt|javax\.swing")

PATH_RULES = [
    ("Data Structures & Algorithms", "Core Programming & DSA", "technique",
     re.compile(r"(stack|queue|linkedlist|_ll\b|singly|doubly|circular|bst|binary.?tree|sort|search|graph|heap|hash)", re.I)),
    ("Problem Solving Practice", "Core Programming & DSA", "technique",
     re.compile(r"problem-solving|problemon|leetcode|practice", re.I)),
]
FILE_RULES = [  # binary / non-text evidence by extension
    (".pbix", "Power BI", "Data Analysis & BI", "tool"),
    (".xlsx", "Excel", "Data Analysis & BI", "tool"),
    (".xls", "Excel", "Data Analysis & BI", "tool"),
    (".pkl", "Model Persistence (joblib)", "Machine Learning", "technique"),
]

BADGE_SLUG = {"pandas": "pandas", "NumPy": "numpy", "Matplotlib": "plotly", "scikit-learn": "scikitlearn",
              "OpenCV": "opencv", "Streamlit": "streamlit", "Django": "django", "Spring Boot": "springboot",
              "MySQL": "mysql", "TensorFlow / Keras": "tensorflow", "PyTorch": "pytorch", "HTML": "html5",
              "JavaScript": "javascript", "Power BI": "powerbi"}

# ------------------------------------------------------------------ scanning
def read_text(path: Path):
    try:
        size = path.stat().st_size
        if path.suffix == ".ipynb":
            if size > MAX_NB: return ""
            nb = json.loads(path.read_text(encoding="utf-8", errors="ignore"))
            cells = nb.get("cells", [])
            return "\n".join("".join(c.get("source", [])) for c in cells if c.get("cell_type") == "code")
        if size > MAX_TEXT: return ""
        return path.read_text(encoding="utf-8", errors="ignore")
    except Exception:
        return ""

def scan_repo(path: Path):
    res = {"loc": defaultdict(int), "files": 0, "tech": defaultdict(int),
           "meta": {}, "fileexts": defaultdict(int)}
    for dirpath, dirnames, filenames in os.walk(path):
        if "pyvenv.cfg" in filenames:
            dirnames[:] = []; continue
        dirnames[:] = [d for d in dirnames if d not in SKIP_DIRS and not d.endswith(".egg-info")]
        for fn in filenames:
            p = Path(dirpath) / fn
            ext = p.suffix.lower()
            rel = str(p.relative_to(path)).replace("\\", "/")
            res["files"] += 1
            res["fileexts"][ext] += 1
            for e, name, area, typ in FILE_RULES:
                if ext == e:
                    res["tech"][(name, area, typ)] += 1
            kind = KIND.get(ext)
            if ext in EXT_LANG or kind in ("doc",):
                text = read_text(p)
                if not text: continue
                if ext in EXT_LANG:
                    n = sum(1 for l in text.splitlines() if l.strip())
                    res["loc"][EXT_LANG[ext]] += n
                    for pname, parea, ptyp, prx in PATH_RULES:
                        if prx.search(rel):
                            res["tech"][(pname, parea, ptyp)] += 1
                if fn.lower() == "dax_measures.txt":
                    res["loc"]["DAX"] += sum(1 for l in text.splitlines() if l.strip())
                if kind:
                    for name, area, kinds, rx, typ in R:
                        if kind in kinds and rx.search(text):
                            res["tech"][(name, area, typ)] += 1
    return res

def first_description(path: Path):
    rd = next((p for p in path.glob("README*") if p.is_file()), None)
    if not rd: return ""
    for line in rd.read_text(encoding="utf-8", errors="ignore").splitlines():
        s = line.strip()
        if s and not s.lower().startswith(("welcome", "all ")) and not s.startswith(("#", "!", "[", "<", "|", "-", ">", "`", "*")):
            return s[:140]
    return ""

# ------------------------------------------------------------------ GitHub
def api(url):
    req = urllib.request.Request(url, headers={"Accept": "application/vnd.github+json",
                                               "User-Agent": "profile-updater"})
    tok = os.getenv("GITHUB_TOKEN")
    if tok: req.add_header("Authorization", f"Bearer {tok}")
    with urllib.request.urlopen(req, timeout=30) as r:
        return json.load(r)

def github_repos():
    out, page = [], 1
    while True:
        batch = api(f"https://api.github.com/users/{USERNAME}/repos?per_page=100&page={page}&type=owner")
        if not batch: break
        out += batch; page += 1
    return [r for r in out if not r["fork"] and not r["archived"] and r["name"].lower() != PROFILE_REPO.lower()]

# ------------------------------------------------------------------ SVG
FONT = "font-family=\"'Segoe UI',Ubuntu,Helvetica,Arial,sans-serif\""
STYLE = """<style>
.bg{fill:#ffffff;stroke:#d0d7de}.t{fill:#1f2328}.s{fill:#656d76}.tr{fill:#eaeef2}
@media (prefers-color-scheme:dark){.bg{fill:#0d1117;stroke:#30363d}.t{fill:#e6edf3}.s{fill:#8b949e}.tr{fill:#21262d}}
</style>"""

def svg_wrap(w, h, title, sub, body):
    return (f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" viewBox="0 0 {w} {h}">{STYLE}'
            f'<rect class="bg" x="0.5" y="0.5" width="{w-1}" height="{h-1}" rx="10"/>'
            f'<text class="t" x="24" y="34" {FONT} font-size="18" font-weight="700">{escape(title)}</text>'
            f'<text class="s" x="24" y="54" {FONT} font-size="12">{escape(sub)}</text>{body}</svg>')

def bars(items, x, y, w, color_of, label_w=200, row=30, maxv=None):
    maxv = maxv or max(v for _, v, _ in items)
    out = []
    for i, (name, val, note) in enumerate(items):
        yy = y + i * row
        bw = max(4, (w - label_w - 90) * val / maxv)
        out.append(f'<text class="t" x="{x}" y="{yy+14}" {FONT} font-size="13">{escape(name)}</text>')
        out.append(f'<rect class="tr" x="{x+label_w}" y="{yy+3}" width="{w-label_w-90}" height="14" rx="7"/>')
        out.append(f'<rect x="{x+label_w}" y="{yy+3}" width="{bw:.1f}" height="14" rx="7" fill="{color_of(name)}">'
                   f'<animate attributeName="width" from="0" to="{bw:.1f}" dur="0.9s" fill="freeze"/></rect>')
        out.append(f'<text class="s" x="{x+w-80}" y="{yy+14}" {FONT} font-size="12">{escape(note)}</text>')
    return "".join(out)

def chart_languages(loc):
    total = sum(loc.values()) or 1
    items = sorted(loc.items(), key=lambda kv: -kv[1])
    W, bar_w, x0 = 760, 712, 24
    body, x = [], x0
    for name, v in items:
        w = bar_w * v / total
        if w < 1: continue
        body.append(f'<rect x="{x:.1f}" y="74" width="{w:.1f}" height="16" fill="{LANG_COLOR.get(name, "#8b949e")}"/>')
        x += w
    body.append(f'<rect x="{x0}" y="74" width="{bar_w}" height="16" rx="8" fill="none" stroke="#0000" />')
    cols, ly = 3, 118
    for i, (name, v) in enumerate(items):
        cx = x0 + (i % cols) * 240
        cy = ly + (i // cols) * 28
        body.append(f'<circle cx="{cx+6}" cy="{cy-4}" r="6" fill="{LANG_COLOR.get(name, "#8b949e")}"/>')
        body.append(f'<text class="t" x="{cx+20}" y="{cy}" {FONT} font-size="13">{escape(name)} '
                    f'<tspan class="s">{100*v/total:.1f}% · {v:,} lines</tspan></text>')
    H = ly + ((len(items) - 1) // cols + 1) * 28 + 14
    return svg_wrap(W, H, "Languages", f"{total:,} lines of code across all repositories", "".join(body))

def chart_areas(area_scores, area_repos):
    items = [(a, s, f"{s:.0f}%") for a, s in sorted(area_scores.items(), key=lambda kv: -kv[1]) if s > 0]
    W, row = 760, 36
    body = bars(items, 24, 76, W - 48, lambda n: AREAS.get(n, "#2F81F7"), label_w=250, row=row)
    return svg_wrap(W, 76 + len(items) * row + 18, "Where I work",
                    "Share of evidence (files using related tools & techniques)", body)

def chart_top(title, sub, entries, color, repo_count=None):
    W, row = 760, 30
    items = [(n, c, f"{repo_count.get(n, 1)} repo" + ("s" if repo_count.get(n, 1) != 1 else "")) for n, c, a in entries]
    palette = lambda n: AREAS.get(dict((e[0], e[2]) for e in entries).get(n), color)
    body = bars(items, 24, 76, W - 48, palette, label_w=250, row=row)
    return svg_wrap(W, 76 + len(items) * row + 18, title, sub, body)

# ------------------------------------------------------------------ README
def replace_section(text, name, content):
    pat = re.compile(rf"(<!--START_SECTION:{name}-->)(.*?)(<!--END_SECTION:{name}-->)", re.S)
    if not pat.search(text):
        print(f"warning: marker '{name}' not found", file=sys.stderr); return text
    return pat.sub(lambda m: f"{m.group(1)}\n{content}\n{m.group(3)}", text)

def badge(name):
    slug = BADGE_SLUG.get(name)
    label = name.replace("-", "--").replace("_", "__").replace(" ", "_").replace("/", "%2F")
    logo = f"&logo={slug}&logoColor=white" if slug else ""
    return f"![{name}](https://img.shields.io/badge/{label}-30363d?style=flat-square{logo})"

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--local", help="folder whose sub-folders are repos (testing)")
    args = ap.parse_args()
    ASSETS.mkdir(exist_ok=True)
    tmp = None
    repos = []  # (name, path, description, updated, url)
    if args.local:
        for d in sorted(Path(args.local).iterdir()):
            if d.is_dir() and d.name.lower() != PROFILE_REPO.lower():
                repos.append((d.name, d, first_description(d), "", f"https://github.com/{USERNAME}/{d.name}"))
    else:
        tmp = Path(tempfile.mkdtemp())
        for r in github_repos():
            dest = tmp / r["name"]
            subprocess.run(["git", "clone", "--depth", "1", "-q", r["clone_url"], str(dest)], check=False)
            if dest.exists():
                repos.append((r["name"], dest, r.get("description") or first_description(dest),
                              r["pushed_at"][:10], r["html_url"]))
    if not repos:
        print("no repositories found"); return

    total_loc, tech_files, tech_repos = defaultdict(int), defaultdict(int), defaultdict(set)
    per_repo, total_files = {}, 0
    for name, path, desc, upd, url in repos:
        s = scan_repo(path)
        per_repo[name] = (s, desc, upd, url)
        total_files += s["files"]
        for l, n in s["loc"].items(): total_loc[l] += n
        for key, n in s["tech"].items():
            tech_files[key] += n; tech_repos[key].add(name)
        print(f"scanned {name}: {s['files']} files")

    # evidence score: sqrt of matching files per repo, summed (stops one huge repo dominating)
    tech_score = defaultdict(float)
    for rname, (rs, _, _, _) in per_repo.items():
        for key, n in rs["tech"].items():
            tech_score[key] += math.sqrt(n)
    tech = dict(tech_score)
    area_scores, area_repos = defaultdict(float), defaultdict(set)
    for (name, area, typ), sc in tech.items():
        area_scores[area] += sc
        area_repos[area] |= tech_repos[(name, area, typ)]
    top = sum(area_scores.values()) or 1
    area_pct = {a: 100 * sc / top for a, sc in area_scores.items()}
    area_repo_n = {a: len(r) for a, r in area_repos.items()}

    def ranked(kind):
        return sorted(((n, sc, a) for (n, a, t), sc in tech.items() if t == kind),
                      key=lambda x: -x[1])[:12]
    tools, techniques = ranked("tool"), ranked("technique")

    rc = {k[0]: len(v) for k, v in tech_repos.items()}
    (ASSETS / "languages.svg").write_text(chart_languages(total_loc), encoding="utf-8")
    ap_items = {a: round(p, 1) for a, p in area_pct.items()}
    svg_areas = chart_areas(ap_items, area_repo_n)
    (ASSETS / "areas.svg").write_text(svg_areas, encoding="utf-8")
    (ASSETS / "tools.svg").write_text(chart_top("Tools & Technologies", "Detected from imports, dependencies and project files", tools, "#2F81F7", rc), encoding="utf-8")
    (ASSETS / "techniques.svg").write_text(chart_top("Techniques", "Detected from code patterns (ML, SQL, systems, DSA...)", techniques, "#A371F7", rc), encoding="utf-8")

    now = datetime.now(timezone.utc).strftime("%d %b %Y, %H:%M UTC")
    overview = (f"**{len(repos)}** repositories · **{total_files:,}** files read · "
                f"**{sum(total_loc.values()):,}** lines of code · "
                f"**{len(tech)}** tools & techniques detected  \n"
                f"<sub>Auto-generated by [`scripts/update_profile.py`](scripts/update_profile.py) · last run {now}</sub>")
    graphics = "\n".join([
        '<p align="center"><img src="assets/areas.svg" alt="Areas of work"/></p>',
        '<p align="center"><img src="assets/languages.svg" alt="Languages"/></p>',
        '<p align="center"><img src="assets/tools.svg" alt="Tools"/></p>',
        '<p align="center"><img src="assets/techniques.svg" alt="Techniques"/></p>'])
    tags = " ".join(badge(n) for n, c, a in tools)

    rows = ["| Repository | About | Main language | Key tools & techniques |", "|---|---|---|---|"]
    for name, (s, desc, upd, url) in sorted(per_repo.items(), key=lambda kv: -kv[1][0]["files"]):
        langs = sorted(s["loc"].items(), key=lambda kv: -kv[1])
        main_lang = langs[0][0] if langs else "-"
        rt = sorted(((k, v) for k, v in s["tech"].items() if k[2] == "tool"), key=lambda kv: -kv[1])[:4]
        rq = sorted(((k, v) for k, v in s["tech"].items() if k[2] == "technique"), key=lambda kv: -kv[1])[:3]
        chips = ", ".join(f"`{k[0]}`" for k, _ in rt + rq) or "-"
        rows.append(f"| [{name}]({url}) | {desc.replace('|', '/')} | {main_lang} | {chips} |")
    repos_md = "\n".join(rows)

    text = README.read_text(encoding="utf-8")
    for key, val in (("overview", overview), ("graphics", graphics), ("tags", tags), ("repos", repos_md)):
        text = replace_section(text, key, val)
    README.write_text(text, encoding="utf-8")

    (ROOT / "assets" / "stats.json").write_text(json.dumps({
        "updated": now, "repos": len(repos), "files": total_files, "loc": total_loc,
        "areas": ap_items, "tools": [(n, round(c, 1)) for n, c, a in tools],
        "techniques": [(n, round(c, 1)) for n, c, a in techniques]}, indent=2), encoding="utf-8")
    if tmp: shutil.rmtree(tmp, ignore_errors=True)
    print("done")

if __name__ == "__main__":
    main()
