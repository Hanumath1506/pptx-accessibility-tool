"""
Makes accessible copies of PowerPoint decks. The original files are never changed.

  python accessible.py "folder, .zip or .pptx"                     fix everything code can fix
  python accessible.py "folder" --ai                               also draft alt text with Gemini (free)
  python accessible.py "folder" --apply                            put the approved answers in the decks

Results go in a new folder next to the input: ACC_ copies, review.html and report.html.
"""
import argparse, getpass, hashlib, io, json, os, sys, zipfile
from pathlib import Path, PurePosixPath

try:
    from pptx import Presentation
    import gemini, pages
    from fixes import Deck
except ImportError as e:
    sys.exit(f"Missing a library ({e.name}). Run: python -m pip install -r requirements.txt")

HERE = Path(__file__).resolve().parent
LIBRARY, KEY_FILE = HERE / "alt_text_library.json", HERE / "gemini_key.txt"
MAX_MB = 1000
DOWNLOADS = Path(os.environ.get("ACC_DOWNLOADS") or Path.home() / "Downloads")


def write_safely(path, data):
    """Write to a temporary file first, so a crash never leaves a half-written file."""
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def save_json(path, obj):
    write_safely(path, json.dumps(obj, indent=1, ensure_ascii=False).encode("utf-8"))


def load_json(path):
    return json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}


def find_files(src, out):
    """Yields (relative path, read function, reason to skip)."""
    def check(rel):
        name, ext = rel.name, rel.suffix.lower()
        if name.startswith(("~$", ".")) or "__MACOSX" in rel.parts:
            return "ignore"
        if name.upper().startswith("ACC_"):
            return "already an ACC_ file"
        if ext in (".ppt", ".pps", ".pptm", ".ppsx", ".potx"):
            return "save it as .pptx in PowerPoint first"
        return "" if ext == ".pptx" else "not a PowerPoint file"
    if src.is_dir():
        for f in sorted(src.rglob("*")):
            if f.is_file() and out not in f.parents:
                rel = PurePosixPath(f.relative_to(src).as_posix())
                yield rel, f.read_bytes, check(rel)
    elif src.suffix.lower() == ".zip":
        z = zipfile.ZipFile(src)
        for i in z.infolist():
            rel = PurePosixPath(i.filename.replace("\\", "/"))
            if i.is_dir():
                continue
            why = check(rel)
            if rel.is_absolute() or ".." in rel.parts or ":" in i.filename:
                why = "unsafe path in the zip"
            elif not why and i.file_size > MAX_MB * 1e6:
                why = f"larger than {MAX_MB} MB"
            yield rel, (lambda i=i: z.read(i)), why
    else:
        rel = PurePosixPath(src.name)
        yield rel, src.read_bytes, check(rel)


def find_answers(review_id):
    """Newest saved answers that came from this folder's review page, whatever number the browser added to the name."""
    files = sorted(DOWNLOADS.glob("alt_text_answers*.json"), key=lambda f: f.stat().st_mtime, reverse=True)
    for f in files:
        try:
            if json.loads(f.read_text(encoding="utf-8")).get("review") == review_id:
                return f
        except (ValueError, OSError, AttributeError):
            continue
    return None


def get_key():
    key = os.environ.get("GEMINI_API_KEY") or (KEY_FILE.read_text().strip() if KEY_FILE.exists() else "")
    if key:
        return key
    if not sys.stdin or not sys.stdin.isatty():
        sys.exit("No Gemini key found. Set GEMINI_API_KEY or run this in a normal terminal window.")
    print("\nYou need a free Gemini key: https://aistudio.google.com/api-keys")
    print("Don't turn on billing for it. Without billing it stays free.")
    key = getpass.getpass("Paste the key here (it stays invisible), then press Enter: ").strip()
    if not key:
        sys.exit("No key entered.")
    KEY_FILE.write_text(key)
    print(f"Saved in {KEY_FILE.name}, which git ignores. Don't share that file.")
    return key


def confirm_sending(n, yes):
    print(f"\n{n} picture(s) and their slide text will be sent to Google Gemini.")
    print("On the free tier, Google may use them to improve its products and people may read them.")
    print("Don't send slides with student names, grades or anything private.")
    if yes:
        return True
    try:
        ok = input("Is the owner of the slides OK with this? Type yes to send: ").strip().lower() in ("yes", "y")
    except EOFError:
        ok = False
    if not ok:
        print("\nNothing was sent. (Add --yes to skip this question.)")
    return ok


def process(files, library):
    decks, skipped = [], []
    for rel, read, why in files:
        if why:
            if why != "ignore":
                skipped.append((str(rel), why))
            continue
        try:
            data = read()
            prs = Presentation(io.BytesIO(data))
            d = Deck(prs, str(rel), hashlib.sha256(data).hexdigest()[:16], library)
            d.run()
            buf = io.BytesIO()
            prs.save(buf)
            Presentation(io.BytesIO(buf.getvalue()))        # make sure the result opens again
            decks.append(dict(name=str(rel), rel=rel, data=buf.getvalue(), slides=len(prs.slides),
                              fixed=d.fixed, todo=d.todo, items=d.items))
            print(f"  {rel}: {len(d.fixed)} fixes, {len(d.todo) + len(d.items)} things need a person")
        except Exception as e:                              # one bad file must not stop the rest
            skipped.append((str(rel), f"could not be processed, so no ACC_ copy was made ({type(e).__name__}: {e})"))
            print(f"  {rel}: PROBLEM, skipped ({type(e).__name__}: {e})")
    return decks, skipped


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("path", nargs="?")
    ap.add_argument("--ai", action="store_true", help="draft alt text with Gemini's free tier")
    ap.add_argument("--apply", metavar="FILE", nargs="?", const="auto",
                    help="use the answers saved from review.html (finds the newest ones for this folder in Downloads, or give a file)")
    ap.add_argument("--yes", action="store_true", help="confirm that pictures may be sent to Google")
    ap.add_argument("--overwrite", action="store_true", help="replace ACC_ files even if someone edited them")
    a = ap.parse_args()
    if not a.path:
        try:
            a.path = input("Drag a folder, .zip or .pptx here and press Enter: ").strip().strip("'\"& ")
        except EOFError:
            a.path = ""
        if not a.path:
            ap.error("give a folder, .zip or .pptx")
    src = Path(a.path).expanduser().resolve()
    if not src.exists():
        sys.exit(f"Can't find {src}")
    out = src.parent / ("ACC_" + (src.name if src.is_dir() else src.stem))

    library = load_json(LIBRARY)
    state_file = out / ".acc_state.json"
    state, edited = load_json(state_file), []
    state.setdefault("review id", os.urandom(6).hex())      # a new results folder starts with a clean review page
    if a.apply:
        file = find_answers(state["review id"]) if a.apply == "auto" else Path(a.apply).expanduser()
        if not file or not file.exists():
            sys.exit(f"Can't find saved answers for {src.name}. Press Save answers in its review.html first. "
                     f"If your browser saves somewhere other than {DOWNLOADS}, put the file's path after --apply.")
        print(f"Using {file}")
        got = json.loads(file.read_text(encoding="utf-8"))
        n = 0
        for k, v in (got.get("answers") or {}).items():
            alt, dec = str(v.get("alt", "")).strip()[:2000], v.get("decorative") is True
            if k.startswith(("pic:", "obj:", "title:")) and (alt or dec):
                library[k] = dict(alt=alt, decorative=dec, status="approved", bulk=v.get("bulk") is True)
                n += 1
        save_json(LIBRARY, library)
        print(f"Loaded {n} approved answers.")
        if not n:
            sys.exit("That file has no approved answers. In review.html, tick Approve under each item, then press Save answers again.")

    print(f"Working on {src.name}")
    files = list(find_files(src, out))
    decks, skipped = process(files, library)
    if not decks:
        for n, w in skipped:
            print(f"  Skipped {n}: {w}")
        sys.exit("No PowerPoint (.pptx) files were processed.")

    groups = {}
    for d in decks:
        for it in d["items"]:
            groups.setdefault(it["key"], []).append(it)
    problem = ""
    if a.ai:
        todo = {k: v[0] for k, v in groups.items() if v[0]["ai"] and k not in library}
        if todo:
            key = get_key()
            if confirm_sending(len(todo), a.yes):
                def save(k, r):
                    library[k] = dict(r, status="draft")
                    save_json(LIBRARY, library)
                problem = gemini.draft(todo, key, save)
                if problem:
                    print("  " + problem)

    for d in decks:
        target = out / Path(*d["rel"].parent.parts) / ("ACC_" + d["rel"].name)
        k = target.relative_to(out).as_posix()
        if target.exists() and not a.overwrite and hashlib.sha256(target.read_bytes()).hexdigest() != state.get(k):
            edited.append(k)
            continue
        try:
            write_safely(target, d["data"])
            state[k] = hashlib.sha256(d["data"]).hexdigest()
        except PermissionError:
            edited.append(k + " (open in PowerPoint? close it and run again)")
    out.mkdir(exist_ok=True)
    save_json(state_file, state)
    for k in edited:
        skipped.append((k, "NOT updated, because someone changed it or it's open. Use --overwrite to replace it"))
        print(f"  NOT updated: {k}. Someone changed it or it's open. Use --overwrite to replace it.")

    review = out / "review.html"
    if groups:
        cmd = f'python accessible.py "{src}" --apply'
        pages.review(review, groups, library, state["review id"], cmd)
    elif review.exists():
        review.unlink()
    pages.report(out / "report.html", decks, skipped, problem)
    print(f"\nDone. Results are in {out}")
    print(f"  report.html: what was fixed and what still needs a person")
    if groups:
        print(f"  review.html: {len(groups)} descriptions or titles to approve")
    return 2 if edited or problem or any("could not be processed" in w for _, w in skipped) else 0


if __name__ == "__main__":
    for s in (sys.stdout, sys.stderr):
        s.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
