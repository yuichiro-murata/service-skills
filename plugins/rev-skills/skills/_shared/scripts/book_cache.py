"""Per-workbook result cache for the folder-wide builders: only the books that changed since the last build are read again.

Each builder reads every book independently and merges the results in file order, so a stored result can stand in for a fresh
read. A result is reused only when the book's path, mtime (ns) and size are the same AND the code is the same (a hash of the
builder, the scripts of this folder it imports, and the openpyxl version) AND `extra` (what else the result depends on) is the
same. Results a builder marks as errors are never stored. Stored as .json.gz under ~/.claude/skills/_cache/reference-index/books/;
deleting that folder is safe.
"""
import ast, gzip, hashlib, json, multiprocessing as mp, os, sys, time


def swap(tmp, dst):
    """os.replace, waiting while another session has dst open (Windows refuses to replace an open file)"""
    for i in range(40):
        try: return os.replace(tmp, dst)
        except PermissionError:
            if i == 39: raise
            time.sleep(0.25)


def _code(path, seen):
    """path and every script beside it that it imports, directly or through another"""
    if path in seen: return seen
    with open(path, "rb") as f: seen[path] = f.read()
    for n in ast.walk(ast.parse(seen[path])):
        for m in [n.module] if isinstance(n, ast.ImportFrom) else [x.name for x in n.names] if isinstance(n, ast.Import) else []:
            p = os.path.join(os.path.dirname(path), f"{m}.py")
            if os.path.exists(p): _code(p, seen)
    return seen


def _signature(func, extra):
    import openpyxl
    h = hashlib.sha1(openpyxl.__version__.encode())
    for p, b in sorted(_code(os.path.abspath(sys.modules[func.__module__].__file__), {}).items()): h.update(os.path.basename(p).encode() + b)
    h.update(json.dumps(extra, ensure_ascii=False, sort_keys=True).encode())
    return h.hexdigest()


def cached_map(func, paths, tag, failed, args=(), extra=None, initializer=None, initargs=()):
    """[func(path, *args) for path in paths], in order; failed(result) -> True when it must not be stored"""
    where = os.path.join(os.path.expanduser("~"), ".claude", "skills", "_cache", "reference-index", "books")
    scope = hashlib.sha1(os.path.normcase(os.path.abspath(os.path.commonpath(paths) if len(paths) > 1 else paths[0])).encode()).hexdigest()[:8]
    store = os.path.join(where, f"{tag}_{scope}.json.gz")
    sig = _signature(func, [list(args), extra])
    stamp = {p: [os.stat(p).st_mtime_ns, os.path.getsize(p)] for p in paths}
    try:
        with gzip.open(store, "rt", encoding="utf-8") as f: old = json.load(f)
        old = old["books"] if old.get("signature") == sig else {}
    except (OSError, EOFError, ValueError, KeyError):
        old = {}
    have = {p: old[p][1] for p in paths if p in old and old[p][0] == stamp[p]}
    todo = [p for p in paths if p not in have]
    if todo:
        with mp.Pool(min(8, os.cpu_count() or 4, len(todo)), initializer=initializer, initargs=initargs) as pool:
            have.update(zip(todo, pool.starmap(func, [(p, *args) for p in todo], chunksize=1)))
        os.makedirs(where, exist_ok=True)
        tmp = f"{store}.{os.getpid()}.tmp"
        with gzip.open(tmp, "wt", encoding="utf-8", compresslevel=1) as f:
            json.dump({"signature": sig, "books": {p: [stamp[p], have[p]] for p in paths if not failed(have[p])}}, f, ensure_ascii=False)
        swap(tmp, store)
    return [have[p] for p in paths]
