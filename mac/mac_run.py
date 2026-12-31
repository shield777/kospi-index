# -*- coding: utf-8 -*-
"""
맥 자동 실행기: 경기지표 수집 → 지수 계산 → 웹 올리기

  mac_run.py --auto    launchd 가 부름. 오늘 할 일을 이미 끝냈으면 아무것도 안 함
  mac_run.py --now     지금 바로 한 번 실행
  mac_run.py --check   폴더·수집기·필요한 부품을 찾아 보여 주기만 함 (수집·올리기 안 함)
  mac_run.py --deps    수집기가 쓰는 파이썬 부품 이름만 출력 (설치할 때 사용)

원칙
  - 원드라이브의 경기지표_수집.py 는 고치지 않음. 실행할 때 메모리에서만 윈도우 경로를 맥 경로로 바꿈
  - 0_경기지표.xlsx 는 열지도 쓰지도 않음
  - 수집하는 동안의 파일은 맥 안(수집작업 폴더)에 쓰고, 완성된 파일만 원드라이브로 옮김.
    원드라이브 안에서 파일을 열어 둔 채 계속 쓰면 동기화와 부딪쳐 '시간 초과'로 멈추기 때문 (2026-12-31)
"""
import ast, contextlib, importlib.util, json, os, re, shutil, socket, subprocess, sys, time, types, unicodedata
from datetime import datetime, timedelta

HERE = os.path.dirname(os.path.abspath(__file__))
HOME = os.path.expanduser("~")
CONFIG = os.path.join(HERE, "config.json")
STAMP = os.path.join(HERE, "마지막성공.txt")
LOG = os.path.join(HERE, "실행기록.txt")
WORK = os.path.join(HERE, "수집작업")        # 수집기가 결과·기록을 쓰는 맥 안의 폴더
RUN_HOUR = 19
COLLECTOR = "경기지표_수집.py"
APPLY_MODULE = "경기지표_반영"            # 0_경기지표.xlsx 에 써 넣는 윈도우 전용(엑셀 조작) 부품
AUTO_LOG = "자동실행_로그.txt"            # 수집기가 --auto 일 때 데이터 폴더에 남기는 기록
KEY_ITEMS = ("코스피", "국채3년", "국채10년", "투자자별 순매수")     # 이게 빠지면 예측지수를 새로 계산할 수 없음
FILE_HEAD, FILE_TAIL = "경기지표_자동수집_", ".xlsx"
WIN_ONLY = {"winreg", "_winapi", "winsound", "win32com", "win32api", "win32gui", "win32con", "win32event",
            "pythoncom", "pywintypes", "comtypes"}
PIP_NAME = {"bs4": "beautifulsoup4", "yaml": "pyyaml", "PIL": "pillow", "dateutil": "python-dateutil", "sklearn": "scikit-learn",
            "FinanceDataReader": "finance-datareader", "dotenv": "python-dotenv", "fitz": "pymupdf", "cv2": "opencv-python",
            "OpenSSL": "pyopenssl"}
nfc = lambda s: unicodedata.normalize("NFC", s)


def say(msg):
    line = f"{datetime.now():%Y-%m-%d %H:%M:%S} {msg}"
    print(line, flush=True)
    try:
        with open(LOG, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except OSError:
        pass


def notify(msg):
    if sys.platform == "darwin":
        q = json.dumps(msg, ensure_ascii=False)
        subprocess.run(["/usr/bin/osascript", "-e", f'display notification {q} with title "예측지수 자동 실행"'], capture_output=True)


# ─────────────────────────── 원드라이브에서 폴더·수집기 찾기 ───────────────────────────
def onedrive_roots():
    roots = []
    for base in (os.path.join(HOME, "Library", "CloudStorage"), HOME):
        try:
            names = sorted(os.listdir(base))
        except OSError:
            continue
        for n in names:
            p = os.path.join(base, n)
            if n.startswith("OneDrive") and os.path.isdir(p) and os.path.realpath(p) not in map(os.path.realpath, roots):
                roots.append(p)
    return roots


def discover():
    """(데이터 폴더, 수집기). 이름이 같은 게 여러 개면 가장 최근 것"""
    data, coll = [], []
    for root in onedrive_roots():
        for d, dirs, files in os.walk(root):
            depth = d[len(root):].count(os.sep)
            dirs[:] = [] if depth >= 5 else [x for x in dirs if not x.startswith(".") and x not in ("node_modules", "__pycache__")]
            names = [nfc(f) for f in files]
            got = [n for n in names if n.startswith(FILE_HEAD) and n.endswith(FILE_TAIL)]
            if got:
                data.append((max(got), d))
            for f, n in zip(files, names):
                if n == COLLECTOR:
                    p = os.path.join(d, f)
                    coll.append((os.path.getmtime(p), p))
    return (max(data)[1] if data else None), (max(coll)[1] if coll else None)


def config(refresh=False):
    c = {}
    if not refresh:
        try:
            c = json.load(open(CONFIG, encoding="utf-8"))
        except (OSError, ValueError):
            c = {}
    if not (c.get("data") and os.path.isdir(c["data"]) and c.get("collector") and os.path.exists(c["collector"])):
        data, coll = discover()
        c = {"data": data, "collector": coll}
        if data:
            json.dump(c, open(CONFIG, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return c


# ─────────────────────────── 수집기를 맥에서 실행 ───────────────────────────
def to_mac_path(s, data_dir, root):
    r"""C:\Users\이름\OneDrive\주식\... → 맥의 원드라이브 경로"""
    m = re.match(r"^\s*[A-Za-z]:[\\/]+Users[\\/]+[^\\/]+(?:([\\/]+OneDrive[^\\/]*)?(?=[\\/]|$))", s)
    if not m:
        return s
    rest = [x for x in re.split(r"[\\/]+", s[m.end():]) if x]
    p = os.path.join(root if m.group(1) else HOME, *rest)
    if data_dir and rest and not os.path.exists(p) and nfc(rest[-1]) == nfc(os.path.basename(data_dir)):
        return data_dir                       # 원드라이브 안에서 폴더 위치도 바뀐 경우
    return p


class Adapt(ast.NodeTransformer):
    def __init__(self, data_dir, root):
        self.a = (data_dir, root)

    def visit_Constant(self, n):
        if isinstance(n.value, str):
            v = to_mac_path(n.value, *self.a)
            if v != n.value:
                return ast.copy_location(ast.Constant(v), n)
        return n

    def visit_Assign(self, n):
        self.generic_visit(n)
        if any(isinstance(t, ast.Name) and t.id == "OUT_DIR" for t in n.targets):     # 결과 저장 폴더 → 맥 안의 작업 폴더
            n.value = ast.copy_location(ast.Constant(WORK), n.value)
        return n

    def visit_FunctionDef(self, n):
        self.generic_visit(n)
        # run_spread_index: 지수 계산은 이 실행기가 맥용 파일로 따로 부름 → 두 번 돌지 않게
        # due_reason: 오늘 몫을 했는지는 이 실행기가 판단 → 실패 뒤 1시간 안에 다시 시도해도 건너뛰지 않게
        if n.name in ("run_spread_index", "due_reason"):
            n.body = [ast.copy_location(ast.Return(ast.copy_location(ast.Constant(None), n)), n)]
        return n


def root_of(path):
    for r in onedrive_roots():
        if path and nfc(path).startswith(nfc(r) + os.sep):
            return r
    return (onedrive_roots() or [os.path.join(HOME, "OneDrive")])[0]


def parse_collector(path):
    return ast.parse(open(path, encoding="utf-8-sig").read(), filename=path)


def applies_to_base(tree):
    """수집기 설정 APPLY_TO_BASE (0_경기지표.xlsx 자동 반영) 가 켜져 있는가"""
    return any(isinstance(n, ast.Assign) and isinstance(n.value, ast.Constant) and n.value.value is True
               and any(isinstance(t, ast.Name) and t.id == "APPLY_TO_BASE" for t in n.targets) for n in tree.body)


def msvcrt_for_mac():
    """윈도우의 파일 잠금(msvcrt.locking)을 맥의 같은 기능으로. 프로그램이 끝나면 잠금이 풀리는 것도 같음"""
    import fcntl
    m = types.ModuleType("msvcrt")
    m.LK_UNLCK, m.LK_LOCK, m.LK_NBLCK, m.LK_RLCK, m.LK_NBRLCK = 0, 1, 2, 3, 4

    def locking(fd, mode, nbytes):
        if mode == m.LK_UNLCK:
            fcntl.flock(fd, fcntl.LOCK_UN)
            return
        for k in range(1 if mode in (m.LK_NBLCK, m.LK_NBRLCK) else 10):       # 윈도우처럼: 기다리는 잠금은 1초 간격 10번
            if k:
                time.sleep(1)
            try:
                fcntl.flock(fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
                return
            except OSError as e:
                err = e
        raise err

    m.locking = locking
    return m


def apply_module_for_mac():
    """경기지표_반영.py 대신: 자동 반영이 꺼져 있을 때 수집기가 쓰는 두 기능(중복 실행 방지, 오래된 수집 파일 정리)만"""
    import fcntl
    m = types.ModuleType(APPLY_MODULE)

    @contextlib.contextmanager
    def run_lock(out_dir):
        with open(os.path.join(HERE, "수집중.lock"), "a+") as fh:
            try:
                fcntl.flock(fh, fcntl.LOCK_EX | fcntl.LOCK_NB)
            except OSError:
                yield False
                return
            yield True

    m.run_lock, m.cleanup_collected = run_lock, cleanup_collected
    return m


def run_collector_here(path, data_dir):
    """(하위 프로세스) 수집기를 경로와 윈도우 전용 부품만 바꿔서 그대로 실행"""
    root = root_of(path)
    tree = parse_collector(path)
    os.environ.setdefault("LOCALAPPDATA", os.path.join(HOME, "Library", "Application Support"))
    if os.name != "nt":
        sys.modules["msvcrt"] = msvcrt_for_mac()
        if not applies_to_base(tree):
            sys.modules[APPLY_MODULE] = apply_module_for_mac()
    os.environ.setdefault("OneDrive", root)
    os.environ.setdefault("USERPROFILE", HOME)
    try:
        import certifi
        os.environ.setdefault("SSL_CERT_FILE", certifi.where())
    except ImportError:
        pass
    folder = os.path.dirname(path)
    os.chdir(folder)
    sys.path[0] = folder
    sys.argv = [path, "--auto"]               # 자동 모드: 0_경기지표.xlsx 를 열지 않음
    sys.dont_write_bytecode = True
    code = compile(ast.fix_missing_locations(Adapt(data_dir, root).visit(tree)), path, "exec")
    main = types.ModuleType("__main__")       # 새 공간에서 실행 → 수집기가 만든 이름이 이 실행기의 이름을 덮어쓰지 않게
    main.__file__ = path
    keep, sys.modules["__main__"] = sys.modules["__main__"], main
    exec(code, main.__dict__)


def inspect_collector(path):
    """수집기가 쓰는 부품 / 윈도우 전용 코드 / 환경변수"""
    tree, mods, win, envs = parse_collector(path), set(), [], set()
    # if os.name == "nt": 안쪽은 맥에서 실행되지 않으므로 경고하지 않음
    nt = {x.lineno for n in ast.walk(tree) if isinstance(n, ast.If) and ast.unparse(n.test) == "os.name == 'nt'"
          for b in n.body for x in ast.walk(b) if hasattr(x, "lineno")}
    for n in ast.walk(tree):
        names = [a.name for a in n.names] if isinstance(n, ast.Import) else [n.module] if isinstance(n, ast.ImportFrom) and n.module and not n.level else []
        for x in names:
            top = x.split(".")[0]
            if top in WIN_ONLY:
                win.append(f"{n.lineno}번째 줄: {top}")
            else:
                mods.add(top)
        if isinstance(n, ast.Attribute) and n.lineno not in nt and n.attr in ("windll", "startfile", "WinDLL", "STARTUPINFO"):
            win.append(f"{n.lineno}번째 줄: {n.attr}")
        key = None
        if isinstance(n, ast.Subscript) and isinstance(n.value, ast.Attribute) and n.value.attr == "environ":
            key = n.slice
        elif isinstance(n, ast.Call) and isinstance(n.func, ast.Attribute) and n.args and (
                n.func.attr == "getenv" or (n.func.attr == "get" and isinstance(n.func.value, ast.Attribute) and n.func.value.attr == "environ")):
            key = n.args[0]
        if isinstance(key, ast.Constant) and isinstance(key.value, str):
            envs.add(key.value)
    folder = os.path.dirname(path)
    third = sorted(m for m in mods if m not in sys.stdlib_module_names and m not in ("msvcrt", APPLY_MODULE) and not os.path.exists(os.path.join(folder, m + ".py"))
                   and not os.path.isdir(os.path.join(folder, m)))
    known = {"OneDrive", "USERPROFILE", "PATH", "HOME", "SPREAD_DATA_DIR", "SPREAD_REPO_DIR", "LOCALAPPDATA", "KRX_ID", "KRX_PW"}
    return third, win, sorted(e for e in envs - known if e not in os.environ)


# ─────────────────────────── 실행 순서 ───────────────────────────
def due_time(now):
    t = now.replace(hour=RUN_HOUR, minute=0, second=0, microsecond=0)
    return t if now >= t else t - timedelta(days=1)


def last_success():
    try:
        return datetime.fromisoformat(open(STAMP, encoding="utf-8").read().strip())
    except (OSError, ValueError):
        return datetime.min


def wait_network(limit=180):
    end = time.time() + limit
    while True:
        try:
            socket.create_connection(("github.com", 443), timeout=5).close()
            return True
        except OSError:
            if time.time() > end:
                return False
            time.sleep(5)


def child(args, env=None, timeout=2400):
    """하위 프로그램 실행. 출력은 기록 파일에도 남김"""
    try:
        r = subprocess.run(args, env=dict(os.environ, PYTHONUTF8="1", PYTHONWARNINGS="ignore", **(env or {})), stdin=subprocess.DEVNULL,
                           stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=timeout)
        code, out = r.returncode, r.stdout.decode("utf-8", "replace")
    except subprocess.TimeoutExpired as e:
        code, out = -9, (e.stdout or b"").decode("utf-8", "replace") + "\n시간 초과로 중단"
    for line in out.strip().splitlines()[-60:]:
        say("    " + line)
    return code, out


def fresh_file(since):
    """이번 수집으로 작업 폴더에 생긴 파일 (없으면 None)"""
    got = [(os.path.getmtime(p), p) for p in (os.path.join(WORK, f) for f in os.listdir(WORK))
           if re.fullmatch(FILE_HEAD + r"\d{8}\.xlsx", nfc(os.path.basename(p)))]
    t, p = max(got, default=(0, None))
    return p if t >= since - 5 else None


def deliver(src, data_dir, waits=(5, 15, 30, 60)):
    """완성된 파일을 원드라이브로. 임시 이름으로 다 쓴 뒤 한 번에 바꾸므로, 실패해도 원래 파일은 그대로 남음"""
    name = nfc(os.path.basename(src))
    dst = next((os.path.join(data_dir, f) for f in os.listdir(data_dir) if nfc(f) == name), os.path.join(data_dir, name))
    tmp = os.path.join(data_dir, ".tmp_" + name)
    for wait in (*waits, None):
        try:
            shutil.copyfile(src, tmp)
            os.replace(tmp, dst)
            return None
        except OSError as e:                  # 동기화가 파일을 잡고 있으면 잠시 뒤 다시
            with contextlib.suppress(OSError):
                os.remove(tmp)
            if isinstance(e, PermissionError) and wait is None:
                raise
            if wait is None:
                return f"수집은 됐지만 원드라이브에 저장하지 못했습니다 ({type(e).__name__}: {e.strerror})"
            say(f"    원드라이브 저장 실패({e.strerror}) → {wait}초 뒤 다시 시도")
            time.sleep(wait)


def keep_count(path):
    """수집기 설정 KEEP_COLLECTED (원드라이브에 남길 수집 파일 개수)"""
    for n in parse_collector(path).body:
        if isinstance(n, ast.Assign) and isinstance(n.value, ast.Constant) and isinstance(n.value.value, int) \
                and any(isinstance(t, ast.Name) and t.id == "KEEP_COLLECTED" for t in n.targets):
            return n.value.value
    return 14


def cleanup_collected(folder, keep):
    got = sorted((nfc(f), f) for f in os.listdir(folder) if re.fullmatch(FILE_HEAD + r"\d{8}\.xlsx", nfc(f)))
    old = [f for _, f in got[:-keep]] if keep > 0 else []
    for f in old:
        os.remove(os.path.join(folder, f))
    return [nfc(f) for f in old]


def collector_log(since):
    p = os.path.join(WORK, AUTO_LOG)
    try:
        return open(p, encoding="utf-8", errors="replace").read() if os.path.getmtime(p) >= since - 5 else ""
    except OSError:
        return ""


def job():
    if sys.platform == "darwin":
        subprocess.Popen(["/usr/bin/caffeinate", "-is", "-w", str(os.getpid())], stdin=subprocess.DEVNULL,
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    if not wait_network():
        return "인터넷 연결이 없습니다"
    c = config()
    data, coll = c.get("data"), c.get("collector")
    if not data:
        return "원드라이브에서 수집 파일(경기지표_자동수집_*.xlsx)이 있는 폴더를 찾지 못했습니다. 원드라이브 앱이 켜져 있고 동기화가 끝났는지 확인하세요"
    os.listdir(data)                          # 권한이 없으면 여기서 PermissionError
    problem = None
    if not coll:
        problem = f"원드라이브에서 {COLLECTOR} 를 찾지 못했습니다"
    else:
        os.makedirs(WORK, exist_ok=True)
        t0 = time.time()
        say(f"수집 시작: {coll}")
        code, _ = child([sys.executable, os.path.abspath(__file__), "--collector", coll, data])
        if code != 0:
            problem = f"수집 실패 (코드 {code})"
        text, made = collector_log(t0), fresh_file(t0)
        failed = [x.strip()[1:].strip() for x in text.splitlines() if x.strip().startswith("✘")]
        if text and (problem or failed or not made):
            for line in text.strip().splitlines()[-60:]:
                say("    " + line)
        key = [k for k in KEY_ITEMS if any(re.match(re.escape(k) + r"\s*(\(|\d+개)", f) for f in failed)]    # "코스피 PER/PBR" 는 "코스피" 가 아님
        if not problem and not made:
            problem = "수집이 중간에 멈춰 새 파일이 생기지 않았습니다"
        if not problem:
            problem = deliver(made, data)
            if not problem:
                try:
                    os.remove(made)           # 원드라이브에 넣었으니 맥 안의 사본은 치움
                    cleanup_collected(data, keep_count(coll))
                except OSError as e:
                    say(f"    오래된 수집 파일 정리는 다음에 다시 ({e.strerror})")
        if not problem and key:
            problem = "핵심 항목을 받지 못했습니다: " + ", ".join(key)
        say("수집: " + (problem or "성공" + (f" (받지 못한 항목 {len(failed)}개는 이전 값 사용)" if failed else "")))
    # 수집이 실패해도 폴더에 이미 있는 파일로 지수는 계산 (이전에 못 올린 숫자가 있으면 올라감)
    say("지수 계산 시작")
    code, out = child([sys.executable, os.path.join(HERE, "spread_index.py")], {"SPREAD_DATA_DIR": data}, 900)
    web = [x.strip() for x in out.splitlines() if x.strip().startswith("웹:")]
    if code != 0:
        problem = problem or "지수 계산 실패"
    elif not web or not ("숫자 올림" in web[-1] or "숫자 같음" in web[-1]):
        problem = problem or (web[-1] if web else "웹 올리기 결과를 알 수 없음")
    return problem


def run(auto):
    now = datetime.now()
    if auto and last_success() >= due_time(now):
        return 0
    say("━━━━ 실행 시작 " + ("(자동)" if auto else "(수동)"))
    try:
        problem = job()
    except PermissionError as e:
        problem = (f"원드라이브 폴더를 읽을 권한이 없습니다 ({e.filename}). 시스템 설정 → 개인정보 보호 및 보안 → 전체 디스크 접근 권한에 "
                   f"{os.path.realpath(sys.executable)} 를 추가하세요")
    except Exception as e:
        problem = f"{type(e).__name__}: {e}"
    if problem:
        say("결과: 실패 - " + problem)
        notify(problem[:150])
        return 1
    with open(STAMP, "w", encoding="utf-8") as f:
        f.write(now.isoformat(timespec="seconds"))
    say("결과: 성공")
    return 0


def check():
    c, ok = config(refresh=True), True
    print("원드라이브     :", ", ".join(onedrive_roots()) or "없음 (원드라이브 앱을 설치하고 로그인하세요)")
    print("데이터 폴더    :", c.get("data") or "찾지 못함")
    print("수집 프로그램  :", c.get("collector") or "찾지 못함")
    ok = bool(c.get("data") and c.get("collector"))
    if c.get("collector"):
        try:
            third, win, envs = inspect_collector(c["collector"])
        except SyntaxError as e:
            print("⚠ 수집 프로그램을 읽을 수 없음:", e)
            return 1
        miss = [m for m in third if importlib.util.find_spec(m) is None]
        print("필요한 부품    :", ", ".join(third) or "없음", "→ 모두 설치됨" if not miss else f"→ ⚠ 없는 것: {', '.join(miss)}")
        if applies_to_base(parse_collector(c["collector"])):
            print("⚠ APPLY_TO_BASE 가 켜져 있음: 0_경기지표.xlsx 자동 반영은 윈도우 엑셀 전용이라 맥에서는 되지 않습니다")
        if win:
            print("⚠ 윈도우 전용 코드(맥에서 멈출 수 있음):", " / ".join(win))
        if envs:
            print("⚠ 윈도우 환경변수에 있던 값(맥에 없을 수 있음):", ", ".join(envs))
        for f, what in (("ecos_key.txt", "한국은행 인증키"), ("krx_login.txt", "KRX 로그인")):
            if f in open(c["collector"], encoding="utf-8-sig").read():
                have = os.path.exists(os.path.join(os.path.dirname(c["collector"]), f))
                print(f"{what:<10}:", f"{f} 있음" if have else f"⚠ 수집 프로그램 폴더에 {f} 가 없음")
        ok = ok and not miss
    return 0 if ok else 1


if __name__ == "__main__":
    a = sys.argv[1:]
    if a[:1] == ["--collector"]:
        run_collector_here(a[1], a[2])
    elif a[:1] == ["--deps"]:
        p = config(refresh=True).get("collector")
        print("\n".join(PIP_NAME.get(m, m) for m in inspect_collector(p)[0]) if p else "")
    elif a[:1] == ["--check"]:
        sys.exit(check())
    else:
        sys.exit(run("--auto" in a))
