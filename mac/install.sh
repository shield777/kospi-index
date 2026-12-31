#!/bin/bash
# 예측지수 맥 설치 / 업데이트 (여러 번 실행해도 됨)
#   /bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/shield777/kospi-index/tpl/mac/install.sh)"
# 하는 일: ~/kospi-auto 에 실행기·파이썬 설치, ~/kospi-index 에 웹 저장소 받기, GitHub 로그인, 매일 19:00 자동 실행 등록
# 원드라이브 안의 파일은 고치지 않음. 비밀번호·토큰을 파일에 적지 않음(GitHub 로그인은 맥 키체인에 보관)
set -u
USER_GH="shield777"; REPO_NAME="kospi-index"
SRC="${KOSPI_SRC:-https://raw.githubusercontent.com/$USER_GH/$REPO_NAME/tpl}"
APP="$HOME/kospi-auto"; REPO="$HOME/kospi-index"; BIN="$APP/bin"; PY="$APP/venv/bin/python"
LABEL="com.shield777.kospi-index"; PLIST="$HOME/Library/LaunchAgents/$LABEL.plist"
GH_FALLBACK="2.83.0"

step() { printf '\n\033[1m[%s] %s\033[0m\n' "$1" "$2"; }
die()  { printf '\n\033[31m멈춤: %s\033[0m\n' "$1"; exit 1; }

[ "$(uname -s)" = "Darwin" ] || die "이 설치는 맥 전용입니다"
mkdir -p "$APP" "$BIN" "$HOME/Library/LaunchAgents"

echo "설치 프로그램 버전 4 (2026-12-31)"
step 1/6 "git 확인"
if ! xcode-select -p >/dev/null 2>&1; then
  xcode-select --install >/dev/null 2>&1
  die "애플 개발 도구(git)가 필요합니다. 방금 뜬 창에서 '설치'를 누르고, 끝나면 같은 명령을 한 번 더 실행하세요"
fi
git --version || die "git 을 실행할 수 없습니다"

step 2/6 "프로그램 받기"
for f in spread_index.py spread_index_tpl.html mac/mac_run.py; do
  n="$(basename "$f")"
  curl -fsSL "$SRC/$f" -o "$APP/.new_$n" || die "$n 을 받지 못했습니다. 인터넷 연결을 확인하세요"
  mv -f "$APP/.new_$n" "$APP/$n"
done
echo "저장 위치: $APP"

step 3/6 "파이썬 준비 (처음에는 몇 분 걸립니다)"
export UV_PYTHON_INSTALL_DIR="$APP/python"
if [ ! -x "$BIN/uv" ]; then
  curl -fsSL https://github.com/astral-sh/uv/releases/latest/download/uv-installer.sh -o "$APP/.uv.sh" || die "파이썬 설치 도구를 받지 못했습니다"
  UV_UNMANAGED_INSTALL="$BIN" sh "$APP/.uv.sh" >/dev/null 2>&1; rm -f "$APP/.uv.sh"
  [ -x "$BIN/uv" ] || die "파이썬 설치 도구를 설치하지 못했습니다"
fi
[ -x "$PY" ] || "$BIN/uv" venv -q --managed-python --python 3.12 "$APP/venv" || die "파이썬을 설치하지 못했습니다"
pipi() { "$BIN/uv" pip install -q --python "$PY" "$@"; }
pipi "pandas<4" openpyxl xlsxwriter requests certifi lxml html5lib beautifulsoup4 || die "파이썬 부품을 설치하지 못했습니다"

echo "원드라이브에서 데이터 폴더와 수집 프로그램을 찾는 중입니다."
echo "맥이 'OneDrive의 파일에 접근'을 물으면 [허용]을 누르세요."
"$PY" "$APP/mac_run.py" --deps > "$APP/.deps" 2>"$APP/.deps_err" || cat "$APP/.deps_err"
while read -r m; do
  [ -n "$m" ] && { pipi "$m" || echo "⚠ $m 설치 실패"; }
  [ "$m" = "playwright" ] && "$PY" -m playwright install chromium
done < "$APP/.deps"
rm -f "$APP/.deps" "$APP/.deps_err"
"$PY" "$APP/mac_run.py" --check
CHECK=$?
[ $CHECK -eq 0 ] || echo "⚠ 위에 '찾지 못함'이나 ⚠ 표시가 있습니다. 나머지 설치는 계속합니다."

step 4/6 "GitHub 로그인"
GH="$(command -v gh || true)"; [ -n "$GH" ] || GH="$BIN/gh"
if [ ! -x "$GH" ]; then
  case "$(uname -m)" in arm64) A=arm64;; *) A=amd64;; esac
  V="$(curl -fsSL -o /dev/null -w '%{url_effective}' https://github.com/cli/cli/releases/latest | sed -n 's#.*/tag/v\([0-9.]*\)$#\1#p')"
  [ -n "$V" ] || V="$GH_FALLBACK"
  T="$(mktemp -d)"; Z="gh_${V}_macOS_${A}.zip"; U="https://github.com/cli/cli/releases/download/v$V"
  curl -fsSL "$U/$Z" -o "$T/$Z" && curl -fsSL "$U/gh_${V}_checksums.txt" -o "$T/sums" || die "GitHub 로그인 도구를 받지 못했습니다"
  (cd "$T" && grep " $Z\$" sums | shasum -a 256 -c - >/dev/null) || die "GitHub 로그인 도구 파일이 손상되었습니다. 다시 실행하세요"
  unzip -q "$T/$Z" -d "$T" && cp "$T/gh_${V}_macOS_${A}/bin/gh" "$GH" && chmod +x "$GH"; rm -rf "$T"
fi
if ! "$GH" auth status --hostname github.com >/dev/null 2>&1; then
  echo "화면에 나오는 8자리 코드를 복사하고 Enter 를 누르면 브라우저가 열립니다. $USER_GH 계정으로 로그인해 코드를 붙여 넣으세요."
  "$GH" auth login --hostname github.com --git-protocol https --web --skip-ssh-key || die "GitHub 로그인이 끝나지 않았습니다. 같은 명령을 다시 실행하세요"
fi

step 5/6 "웹 저장소 연결"
if [ ! -d "$REPO/.git" ]; then
  [ -e "$REPO" ] && [ -n "$(ls -A "$REPO" 2>/dev/null)" ] && die "$REPO 폴더에 다른 파일이 있습니다. 폴더 이름을 바꾼 뒤 다시 실행하세요"
  git clone -q --branch main "https://github.com/$USER_GH/$REPO_NAME.git" "$REPO" || die "저장소를 받지 못했습니다"
fi
git -C "$REPO" config user.name "$USER_GH"
git -C "$REPO" config user.email "$USER_GH@users.noreply.github.com"
# 이 저장소에서만 방금 로그인한 계정을 쓰게 함 (다른 저장소 설정은 그대로)
git -C "$REPO" config --unset-all credential.https://github.com.helper 2>/dev/null
git -C "$REPO" config --add credential.https://github.com.helper ""
git -C "$REPO" config --add credential.https://github.com.helper "!'$GH' auth git-credential"
GIT_TERMINAL_PROMPT=0 git -C "$REPO" push -q --dry-run origin HEAD:main 2>"$APP/.push" \
  || { cat "$APP/.push"; grep -q "fetch first\|non-fast-forward\|rejected" "$APP/.push" || die "올리기 권한이 없습니다. $USER_GH 계정으로 로그인했는지 확인하세요"; }
rm -f "$APP/.push"; echo "올리기 권한 확인됨"

step 6/6 "매일 19:00 자동 실행 등록"
LA="$HOME/Library/LaunchAgents"; NEW="$APP/자동실행설정.plist"
cat > "$NEW" <<PL
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0"><dict>
  <key>Label</key><string>$LABEL</string>
  <key>ProgramArguments</key><array><string>$PY</string><string>$APP/mac_run.py</string><string>--auto</string></array>
  <key>EnvironmentVariables</key><dict>
    <key>PYTHONUTF8</key><string>1</string>
    <key>LANG</key><string>ko_KR.UTF-8</string>
    <key>PATH</key><string>/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin:/usr/sbin:/sbin</string>
  </dict>
  <key>StartCalendarInterval</key><array>
    <dict><key>Hour</key><integer>19</integer><key>Minute</key><integer>0</integer></dict>
    <dict><key>Hour</key><integer>19</integer><key>Minute</key><integer>40</integer></dict>
    <dict><key>Hour</key><integer>20</integer><key>Minute</key><integer>40</integer></dict>
  </array>
  <key>RunAtLoad</key><true/>
  <key>MaterializeDatalessFiles</key><true/>
  <key>StandardOutPath</key><string>/dev/null</string>
  <key>StandardErrorPath</key><string>$APP/오류.txt</string>
</dict></plist>
PL
plutil -lint "$NEW" >/dev/null || die "자동 실행 설정 파일이 잘못되었습니다"
if ! cp "$NEW" "$PLIST" 2>/dev/null; then
  # 다른 프로그램이 관리자 권한으로 만들어 두면 본인 폴더인데도 쓸 수 없음 → 이 폴더만(안쪽 파일은 그대로) 본인 것으로 바꿈
  echo "자동 실행 등록 폴더에 쓰기 권한이 없어 고칩니다. 맥 암호를 입력하세요(입력해도 화면에 보이지 않습니다)."
  ls -ldeO "$LA"
  sudo chflags nouchg "$LA"; sudo chown "$(id -un)" "$LA"; sudo chmod u+rwx "$LA"
  if ! cp "$NEW" "$PLIST" 2>/dev/null; then
    echo "폴더 권한이 그대로라 관리자 권한으로 직접 등록합니다"
    sudo cp "$NEW" "$PLIST" && sudo chown "$(id -un)" "$PLIST" && sudo chmod 644 "$PLIST"
  fi
fi
if ! cmp -s "$NEW" "$PLIST"; then
  echo "── 원인 확인용 ──"; id -un; ls -ldeO "$HOME/Library" "$LA"; ls -leO "$LA"
  die "자동 실행 설정을 등록 폴더에 넣지 못했습니다. 이 화면을 캡처해서 클로드에게 보내 주세요"
fi
echo "자동 실행 설정을 등록 폴더에 넣었습니다"
for c in 지금실행:--now 점검:--check; do
  printf '#!/bin/bash\n"%s" "%s" %s\necho; echo "창을 닫아도 됩니다."\n' "$PY" "$APP/mac_run.py" "${c#*:}" > "$APP/${c%%:*}.command"
  chmod +x "$APP/${c%%:*}.command"
done

if pmset -g sched 2>/dev/null | grep -qi "repeat"; then
  echo "이미 등록된 맥 예약이 있어 깨우기 설정은 건드리지 않았습니다:"; pmset -g sched
else
  printf '맥이 잠자고 있어도 매일 18:58에 깨우도록 할까요? 맥 암호가 필요합니다. [Y/n] '
  read -r ans
  case "$ans" in [nN]*) echo "건너뜀. 잠자는 동안 놓친 실행은 맥을 켤 때 이어서 합니다.";;
    *) sudo pmset repeat wakeorpoweron MTWRFSU 18:58:00 && echo "매일 18:58 깨우기 등록됨" || echo "⚠ 깨우기 등록 실패. 놓친 실행은 맥을 켤 때 이어서 합니다.";;
  esac
fi

echo; echo "자동 실행과 똑같은 방식으로 지금 한 번 돌려 봅니다. 접근 허용을 물으면 [허용]을 누르세요. (몇 분 걸릴 수 있음)"
D="gui/$(id -u)"
launchctl bootout "$D/$LABEL" >/dev/null 2>&1
rm -f "$APP/마지막성공.txt"; touch "$APP/실행기록.txt"
N="$(wc -l < "$APP/실행기록.txt" | tr -d ' ')"
OK=1; for _ in 1 2 3 4 5; do launchctl bootstrap "$D" "$PLIST" 2>/dev/null && { OK=0; break; }; sleep 2; done
[ $OK -eq 0 ] || die "자동 실행을 등록하지 못했습니다"
SHOWN="$N"; I=0
while [ $I -lt 1800 ]; do
  T="$(wc -l < "$APP/실행기록.txt" | tr -d ' ')"
  if [ "$T" -gt "$SHOWN" ]; then
    sed -n "$((SHOWN + 1)),${T}p" "$APP/실행기록.txt"
    if sed -n "$((SHOWN + 1)),${T}p" "$APP/실행기록.txt" | grep -q " 결과: "; then break; fi
    SHOWN="$T"
  fi
  sleep 1; I=$((I + 1))
done
if tail -n 1 "$APP/실행기록.txt" | grep -q "결과: 성공"; then
  printf '\n\033[32m설치 완료. 앞으로 매일 19:00에 자동으로 실행됩니다.\033[0m\n'
else
  printf '\n\033[31m등록은 됐지만 첫 실행이 실패했습니다. 이 화면을 캡처해서 클로드에게 보내 주세요.\033[0m\n'; exit 1
fi
