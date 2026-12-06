#!/bin/zsh
# pptx を PDF とページ画像（JPEG）に書き出す。
# 使い方: render_pptx.sh deck.pptx out_dir [dpi=70]
#   macOS: Microsoft PowerPoint があればそれで書き出す（実機と同じ描画）。なければ LibreOffice (soffice)。RENDER_WITH=libreoffice で LibreOffice を使う。
#   画像化に pdftoppm（poppler）を使う。
#   資料の書体（BIZ UDPゴシック・Noto Sans JP）がこの機械に無いと、注意を出して代わりの書体で描く。
#   書体の有無と、画像に使われたかは、出力の最後の「[render] 書体：…」の行で分かる（ls や fc-list で調べ直さなくてよい）。
# PowerPoint はサンドボックスのため、任意のフォルダのファイルを開くと「ファイル アクセスを許可」のダイアログが出て止まることがある。
# これを避けるため、PowerPoint のコンテナ内の作業フォルダへコピーしてから開く（ダイアログは出ない）。
# 開いた文書の名前を確認してから書き出す（別の文書を書き出す事故を防ぐ）。元ファイルは変更しない。
set -e
IN=$(cd "$(dirname "$1")" && pwd)/$(basename "$1")
OUT=$2
DPI=${3:-70}
mkdir -p "$OUT"
OUT=$(cd "$OUT" && pwd)
BASE=$(basename "${IN%.*}")
PDF="$OUT/$BASE.pdf"
find "$OUT" -maxdepth 1 -name 's-*.jpg' -delete
rm -f "$PDF"
# 資料の書体（既定の BIZ UDPゴシック、テーマで選ぶ Noto Sans JP）が、この機械にあるかを先に確かめる。
# 無いと代わりの書体で描くので、折り返しと幅が実物と違う画像になる
FONT_DIRS=("$HOME/Library/Fonts" /Library/Fonts /System/Library/Fonts "$HOME/.local/share/fonts" /usr/share/fonts /usr/local/share/fonts)
find_fonts() { find "${FONT_DIRS[@]}" \( -iname "$1*.ttf" -o -iname "$1*.otf" -o -iname "$1*.ttc" \) 2>/dev/null || true; }
BIZ_FILES=$(find_fonts BIZUDPGothic; find_fonts BIZ-UDPGothic)
NOTO_FILES=$(find_fonts NotoSansJP)
USED_FONTS=$(unzip -p "$IN" 'ppt/slides/slide*.xml' 2>/dev/null | grep -o 'typeface="[^"]*"' | sort -u || true)
MISSING=()
if [[ "$USED_FONTS" == *'"BIZ UDPGothic"'* || "$USED_FONTS" == *'"BIZ UDPゴシック"'* ]] && [ -z "$BIZ_FILES" ]; then MISSING+=("BIZ UDPGothic" "BIZ UDPゴシック"); fi
if [[ "$USED_FONTS" == *'"Noto Sans JP"'* ]] && [ -z "$NOTO_FILES" ]; then MISSING+=("Noto Sans JP"); fi
if (( ${#MISSING[@]} )); then
  echo "[render] 注意：資料の書体（${MISSING[*]}）がこの機械に見つからない。画像は代わりの書体で描くので、折り返しと幅は実物と違うことがある。Google Fonts の書体（BIZ UDPGothic・Noto Sans JP、OFL）を入れてから確かめる" >&2
fi
# RENDER_WITH=libreoffice で、PowerPoint があっても LibreOffice で書き出す（PowerPoint が使えないとき）
# PowerPoint で書き出せなければ（サインイン切れ・ダイアログなど）、自動で LibreOffice に切り替える
PPT_OK=0
if [ "${RENDER_WITH:-}" != "libreoffice" ] && [ -d "/Applications/Microsoft PowerPoint.app" ]; then
(
set -e
  WORK="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/pptx-build-sync-tmp"
  mkdir -p "$WORK"
  TMPNAME="render-$$-$BASE.pptx"
  cp "$IN" "$WORK/$TMPNAME"
  rm -f "$WORK/render-$$-$BASE.pdf"
  WPDF="$WORK/render-$$-$BASE.pdf"
  # PowerPoint は Mac に1つで、書き出しは1つずつしか進まない。この手順どうしは、ロックで順番を待つ（持ち主が死んでいれば取り直す）
  LOCK="$WORK/.render.lock"
  for _ in {1..300}; do
    if mkdir "$LOCK" 2>/dev/null; then echo $$ > "$LOCK/pid"; break; fi
    OWNER=$(cat "$LOCK/pid" 2>/dev/null || true)
    if [ -n "$OWNER" ] && ! kill -0 "$OWNER" 2>/dev/null; then rm -rf "$LOCK"; continue; fi
    sleep 2
  done
  [ -d "$LOCK" ] && [ "$(cat "$LOCK/pid" 2>/dev/null)" = "$$" ] || { echo "[render] ほかの書き出しが 10 分終わらない" >&2; exit 1; }
  trap 'rm -rf "$LOCK"' EXIT
  # AppleScript の変数名は PowerPoint の用語（saved・opened など）と重ならないよう、v を付ける
  # （saved は文書の「保存済みか」の属性と重なり「missing valueのタイプをbooleanに変換できません」になる）
  osascript <<OSA
with timeout of 900 seconds
tell application "Microsoft PowerPoint"
	-- 開くのも、やり直す（コピーした直後に -9074 で失敗することがある）
	set vOpened to false
	repeat 15 times
		try
			with timeout of 60 seconds
				open POSIX file "$WORK/$TMPNAME"
			end timeout
			set vOpened to true
			exit repeat
		on error vMsg number vNum
			-- -1712：応えないまま時間切れ。開くときに窓（修復など）が出て止まっている。やり直すと窓が重なるので、ここで止める
			if vNum is -1712 then error "PowerPoint が開く途中で 60 秒応えない。「コンテンツに問題が見つかりました」などの窓が出ていないかを見る（窓を閉じてから、もう一度書き出す）"
			delay 2
		end try
	end repeat
	if not vOpened then error "PowerPoint で開けない（-9074 が続く）。PowerPoint を開いて、サインイン（サブスクリプション）の表示やダイアログが無いかを確かめる"
	set vFound to false
	repeat 30 times
		repeat with i from 1 to (count of presentations)
			if (name of presentation i) is "$TMPNAME" then
				set vFound to true
				exit repeat
			end if
		end repeat
		if vFound then exit repeat
		delay 1
	end repeat
	if not vFound then error "開いた文書が見つからない: $TMPNAME"
	set vPr to presentation "$TMPNAME"
	-- 開いた直後は読み込みが終わっておらず、保存が -9074 で失敗することがある。少し待って、やり直す
	-- save … as save as PDF は書き出しを始めるとすぐ戻る（書き出しは裏で進む）。閉じるのは、PDF ができてから（下の待ち）
	set vStarted to false
	repeat 15 times
		try
			with timeout of 300 seconds
				save vPr in POSIX file "$WPDF" as save as PDF
			end timeout
			set vStarted to true
			exit repeat
		on error vMsg number vNum
			-- 時間切れは、書き出しの途中で窓が出て止まっている。閉じると固まるので、閉じずに止める
			if vNum is -1712 then error "PowerPoint の書き出しが 300 秒応えない。「コンテンツに問題が見つかりました」などの窓が出ていないかを見る。資料（$TMPNAME）は開いたまま残した"
			delay 2
		end try
	end repeat
	if not vStarted then
		close vPr saving no
		error "PDF に書き出せない（保存が失敗し続ける）。PowerPoint がサインインしていない・サブスクリプションが切れていると、保存できない（読み取り専用になる）"
	end if
end tell
end timeout
OSA
  # PDF ができて、大きさが 3 秒続けて変わらず、末尾に %%EOF が付くまで待つ（上限 RENDER_TIMEOUT 秒、既定 600）。書き出しの途中で閉じると
  # 「PDF としてエクスポート」の窓が残って固まり、次の資料が開けなくなる（-9074）
  LIMIT=${RENDER_TIMEOUT:-600}
  LAST=-1; SAME=0; WAITED=0
  while (( WAITED < LIMIT )); do
    SIZE=$(stat -f%z "$WPDF" 2>/dev/null || echo -1)
    if (( SIZE > 0 )) && (( SIZE == LAST )); then SAME=$((SAME+1)); else SAME=0; fi
    if (( SAME >= 3 )) && tail -c 64 "$WPDF" | LC_ALL=C grep -a -q '%%EOF'; then break; fi
    (( SAME >= 10 )) && break  # %%EOF の無い PDF でも、10 秒変わらなければ書き終わったとみなす
    LAST=$SIZE; sleep 1; WAITED=$((WAITED+1))
  done
  if (( WAITED >= LIMIT )); then
    # 閉じない：書き出しが止まったまま閉じると PowerPoint が固まる。窓を見て、利用者に閉じてもらう
    echo "[render] PowerPoint の書き出しが ${LIMIT} 秒で終わらない。PowerPoint に「コンテンツに問題が見つかりました」などの窓が出ていないかを見る。資料（$TMPNAME）は開いたまま残した。窓を閉じてから、資料を閉じる" >&2
    rm -f "$WPDF"
    exit 1
  fi
  osascript <<OSA
with timeout of 120 seconds
tell application "Microsoft PowerPoint"
	repeat with i from 1 to (count of presentations)
		if (name of presentation i) is "$TMPNAME" then
			close presentation i saving no
			exit repeat
		end if
	end repeat
end tell
end timeout
OSA
  mv -f "$WPDF" "$PDF"
  rm -f "$WORK/$TMPNAME"
) || true
# 成否は PDF ができたかで決める（( … ) || … の中では set -e が効かず、途中の失敗を拾えないため）
if [ -s "$PDF" ]; then PPT_OK=1; else
  echo "[render] PowerPoint で書き出せなかった（サインインかサブスクリプションを確かめる）。LibreOffice で書き出す" >&2
  rm -f "$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/pptx-build-sync-tmp/render-$$-$BASE.pptx"
fi
fi
if [ "$PPT_OK" != 1 ]; then
  SOFFICE=$(command -v soffice || true)
  [ -z "$SOFFICE" ] && [ -x "/Applications/LibreOffice.app/Contents/MacOS/soffice" ] && SOFFICE="/Applications/LibreOffice.app/Contents/MacOS/soffice"
  if [ -z "$SOFFICE" ]; then
    echo "PowerPoint も LibreOffice（soffice）も見つからない。どちらかを入れる" >&2
    exit 1
  fi
  # LibreOffice を画面なし（headless）で動かすと、Mac では OS の日本語の書体が見えず、文字が四角になる。
  # 専用のプロファイル（利用者の LibreOffice の設定は触らない）の fonts/ に書体をつなぐ。
  # プロファイルは1回ごとに作って、終わったら消す（共有すると、並行して書き出したときにぶつかって失敗する）
  # 游ゴシック（Yu Gothic）は Mac では Office の中にあるので、あればそれをつなぐ（PowerPoint と同じ書体になる）
  PROFILE=$(mktemp -d "${TMPDIR:-/tmp}/pptx-deck-kit-lo.XXXXXX")
  trap 'rm -rf "$PROFILE"' EXIT
  mkdir -p "$PROFILE/user/fonts"
  FONT=""
  NO_YU=1
  YUDIR="/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts"
  if ls "$YUDIR"/YuGoth*.ttc >/dev/null 2>&1; then
    NO_YU=0
    for f in "$YUDIR"/YuGoth*.ttc; do ln -sf "$f" "$PROFILE/user/fonts/"; done
    # テーマで書体を替えたとき（メイリオ・MS ゴシック・游明朝）も同じ書体で描けるよう、Office にあればつなぐ
    for f in "$YUDIR"/meiryo*.ttc "$YUDIR"/msgothic.ttc "$YUDIR"/yumin*.ttf; do [ -f "$f" ] && ln -sf "$f" "$PROFILE/user/fonts/"; done
  fi
  # 利用者が入れた書体も、headless の LibreOffice からは見えないことがあるので、つなぐ
  printf '%s\n' "$BIZ_FILES" "$NOTO_FILES" | while IFS= read -r f; do if [ -n "$f" ]; then ln -sf "$f" "$PROFILE/user/fonts/"; fi; done
  # 無い書体は、入っている日本語の書体に置き換えた一時の写しを書き出す
  REPLACE=("${MISSING[@]}")
  if (( NO_YU )); then REPLACE+=("Yu Gothic" "游ゴシック" "Yu Gothic UI" "YuGothic"); fi
  if (( ${#REPLACE[@]} )); then
    if [ "$(uname)" = "Darwin" ]; then
      for f in /System/Library/Fonts/ヒラギノ角ゴシック\ W3.ttc /System/Library/Fonts/ヒラギノ角ゴシック\ W6.ttc; do if [ -f "$f" ]; then ln -sf "$f" "$PROFILE/user/fonts/"; fi; done
      FONT="${RENDER_FONT:-Hiragino Sans}"
    else
      FONT="${RENDER_FONT:-Noto Sans CJK JP}"
    fi
  fi
  SRC="$IN"
  if [ -n "$FONT" ]; then
    SRC="$OUT/lo-$$-$BASE.pptx"
    python3 - "$IN" "$SRC" "$FONT" "${REPLACE[@]}" <<'PY'
import sys, zipfile
src, dst, font = sys.argv[1:4]
zin = zipfile.ZipFile(src); zout = zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED)
for it in zin.infolist():
    d = zin.read(it.filename)
    if it.filename.endswith(".xml"):
        for name in sys.argv[4:]:
            d = d.replace(('typeface="%s"' % name).encode("utf-8"), ('typeface="%s"' % font).encode("utf-8"))
    zout.writestr(it, d)
zout.close()
PY
  fi
  "$SOFFICE" -env:UserInstallation="file://$PROFILE" --headless --convert-to pdf --outdir "$OUT" "$SRC" >/dev/null
  if [ "$SRC" != "$IN" ]; then mv -f "$OUT/lo-$$-$BASE.pdf" "$PDF"; rm -f "$SRC"; fi
fi
# 画像にする：pdftoppm（poppler）があればそれで、無ければ pdf2png.py（PyMuPDF・Pillow）で 01.png… と4ページずつの一覧 sheetN.png を作る
if command -v pdftoppm >/dev/null 2>&1; then
  pdftoppm -jpeg -r "$DPI" "$PDF" "$OUT/s"
  find "$OUT" -maxdepth 1 -name 's-*.jpg' | wc -l | xargs echo "pages:"
else
  python3 "$(dirname "$0")/pdf2png.py" "$PDF" "$OUT"
fi
# 書体の結果は最後に出す（出力の末尾だけを見ても分かるように）。LibreOffice は、書体があっても使えないことがあるので、PDF に入った書体も見る
font_line() { # 表示名 / 見つけたファイル / PDF の中の書体の名前
  if [ -z "$2" ]; then echo "[render] 書体：$1 はこの機械に無い（見た場所：${FONT_DIRS[*]}）。画像は代わりの書体なので、折り返しと幅はこの画像で判断しない"
  elif [ "$PPT_OK" != 1 ] && ! LC_ALL=C grep -a -q "+$3" "$PDF"; then echo "[render] 書体：$1 はこの機械にある（${2%%$'\n'*}）が、今の画像に使われていない。もう一度書き出す（build.js の書体は替えない）"
  else echo "[render] 書体：$1 はこの機械にある（${2%%$'\n'*}）"; fi
}
if [[ "$USED_FONTS" == *'"BIZ UDPGothic"'* || "$USED_FONTS" == *'"BIZ UDPゴシック"'* ]]; then font_line "BIZ UDPゴシック" "$BIZ_FILES" BIZUDPGothic; fi
if [[ "$USED_FONTS" == *'"Noto Sans JP"'* ]]; then font_line "Noto Sans JP" "$NOTO_FILES" NotoSansJP; fi
