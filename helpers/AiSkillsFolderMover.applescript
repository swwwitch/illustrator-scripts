-- AiSkillsFolderMover.app
-- Illustrator の AI アシスタントのスキルのフォルダー（~/Library/Preferences/Adobe Illustrator/skills）を
-- 別の場所（Dropbox など）に置き、元の場所にシンボリックリンクを作る。AiSkillManager.jsx から使う。
-- Keeps the Illustrator AI Assistant skills folder (~/Library/Preferences/Adobe Illustrator/skills) somewhere else
-- (Dropbox and so on) and leaves a symbolic link in its place. Used by AiSkillManager.jsx.
--
-- 受け渡し / Handoff:
--   スクリプトが /tmp/ai_skills_folder_mover_request.txt に、1行目に動作、2行目に絶対パスを書いて、このアプリを起動する。
--     move ：2行目は移動先のフォルダー（この中に skills ができる）。skills（リンクならリンク先）を移し、リンクを作る・向き先を変える。
--            移動先に skills があれば何もしない。1行だけのときも move とみなす
--     merge：2行目は既存の skills フォルダー。今の skills（リンクならリンク先）の中身をそこへマージし、リンクを作る・向き先を変える。
--            相手に無い項目は写す。同じ名前で中身が異なるときは、中のファイルの更新日が新しい方を残す。
--            今の skills は丸ごと隣の skills-merge-backup-<日時>/source へ、置き換えられた相手の項目は同じフォルダーの overwritten へ移す（何も消さない）
--     link ：2行目はリンク先にするフォルダー（無ければ作る。親フォルダーは要る）。skills が無い（リンク切れも含む）ときに、何も移さずリンクだけを作る
--   結果は /tmp/ai_skills_folder_mover_result.txt に、1行目に「OK」か「ERROR:<コード>」、2行目にリンク先の skills のパスか詳細。
--   merge の OK は3行目にバックアップのフォルダー、4行目に「写した数 置き換えた数 相手を残した数 同じだった数」
--   The script writes the action on line 1 and an absolute path on line 2 of the request file, then launches this app.
--     move:  line 2 is the destination folder (skills is created inside it). skills (or its link target) is moved and the link
--            made or repointed. Nothing happens if the destination already has skills. A single line also means move
--     merge: line 2 is an existing skills folder. The current skills (or its link target) is merged into it and the link made
--            or repointed. Items missing there are copied; for the same name with different contents, the side with the newer
--            files wins. The current skills goes whole to skills-merge-backup-<time>/source next to it, and replaced items
--            to overwritten in the same folder (nothing is deleted)
--     link:  line 2 is the folder to link to (created when missing; its parent must exist). When skills is missing (or a broken
--            link), only the link is made and nothing is moved
--   The result file gets "OK" or "ERROR:<code>" on line 1 and the linked skills path or details on line 2.
--   For merge, OK adds the backup folder on line 3 and "copied replaced kept same" counts on line 4
--
-- 動かせるのは上の skills フォルダー（とそのリンク先）だけ（移動元は受け取らない）。リンクを作れなかったときはフォルダーを元に戻す。
-- Only that skills folder (and its link target) is ever moved; the source is never taken from the request.
-- If the link cannot be made, the folder is moved back.
--
-- 作り方 / Build:
--   osacompile -o /Applications/AiSkillsFolderMover.app helpers/AiSkillsFolderMover.applescript

on run
	set requestFile to "/tmp/ai_skills_folder_mover_request.txt"
	set resultFile to "/tmp/ai_skills_folder_mover_result.txt"
	set sourcePath to (POSIX path of (path to home folder)) & "Library/Preferences/Adobe Illustrator/skills"

	-- 読んだら消す（前回の依頼を黙って実行しないように）/ Remove after reading so a stale request is never reused
	try
		set requestText to do shell script "/bin/cat " & quoted form of requestFile & "; /bin/rm -f " & quoted form of requestFile
	on error
		return
	end try
	if requestText is "" then return
	set requestLines to paragraphs of requestText
	if (count of requestLines) is 1 then
		set requestMode to "move"
		set requestPath to item 1 of requestLines
	else
		set requestMode to item 1 of requestLines
		set requestPath to item 2 of requestLines
	end if
	if requestMode is not in {"move", "merge", "link"} then return

	-- 引数：$1 skills の場所、$2 依頼のパス、$3 動作。結果の改行は LF のまま返す（既定では CR に変わる）
	-- Arguments: $1 skills path, $2 requested path, $3 action. Keep LF in the result (do shell script turns it into CR by default)
	set moveScript to "
src=\"$1\"; arg=\"${2%/}\"; mode=\"$3\"
fail() { printf 'ERROR:%s\\n%s' \"$1\" \"$2\"; exit 0; }
latest() { /usr/bin/find \"$1\" -type f ! -name .DS_Store -exec /usr/bin/stat -f %m {} + 2>/dev/null | /usr/bin/sort -n | /usr/bin/tail -1; }
if [ \"$mode\" = link ]; then
  if [ -e \"$src\" ] && [ ! -L \"$src\" ]; then fail sourceExists \"$src\"; fi
  if [ -L \"$src\" ] && [ -d \"$src\" ]; then fail alreadyLinked \"$(cd \"$src\" && /bin/pwd -P)\"; fi
  if [ ! -d \"$arg\" ] && [ -d \"$(/usr/bin/dirname \"$arg\")\" ]; then /bin/mkdir \"$arg\" 2>/dev/null; fi
  if [ ! -d \"$arg\" ]; then fail noTarget \"$arg\"; fi
  target=$(cd \"$arg\" && /bin/pwd -P)
  if ! dirError=$(/bin/mkdir -p \"$(/usr/bin/dirname \"$src\")\" 2>&1); then fail linkFailed \"$dirError\"; fi
  if ! linkError=$(/bin/ln -sfn \"$target\" \"$src\" 2>&1); then fail linkFailed \"$linkError\"; fi
  printf 'OK\\n%s' \"$target\"; exit 0
fi
if [ -L \"$src\" ]; then
  if [ ! -d \"$src\" ]; then fail brokenLink \"$(/usr/bin/readlink \"$src\")\"; fi
  current=$(cd \"$src\" && /bin/pwd -P)
elif [ -d \"$src\" ]; then
  current=\"$src\"
else
  fail noSource \"$src\"
fi
realCurrent=$(cd \"$current\" && /bin/pwd -P)
if [ \"$mode\" = merge ]; then
  if [ ! -d \"$arg\" ]; then fail noTarget \"$arg\"; fi
  target=$(cd \"$arg\" && /bin/pwd -P)
  if [ \"$target\" = \"$realCurrent\" ]; then fail sameFolder \"$target\"; fi
  case \"$target/\" in \"$realCurrent/\"*) fail insideSource \"$arg\";; esac
  case \"$realCurrent/\" in \"$target/\"*) fail insideSource \"$arg\";; esac
  backup=\"$(/usr/bin/dirname \"$current\")/skills-merge-backup-$(/bin/date +%Y%m%d-%H%M%S)\"
  if ! backupError=$(/bin/mkdir \"$backup\" 2>&1); then fail moveFailed \"$backupError\"; fi
  if ! moveError=$(/bin/mv \"$current\" \"$backup/source\" 2>&1); then /bin/rmdir \"$backup\"; fail moveFailed \"$moveError\"; fi
  added=0; replaced=0; kept=0; same=0
  for item in \"$backup/source\"/* \"$backup/source\"/.[!.]*; do
    if [ ! -e \"$item\" ]; then continue; fi
    name=$(/usr/bin/basename \"$item\")
    if [ \"$name\" = .DS_Store ]; then continue; fi
    dest=\"$target/$name\"
    if [ ! -e \"$dest\" ]; then
      /bin/cp -Rp \"$item\" \"$dest\" && added=$((added + 1))
    elif /usr/bin/diff -rq -x .DS_Store \"$item\" \"$dest\" >/dev/null 2>&1; then
      same=$((same + 1))
    else
      sourceTime=$(latest \"$item\"); targetTime=$(latest \"$dest\")
      if [ \"${sourceTime:-0}\" -gt \"${targetTime:-0}\" ]; then
        /bin/mkdir -p \"$backup/overwritten\" && /bin/mv \"$dest\" \"$backup/overwritten/$name\" && /bin/cp -Rp \"$item\" \"$dest\" && replaced=$((replaced + 1))
      else
        kept=$((kept + 1))
      fi
    fi
  done
  if ! linkError=$(/bin/ln -sfn \"$target\" \"$src\" 2>&1); then /bin/mv \"$backup/source\" \"$current\"; fail linkFailed \"$linkError\"; fi
  printf 'OK\\n%s\\n%s\\n%d %d %d %d' \"$target\" \"$backup\" \"$added\" \"$replaced\" \"$kept\" \"$same\"; exit 0
fi
parent=\"$arg\"
if [ ! -d \"$parent\" ]; then fail noDestination \"$parent\"; fi
realParent=$(cd \"$parent\" && /bin/pwd -P)
case \"$realParent/\" in \"$realCurrent/\"*) fail insideSource \"$parent\";; esac
dest=\"$realParent/skills\"
if [ -e \"$dest\" ] || [ -L \"$dest\" ]; then fail destinationExists \"$dest\"; fi
if ! moveError=$(/bin/mv \"$current\" \"$dest\" 2>&1); then fail moveFailed \"$moveError\"; fi
if ! linkError=$(/bin/ln -sfn \"$dest\" \"$src\" 2>&1); then /bin/mv \"$dest\" \"$current\"; fail linkFailed \"$linkError\"; fi
printf 'OK\\n%s' \"$dest\"
"
	try
		set moveResult to do shell script "/bin/sh -c " & quoted form of moveScript & " sh " & quoted form of sourcePath & " " & quoted form of requestPath & " " & requestMode without altering line endings
	on error errorMessage
		set moveResult to "ERROR:moveFailed" & linefeed & errorMessage
	end try

	-- 書き終えてから名前を変え、読み手が書きかけを読まないようにする / Write then rename so the reader never sees a partial file
	do shell script "/usr/bin/printf '%s' " & quoted form of moveResult & " > " & quoted form of (resultFile & ".part") & " && /bin/mv -f " & quoted form of (resultFile & ".part") & " " & quoted form of resultFile
end run
