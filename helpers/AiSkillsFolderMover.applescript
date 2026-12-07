-- AiSkillsFolderMover.app
-- Illustrator の AI アシスタントのスキルのフォルダー（~/Library/Preferences/Adobe Illustrator/skills）を
-- 指定したフォルダーの中へ移動し、元の場所にシンボリックリンクを作る。AiSkillManager.jsx から使う。
-- Moves the Illustrator AI Assistant skills folder (~/Library/Preferences/Adobe Illustrator/skills) into a chosen
-- folder and leaves a symbolic link in its place. Used by AiSkillManager.jsx.
--
-- 受け渡し / Handoff:
--   スクリプトが /tmp/ai_skills_folder_mover_request.txt に移動先のフォルダー（この中に skills ができる）の絶対パスを書き、このアプリを起動する。
--   結果は /tmp/ai_skills_folder_mover_result.txt に「OK」か「ERROR:<コード>」の1行目、2行目に移動先の skills のパスか詳細を書く。
--   The script writes the absolute path of the destination folder (skills is created inside it) to the request file,
--   then launches this app. The result file gets "OK" or "ERROR:<code>" on line 1 and the new path or details on line 2.
--
-- skills がすでにシンボリックリンクなら、リンク先のフォルダーを移動先へ移し、リンクの向き先を変える（場所の変更）。
-- 動かせるのは上の skills フォルダー（とそのリンク先）だけ（移動元は受け取らない）。移動先に同じ名前があれば何もしない。
-- リンクを作れなかったときはフォルダーを元に戻す。
-- When skills is already a symbolic link, its target folder is moved and the link repointed (changing the location).
-- Only that skills folder (and its link target) can be moved; the source is never taken from the request.
-- Nothing is overwritten; if the link cannot be made, the folder is moved back.
--
-- 作り方 / Build:
--   osacompile -o /Applications/AiSkillsFolderMover.app helpers/AiSkillsFolderMover.applescript

on run
	set requestFile to "/tmp/ai_skills_folder_mover_request.txt"
	set resultFile to "/tmp/ai_skills_folder_mover_result.txt"
	set sourcePath to (POSIX path of (path to home folder)) & "Library/Preferences/Adobe Illustrator/skills"

	-- 読んだら消す（前回の依頼を黙って実行しないように）/ Remove after reading so a stale request is never reused
	try
		set destinationParent to do shell script "/bin/cat " & quoted form of requestFile & "; /bin/rm -f " & quoted form of requestFile
	on error
		return
	end try
	if destinationParent is "" then return

	-- skills が実フォルダーなら移してリンクを作る。すでにリンクなら、リンク先のフォルダーを移してリンクの向き先を変える
	-- A real folder is moved and replaced by a link; for an existing link, its target is moved and the link repointed
	set moveScript to "
src=\"$1\"; parent=\"${2%/}\"
if [ -L \"$src\" ]; then
  if [ ! -d \"$src\" ]; then printf 'ERROR:brokenLink\\n%s' \"$(/usr/bin/readlink \"$src\")\"; exit 0; fi
  current=$(cd \"$src\" && /bin/pwd -P)
elif [ -d \"$src\" ]; then
  current=\"$src\"
else
  printf 'ERROR:noSource\\n%s' \"$src\"; exit 0
fi
if [ ! -d \"$parent\" ]; then printf 'ERROR:noDestination\\n%s' \"$parent\"; exit 0; fi
realCurrent=$(cd \"$current\" && /bin/pwd -P); realParent=$(cd \"$parent\" && /bin/pwd -P)
case \"$realParent/\" in \"$realCurrent/\"*) printf 'ERROR:insideSource\\n%s' \"$parent\"; exit 0;; esac
dest=\"$realParent/skills\"
if [ -e \"$dest\" ] || [ -L \"$dest\" ]; then printf 'ERROR:destinationExists\\n%s' \"$dest\"; exit 0; fi
if ! moveError=$(/bin/mv \"$current\" \"$dest\" 2>&1); then printf 'ERROR:moveFailed\\n%s' \"$moveError\"; exit 0; fi
if ! linkError=$(/bin/ln -sfn \"$dest\" \"$src\" 2>&1); then /bin/mv \"$dest\" \"$current\"; printf 'ERROR:linkFailed\\n%s' \"$linkError\"; exit 0; fi
printf 'OK\\n%s' \"$dest\"
"
	try
		set moveResult to do shell script "/bin/sh -c " & quoted form of moveScript & " sh " & quoted form of sourcePath & " " & quoted form of destinationParent
	on error errorMessage
		set moveResult to "ERROR:moveFailed" & linefeed & errorMessage
	end try

	-- 書き終えてから名前を変え、読み手が書きかけを読まないようにする / Write then rename so the reader never sees a partial file
	do shell script "/usr/bin/printf '%s' " & quoted form of moveResult & " > " & quoted form of (resultFile & ".part") & " && /bin/mv -f " & quoted form of (resultFile & ".part") & " " & quoted form of resultFile
end run
