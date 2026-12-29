#target illustrator

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.TargetAppCheck
Meta-Default-language=ja
Name=対象アプリを確認する部品
Name[en]=Check the target app
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.0.0
Release-Date=2026-12-30
Tags=misc,その他
X-com.swwwitch-Script-Name=TargetAppCheck
X-com.swwwitch-Updated=2026-12-30
Description-BEGIN
[ja]
Illustrator 以外のアプリで開いたときに知らせて、何もせずに終わる再利用テンプレートです。
[en]
A reusable template that shows an alert and does nothing when the script is opened in an app other than Illustrator.
Description-END
SCRIPTMETA-END
*/

// 【移植手順 / How to port】
// 1. 「（再利用パーツ）」の行から「ここまで」の行までを、#target・#targetengine の直後（#include や app を使う行より前）に貼る。
//    中身は helpers/sync-scriptmeta.py がこのファイルに合わせて書き直す
// 2. 本体の (function () { の直後に if (!IS_TARGET_APP) return; を置く
// 3. 本体より前に app を使う行（ShowExternalJSXWarning の設定など）があれば、if (IS_TARGET_APP) を付ける

// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check

(function () {
    if (!IS_TARGET_APP) return;

    alert("Illustrator");
})();
