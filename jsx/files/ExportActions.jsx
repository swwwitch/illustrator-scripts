#target illustrator
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.ExportActions
Meta-Default-language=ja
Name=アクションセットを.aiaとして書き出し
Name[en]=Export action sets as .aia files
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.0.6
Tags=file,ファイル
X-com.swwwitch-Script-Name=ExportActions
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ExportActions.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ExportActions.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/files/ExportActions.jsx
Description-BEGIN
[ja]
Illustratorに登録されているアクションセットを、デスクトップへ書き出します。
[en]
Exports the action sets registered in Illustrator to the desktop.
Description-END
SCRIPTMETA-END
*/

// =========================================
// 基本情報 / Basic info
// =========================================
// スクリプト情報（再利用パーツ） / Script info (reusable)
/* 基本情報は先頭の SCRIPTMETA が元。実行時に読み、getScriptMetaValue("Version") のように直接読む（値は SCRIPTMETA を書き換え、helpers/sync-scriptmeta.py で同期）。
   再配布で SCRIPTMETA が削られても動くように、コードで読む項目の写しを SCRIPT_META_COPY に持つ
   The basic info lives in the SCRIPTMETA block at the top; read its fields directly with getScriptMetaValue().
   SCRIPT_META_COPY keeps a copy of the fields the code reads, so the script still works when SCRIPTMETA is removed */

/**
 * このスクリプトの先頭にある SCRIPTMETA の項目（Description の手前まで）を読む
 * @returns {Object} 項目名 → 値（同じ項目は最初の値）。ファイルが読めなければ空のオブジェクト
 */
function readScriptMeta() {
    var metaFields = {};
    var scriptFile = new File($.fileName);
    scriptFile.encoding = "UTF-8";
    if (!scriptFile.exists || !scriptFile.open("r")) return metaFields;
    /* 境界の文字列は分けて書く（コードの中に境界があると SCRIPTMETA を読むアプリが誤読するため）
       Marker strings are split so apps that scan for SCRIPTMETA do not find them in the code */
    var blockBegin = "SCRIPTMETA" + "-BEGIN";
    var blockEnd = "SCRIPTMETA" + "-END";
    var descriptionBegin = "Description" + "-BEGIN";
    var isInBlock = false;
    for (var lineCount = 0; lineCount < 200 && !scriptFile.eof; lineCount++) {
        var metaLine = scriptFile.readln().replace(/\r$/, "");
        if (metaLine === blockBegin) {
            isInBlock = true;
        } else if (isInBlock) {
            if (metaLine === blockEnd || metaLine === descriptionBegin) break;
            var separatorIndex = metaLine.indexOf("=");
            var fieldKey = metaLine.substring(0, separatorIndex);
            if (separatorIndex > 0 && !metaFields.hasOwnProperty(fieldKey)) metaFields[fieldKey] = metaLine.substring(separatorIndex + 1);
        }
    }
    scriptFile.close();
    return metaFields;
}

var SCRIPT_META = readScriptMeta();

/* SCRIPTMETA の写し。helpers/sync-scriptmeta.py が SCRIPTMETA から書く（手で直さない）
   A copy of SCRIPTMETA written by helpers/sync-scriptmeta.py; do not edit by hand */
var SCRIPT_META_COPY = {
    "Version": "1.0.6",
    "Name": "アクションセットを.aiaとして書き出し",
    "X-com.swwwitch-Script-Name": "ExportActions",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ExportActions.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ExportActions.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/files/ExportActions.jsx"
};

/**
 * SCRIPTMETA の項目の値を返す。SCRIPTMETA に無ければ（削られた・読めないとき）写しの値
 * @param {string} fieldKey - 項目名（"Version"、"X-com.swwwitch-Updated" など）
 * @returns {string} 値。どちらにも無ければ空文字
 */
function getScriptMetaValue(fieldKey) {
    if (SCRIPT_META.hasOwnProperty(fieldKey)) return SCRIPT_META[fieldKey];
    return SCRIPT_META_COPY.hasOwnProperty(fieldKey) ? SCRIPT_META_COPY[fieldKey] : "";
}

/* SCRIPTMETA にも写しにも無いときは、スクリプト名だけファイル名から補う / fall back to the file name */
var SCRIPT_NAME = getScriptMetaValue("X-com.swwwitch-Script-Name") || decodeURI(new File($.fileName).name).replace(/\.[^.]+$/, ""); /* スクリプト名（設定の保存名） / script name, the key for saved settings */
// スクリプト情報（再利用パーツ）ここまで / End of the reusable script info

// Released under the MIT license
// http://opensource.org/licenses/mit-license.php

(function () {
    if (!IS_TARGET_APP) return;

    // =========================================
    // ユーザー設定 / User settings
    // =========================================

    /* 書き出し先（デスクトップ直下のフォルダー名）/ Destination folder name on the desktop */
    var EXPORT_FOLDER_NAME = "Illustrator_Actions";

    // =========================================
    // ローカライズ / Localization
    // =========================================

    // ローカライズ（再利用パーツ） / Localization (reusable)

    /**
     * UI の言語を返す（"ja" で始まるロケールは日本語、それ以外は英語）
     * @returns {string} "ja" または "en"
     */
    function getCurrentLang() {
        return (String($.locale || "").indexOf("ja") === 0) ? "ja" : "en";
    }

    var uiLang = getCurrentLang();

    /**
     * LABELS から今の UI 言語の文言を取り出す。
     * @param {string|Object} labelRef - "dialog.title" のようなパス、または { ja, en }
     * @param {Object|Array} [placeholderValues] - { name: 値 } なら {name} を、[値, …] なら %1, %2 … を差し込む
     * @returns {string} 文言。パスが見つからなければパスの文字列、{ ja, en } が無ければ空文字
     */
    function getLabel(labelRef, placeholderValues) {
        var labelEntry = labelRef;
        if (typeof labelRef === "string") {
            var labelPathKeys = labelRef.split(".");
            labelEntry = LABELS;
            for (var i = 0; i < labelPathKeys.length && labelEntry != null; i++) {
                labelEntry = labelEntry[labelPathKeys[i]];
            }
        }
        var labelString;
        if (typeof labelEntry === "string") labelString = labelEntry;
        else if (labelEntry != null && labelEntry[uiLang] != null) labelString = labelEntry[uiLang];
        else if (labelEntry != null && labelEntry.en != null) labelString = labelEntry.en;
        else return (typeof labelRef === "string") ? labelRef : "";
        return fillLabelPlaceholders(String(labelString), placeholderValues);
    }

    /**
     * 項目名の文言の末尾にコロンを付ける（日本語は半角スペース＋半角コロン「 :」、英語は「:」。Illustrator の線パネルなどの項目名に合わせる）
     * @param {string|Object} labelRef - getLabel と同じ
     * @param {Object|Array} [placeholderValues] - getLabel と同じ
     * @returns {string} コロン付きの文言
     */
    function labelText(labelRef, placeholderValues) {
        return getLabel(labelRef, placeholderValues) + (uiLang === "ja" ? " :" : ":");
    }

    /**
     * 「項目名 : 値」の1行を返す（日本語は「件数 : 5」、英語は「Count: 5」。どちらもコロンのあとに空白を入れる）
     * @param {string|Object} labelRef - getLabel と同じ
     * @param {string|number} value - コロンのあとに続ける値
     * @returns {string} 項目名と値をつないだ文字列
     */
    function labelValueText(labelRef, value) {
        return labelText(labelRef) + " " + value;
    }

    /**
     * 文言の {name} や %1 に値を差し込む
     * @param {string} labelString - 文言
     * @param {Object|Array} [placeholderValues] - { name: 値 } または [値, …]
     * @returns {string} 差し込んだ文言
     */
    function fillLabelPlaceholders(labelString, placeholderValues) {
        if (placeholderValues == null) return labelString;
        if (placeholderValues instanceof Array) {
            /* 大きい番号から置き換え、%1 が %10 の一部を置き換えないようにする / Replace from the highest index so %1 does not eat into %10 */
            for (var i = placeholderValues.length; i >= 1; i--) {
                labelString = labelString.split("%" + i).join(String(placeholderValues[i - 1]));
            }
            return labelString;
        }
        for (var placeholderKey in placeholderValues) {
            if (!placeholderValues.hasOwnProperty(placeholderKey)) continue;
            labelString = labelString.split("{" + placeholderKey + "}").join(String(placeholderValues[placeholderKey]));
        }
        return labelString;
    }

    // ローカライズ（再利用パーツ）ここまで / End of the reusable localization

    /* 日英ラベル定義 / Japanese-English label definitions */
    var LABELS = {
        alert: {
            prefsNotFound: {
                ja: "Illustrator の環境設定ファイルが見つかりません。アクションセットは環境設定ファイルから読み出します。",
                en: "The Illustrator preferences file was not found. The action sets are read from it."
            },
            noActionSets: { ja: "アクションセットが見つかりません。", en: "No action sets were found." }
        },
        report: {
            title:     { ja: "=== 書き出し完了 ===", en: "=== Export complete ===" },
            folder:    { ja: "保存先: ", en: "Saved to: " },
            succeeded: { ja: "✅ 成功したアクションセット (%1件):", en: "✅ Exported action sets (%1):" },
            failed:    { ja: "❌ 失敗したアクションセット (%1件):", en: "❌ Failed action sets (%1):" },
            errorNote: { ja: "（エラー: %1）", en: " (error: %1)" },
            savedNote: {
                ja: "※ Illustrator を最後に終了した時点のアクションです。そのあとで作成・変更したアクションは、Illustrator を終了してから実行してください。",
                en: "Note: these are the actions as of the last time Illustrator quit. For actions created or changed since then, quit Illustrator first."
            }
        }
    };

    // =========================================
    // 書き出し / Export
    // =========================================

    /**
     * アクションセット名をファイル名に使える形にする
     * @param {string} actionSetName - アクションセット名
     * @returns {string} ファイル名に使えない文字を「_」に置き換えた名前
     */
    function toSafeFileName(actionSetName) {
        return actionSetName.replace(new RegExp('[\\\\/:*?"<>|]', 'g'), "_");
    }

    /**
     * 名前の一覧を「  ・名前」の行にする
     * @param {string[]} names - 並べる名前
     * @returns {string} 1行ずつ改行で終わる文字列
     */
    function formatNameLines(names) {
        var lines = "";
        for (var i = 0; i < names.length; i++) {
            lines += "  ・" + names[i] + "\n";
        }
        return lines;
    }

    /**
     * 書き出し結果の報告文を組み立てる
     * @param {Folder} saveFolder - 保存先フォルダー
     * @param {string[]} exportedList - 書き出せたアクションセット名
     * @param {string[]} errorList - 書き出せなかったアクションセット名（エラー内容付き）
     * @returns {string} 報告文
     */
    function buildReportMessage(saveFolder, exportedList, errorList) {
        var reportMessage = getLabel("report.title") + "\n";
        reportMessage += getLabel("report.folder") + saveFolder.fsName + "\n\n";

        if (exportedList.length > 0) {
            reportMessage += getLabel("report.succeeded", [exportedList.length]) + "\n";
            reportMessage += formatNameLines(exportedList);
        }

        if (errorList.length > 0) {
            reportMessage += "\n" + getLabel("report.failed", [errorList.length]) + "\n";
            reportMessage += formatNameLines(errorList);
        }
        reportMessage += "\n" + getLabel("report.savedNote");
        return reportMessage;
    }

    // =========================================
    // 環境設定ファイルからの読み出し / Reading the preferences file
    // =========================================
    /* Illustrator のスクリプトにはアクションセットを列挙・保存する API が無い（app.actionSets は無い）。
       アクションは終了時に環境設定ファイルの /Action { /SavedSets { /set-1 { … } } } に書かれ、
       そのセットの中身（インデントを除いたもの）が .aia ファイルの書式と同じなので、それを書き出す
       Illustrator scripting cannot list or save action sets. Illustrator writes them to the preferences file on quit
       (/Action { /SavedSets { /set-N { … } } }), and each set's body, unindented, is the .aia file format */

    /* 環境設定ファイルの名前（言語ごと）/ Preferences file names per language */
    var PREFS_FILE_NAMES = ["Adobe Illustrator 環境設定", "Adobe Illustrator Prefs"];

    /**
     * 今の Illustrator の環境設定ファイルを探す
     * @returns {File|null} 見つからなければ null
     */
    function findPreferencesFile() {
        var majorVersion = parseInt(app.version, 10);
        var settingsRoot = (File.fs === "Windows")
            ? Folder(Folder.userData + "/Adobe")
            : Folder("~/Library/Preferences");
        var localeName = String(app.locale);
        var subPath = (File.fs === "Windows") ? "/" + localeName + "/x64/" : "/" + localeName + "/";

        /* 製品版のフォルダーを先に、無ければベータ版なども含め、同じメジャーバージョンでいちばん新しいもの
           The release folder first; otherwise the newest folder of the same major version, betas included */
        var settingsFolders = [Folder(settingsRoot + "/Adobe Illustrator " + majorVersion + " Settings")];
        var otherFolders = settingsRoot.getFiles("Adobe Illustrator " + majorVersion + "*Settings");
        for (var i = 0; i < otherFolders.length; i++) {
            if (otherFolders[i] instanceof Folder) settingsFolders.push(otherFolders[i]);
        }

        var newestFile = null;
        for (var f = 0; f < settingsFolders.length; f++) {
            for (var n = 0; n < PREFS_FILE_NAMES.length; n++) {
                var prefsFile = File(settingsFolders[f].fsName + subPath + PREFS_FILE_NAMES[n]);
                if (!prefsFile.exists) continue;
                if (f === 0) return prefsFile;
                if (!newestFile || prefsFile.modified > newestFile.modified) newestFile = prefsFile;
            }
        }
        return newestFile;
    }

    /**
     * 行頭のタブの数を返す
     * @param {string} line - 行
     * @returns {number} タブの数
     */
    function countLeadingTabs(line) {
        var tabCount = 0;
        while (tabCount < line.length && line.charAt(tabCount) === "\t") tabCount++;
        return tabCount;
    }

    /**
     * 16進の UTF-8 バイト列を文字列にする
     * @param {string} hexText - 16進の文字列
     * @returns {string} 文字列。読めなければ空文字
     */
    function decodeHexUtf8(hexText) {
        var percentText = "";
        for (var i = 0; i + 1 < hexText.length; i += 2) percentText += "%" + hexText.substr(i, 2);
        var decodedText = "";
        try { decodedText = decodeURIComponent(percentText); } catch (e) { }
        return decodedText;
    }

    /**
     * 環境設定ファイルから、保存されたアクションセットを読み出す
     * @param {File} prefsFile - 環境設定ファイル
     * @returns {Array<{name: string, aiaText: string}>} セット名と .aia の中身
     */
    function readSavedActionSets(prefsFile) {
        prefsFile.encoding = "BINARY";
        if (!prefsFile.open("r")) return [];
        var prefsText = prefsFile.read();
        prefsFile.close();
        var lines = prefsText.split(/\r\n|\r|\n/);

        /* /Action { の中の /SavedSets { を探す / find /SavedSets { inside /Action { */
        var savedSetsIndex = -1;
        var savedSetsIndent = -1;
        var isInAction = false;
        for (var i = 0; i < lines.length; i++) {
            var trimmedLine = lines[i].replace(/^\t+/, "");
            if (trimmedLine === "/Action {") {
                isInAction = true;
            } else if (isInAction && trimmedLine === "/SavedSets {") {
                savedSetsIndex = i;
                savedSetsIndent = countLeadingTabs(lines[i]);
                break;
            }
        }
        if (savedSetsIndex < 0) return [];

        var actionSetList = [];
        var setIndent = savedSetsIndent + 1;
        for (var j = savedSetsIndex + 1; j < lines.length; j++) {
            var line = lines[j];
            var indent = countLeadingTabs(line);
            /* /SavedSets の閉じかっこで終わり / stop at the closing brace of /SavedSets */
            if (indent <= savedSetsIndent && line.replace(/^\t+/, "") === "}") break;
            if (indent !== setIndent || !/^\/set-\d+ \{$/.test(line.replace(/^\t+/, ""))) continue;

            /* セットの中身を、セットの閉じかっこまで集める / collect the set's body up to its closing brace */
            var bodyLines = [];
            var setName = "";
            var nameHex = null;
            for (j = j + 1; j < lines.length; j++) {
                var bodyLine = lines[j];
                var bodyIndent = countLeadingTabs(bodyLine);
                if (bodyIndent === setIndent && bodyLine.replace(/^\t+/, "") === "}") break;
                var unindented = bodyLine.substring(Math.min(bodyIndent, setIndent + 1));
                bodyLines.push(unindented);
                /* セット直下の /name [ 長さ … ] は16進の UTF-8 / the set's own /name holds hex UTF-8 */
                if (bodyIndent === setIndent + 1 && /^\/name \[/.test(unindented)) {
                    nameHex = "";
                } else if (nameHex !== null) {
                    if (unindented === "]") {
                        setName = decodeHexUtf8(nameHex);
                        nameHex = null;
                    } else {
                        nameHex += unindented.replace(/\s+/g, "");
                    }
                }
            }
            if (bodyLines.length === 0) continue;
            actionSetList.push({
                name: setName || ("set-" + (actionSetList.length + 1)),
                aiaText: bodyLines.join("\r") + "\r"
            });
        }
        return actionSetList;
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 環境設定ファイルに保存されたアクションセットを、デスクトップの書き出し先フォルダーへ .aia として書き出す
     * @returns {void}
     */
    function main() {
        var prefsFile = findPreferencesFile();
        if (!prefsFile) {
            alert(getLabel("alert.prefsNotFound"));
            return;
        }
        var actionSets = readSavedActionSets(prefsFile);
        var actionCount = actionSets.length;

        if (actionCount === 0) {
            alert(getLabel("alert.noActionSets"));
            return;
        }

        /* 保存先フォルダーを用意 / Make sure the destination folder exists */
        var saveFolder = new Folder(Folder.desktop + "/" + EXPORT_FOLDER_NAME);
        if (!saveFolder.exists) {
            saveFolder.create();
        }

        var exportedList = [];
        var errorList = [];

        /* 全アクションセットを書き出し / Export every action set */
        for (var i = 0; i < actionCount; i++) {
            var actionSetName = actionSets[i].name;
            var saveFile = new File(saveFolder + "/" + toSafeFileName(actionSetName) + ".aia");

            /* 書き出しの失敗は一覧に記録して続行 / Record a failed save and move on */
            try {
                saveFile.encoding = "BINARY";
                if (!saveFile.open("w")) throw new Error(saveFile.error || "cannot open");
                saveFile.write(actionSets[i].aiaText);
                saveFile.close();
                exportedList.push(actionSetName);
            } catch (e) {
                errorList.push(actionSetName + getLabel("report.errorNote", [e.message]));
            }
        }

        alert(buildReportMessage(saveFolder, exportedList, errorList));
    }

    main();

})();
