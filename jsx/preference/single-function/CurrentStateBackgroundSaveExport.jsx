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
Script-ID=com.swwwitch.illustrator.CurrentStateBackgroundSaveExport
Meta-Default-language=ja
Name=［バックグラウンドで保存］［バックグラウンドで書き出し］の設定を表示
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.0.2
Release-Date=2026-10-18
Tags=preferences,環境設定
X-com.swwwitch-Script-Name=CurrentStateBackgroundSaveExport
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/preference/single-function/CurrentStateBackgroundSaveExport.jsx
Description-BEGIN
[ja]
環境設定の［ファイル管理］→［バックグラウンドで保存］［バックグラウンドで書き出し］のオン／オフを読み出して表示します。
app.preferences では読めない（存在しないキー扱いで常に true が返る）ため、設定ファイル「Adobe Illustrator Cloud Prefs」を直接読みます。
[en]
Shows whether File Handling > Save in Background and Export in Background are on or off.
app.preferences cannot read them (the keys always return true), so this reads the "Adobe Illustrator Cloud Prefs" file directly.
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
    "Version": "1.0.2",
    "Name": "［バックグラウンドで保存］［バックグラウンドで書き出し］の設定を表示",
    "X-com.swwwitch-Script-Name": "CurrentStateBackgroundSaveExport",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/preference/single-function/CurrentStateBackgroundSaveExport.jsx"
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
    // 設定ファイル / Preference file
    // =========================================

    /* 値の入っているファイル。メインの「Adobe Illustrator Prefs（環境設定）」にも同名キーがあるが、
       app.preferences の get で作られた残骸で、画面の設定とは連動しない
       The file holding the values. The main Prefs file also has keys with these names,
       but they are leftovers created by app.preferences getters and do not follow the UI */
    var CLOUD_PREFS_FILE_NAME = "Adobe Illustrator Cloud Prefs";

    /* 読み出す項目（key は設定ファイルのキー。大文字始まりの同名キーは別物なので区別する）
       Items to read (keys are case-sensitive; the capitalized variants are different keys) */
    var STATE_ITEMS = [
        { key: "enableBackgroundSave", labelKey: "save" },
        { key: "enableBackgroundExport", labelKey: "export" }
    ];

    // =========================================
    // ローカライズ / Localization
    // =========================================

    /**
     * UI の言語を返す（"ja" で始まるロケールは日本語、それ以外は英語）
     * @returns {string} "ja" または "en"
     */
    function getCurrentLang() {
        return (String($.locale || "").indexOf("ja") === 0) ? "ja" : "en";
    }

    var uiLang = getCurrentLang();

    var LABELS = {
        item: {
            save: { ja: "バックグラウンドで保存", en: "Save in Background" },
            "export": { ja: "バックグラウンドで書き出し", en: "Export in Background" }
        },
        state: {
            on: { ja: "オン", en: "On" },
            off: { ja: "オフ", en: "Off" },
            unknown: { ja: "不明（キーが見つかりません）", en: "Unknown (key not found)" }
        },
        alert: {
            title: { ja: "ファイル管理", en: "File Handling" },
            fileNote: {
                ja: "起動中に変更した内容は、設定ファイルに書き込まれるまで反映されないことがあります。",
                en: "Changes made in this session may not appear until Illustrator writes the preference file."
            },
            fileNotFound: { ja: "設定ファイルが見つかりません：", en: "Preference file not found:" },
            readFailed: { ja: "設定ファイルを読めませんでした：", en: "Could not read the preference file:" }
        }
    };

    /**
     * { ja, en } から現在の言語の文言を返す
     * @param {Object} entry - { ja, en }
     * @returns {string} 文言
     */
    function getLabel(entry) {
        return entry ? (entry[uiLang] || entry.en || "") : "";
    }

    // =========================================
    // 処理 / Logic
    // =========================================

    /**
     * Cloud Prefs のファイルを返す。app.preferencesFolder が使えなければ、
     * 「Adobe Illustrator <メジャー番号> Settings」の下のロケールのフォルダーを探す
     * @returns {File|null} 見つからなければ null
     */
    function findCloudPrefsFile() {
        var candidateFolders = [];
        try {
            if (app.preferencesFolder) candidateFolders.push(app.preferencesFolder);
        } catch (e) {}

        var majorVersion = String(app.version).split(".")[0];
        var settingsFolder = new Folder(Folder.userData.parent.fsName + "/Preferences/Adobe Illustrator " + majorVersion + " Settings");
        if ($.os.indexOf("Windows") === 0) {
            settingsFolder = new Folder(Folder.userData.fsName + "/Adobe/Adobe Illustrator " + majorVersion + " Settings");
        }
        if (settingsFolder.exists) {
            candidateFolders.push(new Folder(settingsFolder.fsName + "/" + app.locale));
            var localeFolders = settingsFolder.getFiles(function (item) { return item instanceof Folder; });
            for (var i = 0; i < localeFolders.length; i++) candidateFolders.push(localeFolders[i]);
        }

        for (var j = 0; j < candidateFolders.length; j++) {
            var prefsFile = new File(candidateFolders[j].fsName + "/" + CLOUD_PREFS_FILE_NAME);
            if (prefsFile.exists) return prefsFile;
        }
        return null;
    }

    /**
     * ファイルを文字列で読む
     * @param {File} textFile - 読むファイル
     * @returns {string|null} 読めなければ null
     */
    function readText(textFile) {
        textFile.encoding = "UTF-8";
        if (!textFile.open("r")) return null;
        var text = textFile.read();
        textFile.close();
        return text;
    }

    /**
     * 設定ファイルの文字列から、行頭にある「/キー 値」の値を返す（大文字小文字は区別する）
     * @param {string} prefsText - 設定ファイルの中身（改行は CR）
     * @param {string} key - キー名
     * @returns {number|null} 値。キーが無ければ null
     */
    function readTopLevelInteger(prefsText, key) {
        var match = new RegExp("(?:^|[\\r\\n])/" + key + " (-?\\d+)").exec(prefsText);
        return match ? parseInt(match[1], 10) : null;
    }

    /**
     * 値を「オン／オフ／不明」の文言にする
     * @param {number|null} value - 設定値
     * @returns {string} 表示用の文言
     */
    function stateText(value) {
        if (value === null) return getLabel(LABELS.state.unknown);
        return getLabel(value ? LABELS.state.on : LABELS.state.off);
    }

    /**
     * 状態を読み出して alert で表示する
     */
    function main() {
        var prefsFile = findCloudPrefsFile();
        if (!prefsFile) {
            alert(getLabel(LABELS.alert.fileNotFound) + "\n" + CLOUD_PREFS_FILE_NAME);
            return;
        }
        var prefsText = readText(prefsFile);
        if (prefsText === null) {
            alert(getLabel(LABELS.alert.readFailed) + "\n" + prefsFile.fsName);
            return;
        }

        var lines = [];
        for (var i = 0; i < STATE_ITEMS.length; i++) {
            var item = STATE_ITEMS[i];
            lines.push(getLabel(LABELS.item[item.labelKey]) + (uiLang === "ja" ? " : " : ": ") + stateText(readTopLevelInteger(prefsText, item.key)));
        }
        lines.push("");
        lines.push(getLabel(LABELS.alert.fileNote));
        alert(lines.join("\n"), getLabel(LABELS.alert.title));
    }

    main();

})();
