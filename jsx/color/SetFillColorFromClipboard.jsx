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
Script-ID=com.swwwitch.illustrator.SetFillColorFromClipboard
Meta-Default-language=ja
Name=クリップボードのRGB値を塗り色に設定
Name[en]=Set the fill color from RGB values on the clipboard
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.0.3
Release-Date=2026-09-23
Tags=color,カラー
X-com.swwwitch-Script-Name=SetFillColorFromClipboard
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SetFillColorFromClipboard.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SetFillColorFromClipboard.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/SetFillColorFromClipboard.jsx
Description-BEGIN
[ja]
クリップボードにある「204,225,179」のようなRGB文字列を読み取り、塗り色に設定します。
ReplaceWithPaste.jsx と同じ2回ペースト方式で、1回目は削除、2回目で値を読み取ってからカットします。
[en]
Reads an RGB string such as "204,225,179" from the clipboard and applies it as the fill color.
As in ReplaceWithPaste.jsx it pastes twice: the first paste is discarded, the second is read and then cut.
Description-END
SCRIPTMETA-END
*/

/*

### 注意

カットによって、クリップボードの内容はIllustratorのテキストオブジェクトに置き換わります。

### Notes

The cut replaces the clipboard contents with an Illustrator text object.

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
    "Version": "1.0.3",
    "Name": "クリップボードのRGB値を塗り色に設定",
    "X-com.swwwitch-Script-Name": "SetFillColorFromClipboard",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SetFillColorFromClipboard.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SetFillColorFromClipboard.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/SetFillColorFromClipboard.jsx"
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
            noDocument: { ja: "ドキュメントを開いてください。", en: "Please open a document." },
            textEditing: {
                ja: "文字の編集を終了してから実行してください。",
                en: "Please exit text editing before running this script."
            },
            notSingleText: {
                ja: "RGB値が書かれたテキストを1つだけコピーしてください。",
                en: "Please copy exactly one text object with an RGB value in it."
            },
            invalidFormat: {
                ja: "「204,225,179」の形式でRGB値をコピーしてください。",
                en: "Please copy an RGB value in the “204,225,179” format."
            },
            outOfRange: { ja: "RGB値は0〜255で指定してください。", en: "RGB values must be between 0 and 255." },
            failed: { ja: "塗り色を設定できませんでした。", en: "Could not set the fill color." }
        }
    };

    // =========================================
    // メイン処理 / Main
    // =========================================

    if (app.documents.length === 0) {
        alert(getLabel("alert.noDocument"));
        return;
    }

    var doc = app.activeDocument;
    var initialSelection = doc.selection;

    /* TextRangeは編集終了後に無効になるため保持しない / A TextRange becomes invalid once editing ends, so it is not kept */
    if (initialSelection && initialSelection.typename === "TextRange") {
        alert(getLabel("alert.textEditing"));
        return;
    }

    var originalSelection = toItemArray(initialSelection);
    var pastedItems = [];
    var rgbValues = null;
    var failureError = null;

    try {
        rgbValues = readRgbFromClipboard();
    } catch (e) {
        failureError = e;
    } finally {
        /* 不正な値やカット失敗の場合も、一時オブジェクトを残さない / Never leave temporary objects behind */
        removePastedItems();
        doc.selection = originalSelection.length ? originalSelection : null;
    }

    if (failureError) {
        alert(getLabel("alert.failed") + "\n" + (failureError.message || failureError));
        return;
    }

    var fillColor = new RGBColor();
    fillColor.red = rgbValues[0];
    fillColor.green = rgbValues[1];
    fillColor.blue = rgbValues[2];
    doc.defaultFillColor = fillColor;
    app.redraw();

    // =========================================
    // 一時オブジェクトの操作 / Temporary items
    // =========================================

    /**
     * 選択をページアイテムの配列に変換する
     * @param {Object} selectionSource - doc.selection などの選択
     * @returns {PageItem[]} 有効なページアイテムの配列
     */
    function toItemArray(selectionSource) {
        var items = [];
        if (!selectionSource) return items;
        for (var i = 0; i < selectionSource.length; i++) {
            if (selectionSource[i]) items.push(selectionSource[i]);
        }
        return items;
    }

    /**
     * クリップボードを貼り付けて、生成されたオブジェクトを pastedItems に取り込む
     * @returns {void}
     */
    function pasteAndCapture() {
        /* 解除しないと選択中のオブジェクトや文字が置き換わる / Clearing the selection first avoids replacing it */
        doc.selection = null;
        app.paste();
        app.redraw();

        var pastedSelection = doc.selection;
        if (pastedSelection && pastedSelection.typename === "TextRange") {
            throw new Error(getLabel("alert.textEditing"));
        }
        pastedItems = toItemArray(pastedSelection);
    }

    /**
     * 取り込んだ一時オブジェクトを削除する
     * @returns {void}
     */
    function removePastedItems() {
        for (var i = pastedItems.length - 1; i >= 0; i--) {
            /* カット済みの参照は無効なので無視する / References already cut are invalid */
            try {
                pastedItems[i].remove();
            } catch (e) {}
        }
        pastedItems = [];
    }

    // =========================================
    // RGB値の読み取り / Reading the RGB value
    // =========================================

    /**
     * ページアイテムに含まれる文字列を再帰的に集める
     * @param {PageItem} item - 対象のページアイテム
     * @param {string[]} collectedTexts - 収集先の配列
     * @returns {void}
     */
    function collectTextContents(item, collectedTexts) {
        if (item.typename === "TextFrame") {
            collectedTexts.push(item.contents);
        } else if (item.typename === "GroupItem") {
            for (var i = 0; i < item.pageItems.length; i++) {
                collectTextContents(item.pageItems[i], collectedTexts);
            }
        }
    }

    /**
     * 「204,225,179」形式の文字列をRGB値に変換する
     * @param {string} rgbText - 変換元の文字列
     * @returns {number[]} R・G・Bの3要素
     */
    function parseRgbText(rgbText) {
        var rgbMatch = /^\s*(\d+(?:\.\d+)?)\s*,\s*(\d+(?:\.\d+)?)\s*,\s*(\d+(?:\.\d+)?)\s*$/.exec(rgbText);
        if (!rgbMatch) {
            throw new Error(getLabel("alert.invalidFormat"));
        }
        var parsedValues = [Number(rgbMatch[1]), Number(rgbMatch[2]), Number(rgbMatch[3])];
        for (var i = 0; i < parsedValues.length; i++) {
            if (parsedValues[i] > 255) throw new Error(getLabel("alert.outOfRange"));
        }
        return parsedValues;
    }

    /**
     * クリップボードを2回貼り付けてRGB値を読み取り、一時オブジェクトをカットする
     * @returns {number[]} R・G・Bの3要素
     */
    function readRgbFromClipboard() {
        app.selectTool("Adobe Select Tool");

        /* 1回目は内部クリップボードの更新用。カットせず削除する / The first paste only refreshes the internal clipboard */
        pasteAndCapture();
        removePastedItems();

        /* 2回目で値を読み取る / The second paste is the one that is read */
        pasteAndCapture();
        var collectedTexts = [];
        for (var i = 0; i < pastedItems.length; i++) {
            collectTextContents(pastedItems[i], collectedTexts);
        }
        if (collectedTexts.length !== 1) {
            throw new Error(getLabel("alert.notSingleText"));
        }

        var parsedValues = parseRgbText(collectedTexts[0]);
        /* 値を読み取った後で、貼り付けたオブジェクトだけをカット / Cut only the pasted objects, once the value is read */
        doc.selection = pastedItems;
        app.cut();
        return parsedValues;
    }
})();
