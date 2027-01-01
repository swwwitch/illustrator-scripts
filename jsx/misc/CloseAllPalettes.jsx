#target illustrator
#targetengine "SwwwitchPalettes"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.CloseAllPalettes
Meta-Default-language=ja
Name=常駐パレットをまとめて閉じる
Name[en]=Close every floating palette at once
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.1.7
Tags=misc,その他
X-com.swwwitch-Script-Name=CloseAllPalettes
X-com.swwwitch-Updated=2027-01-01
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CloseAllPalettes.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/CloseAllPalettes.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/CloseAllPalettes.jsx
Description-BEGIN
[ja]
常駐エンジンで動いている各種フローティングパレットをまとめて閉じるユーティリティ。

- `$.global` はエンジンごとに独立しており、Illustrator では外から別エンジンへコードを届ける
  手段が無い（BridgeTalk 本文の `#targetengine` は無視され main で動く）
- そこで対象パレットと同じ共通エンジン `SwwwitchPalettes` で動き、`$.global.<参照名>` を
  直接読んで開いていれば `close()` する
- 共通エンジンへ移行していないパレットは閉じられない（参照が見えない）
- パレット参照は「Window を直接保持」する形式と「{ window: Window } のラッパー」形式の
  両方に対応する
- 対象は PALETTES テーブルで管理
[en]
Closes the floating palettes that run in persistent engines, all at once.
Description-END
SCRIPTMETA-END
*/

/*

### 実行時の要点 / Runtime notes

- 共通エンジンでは IIFE の外の変数・関数がパレット同士で共有される。このスクリプトも
  基本情報（スクリプト情報の部品）以外は IIFE の中に置く

### 対象パレット / Target palettes

AiMemoPalette / AiQuickPrefsPalette / AiTextOutlineRestorePalette / LinkedImageManagerPalette /
UnifiedTypePalette / ImportAndApplyGraphicStylePalette / ArtboardDisplayPresetManagerPalette /
TextCountStatsPalette / SelectionInspectorPalette / ApplyLeadingPerTextFramePalette / TextProcessingPalette /
AiAlignToArtboardPalette / AiSmartRotateViewPalette / AutoKerningPalette / FontPresetPickerPalette / KPTSketchyPalette /
LockHistoryPalette / PathInspectorPalette / QuickTransformPalette / TypeBasicsPalette /
ArtboardNavigatorPalette / LEConvertToShapePalette / AiSmartPathfinderPalette / SmartDistributorPalette /
AiAdjustVerticalGapPalette / DirectPrefsPalette / DocumentFontListSelectorPalette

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
    "Version": "1.1.7",
    "Name": "常駐パレットをまとめて閉じる",
    "X-com.swwwitch-Script-Name": "CloseAllPalettes",
    "X-com.swwwitch-Updated": "2027-01-01",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CloseAllPalettes.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/CloseAllPalettes.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/CloseAllPalettes.jsx"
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
    /* 閉じた結果をまとめてアラート表示するか / Whether to show a summary alert after closing
       true  = 結果を表示 / Show the result
       false = 何も表示しない（サイレント）/ Silent */
    var SHOW_SUMMARY = true;

    // =========================================
    // 対象パレット定義 / Target palette definitions
    // =========================================
    /* name   : 表示用の名前 / Display name
       global : 共通エンジンの $.global に載るパレット参照名 / Palette reference name kept on the shared engine's $.global */
    var PALETTES = [
        { name: "AiMemoPalette", global: "__TextMemoWindow" },
        { name: "AiQuickPrefsPalette", global: "__aiQuickPrefsPalette" },
        { name: "AiTextOutlineRestorePalette", global: "__textOutlineMemoPalette" },
        { name: "LinkedImageManagerPalette", global: "__LIM_paletteWindow" },
        { name: "UnifiedTypePalette", global: "__UnifiedTypePanel" },
        { name: "ImportAndApplyGraphicStylePalette", global: "__importAndApplyGraphicStylePalette" },
        { name: "ArtboardDisplayPresetManagerPalette", global: "__artboardDisplayPresetPalette" },
        { name: "TextCountStatsPalette", global: "__TextCountStatsPalette" },
        { name: "SelectionInspectorPalette", global: "__SelectionInspectorPalette" },
        { name: "ApplyLeadingPerTextFramePalette", global: "__ALPTF_PALETTE__" },
        { name: "TextProcessingPalette", global: "__TextBreakSplitMergePalette" },
        { name: "AiAlignToArtboardPalette", global: "__aiAlignToArtboardWindow" },
        { name: "AiSmartRotateViewPalette", global: "__aiSmartRotateViewPalette" },
        { name: "AutoKerningPalette", global: "__AutoKerningPanel" },
        { name: "FontPresetPickerPalette", global: "__FontPresetPicker" },
        { name: "KPTSketchyPalette", global: "__KPTSketchyPaletteWindow" },
        { name: "LockHistoryPalette", global: "__LockHistoryPaletteWindow" },
        { name: "PathInspectorPalette", global: "__PathInspectorPalette" },
        { name: "QuickTransformPalette", global: "__quickTransformPalette" },
        { name: "TypeBasicsPalette", global: "__typeBasicsPanelInstance" },
        { name: "ArtboardNavigatorPalette", global: "artboardNavigatorWindow" },
        { name: "LEConvertToShapePalette", global: "__fxConvertToShapePalette" },
        { name: "AiSmartPathfinderPalette", global: "__pfPaletteWindow" },
        { name: "SmartDistributorPalette", global: "smartDistributorWindow" },
        { name: "AiAdjustVerticalGapPalette", global: "__aiAdjustVerticalGapPalette" },
        { name: "DirectPrefsPalette", global: "__directPrefsPalette" },
        { name: "DocumentFontListSelectorPalette", global: "__documentFontListSelectorPalette" },
        { name: "FavoriteFontPickerPalette", global: "__FavoriteFontPickerPalette" },
        { name: "ViewTogglePalette", global: "__viewTogglePalette" },
        { name: "SwapNearestItemPalette", global: "__swapNearestItemPalette" },
        { name: "AnotherSymbolPalette", global: "__anotherSymbolPaletteWindow" }
    ];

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

    var LABELS = {
        alert: {
            closedSome: { ja: "個のパレットを閉じました:", en: " palette(s) closed:" }
        }
    };

    var closedNames = []; // 実際に閉じたパレット名 / Names of palettes actually closed

    /**
     * 閉じた結果をまとめて表示する（1 つも閉じなかったときは何も表示しない）
     * @returns {void}
     */
    function showSummary() {
        if (closedNames.length === 0) return;
        alert(closedNames.length + getLabel(LABELS.alert.closedSome) + "\n\n" + closedNames.join("\n"));
    }

    /**
     * $.global のパレット参照を閉じて解放する
     * @param {string} globalName - $.global 上のパレット参照名
     * @returns {boolean} 開いていたパレットを閉じたら true
     */
    function closePalette(globalName) {
        var paletteRef = $.global[globalName];
        if (!paletteRef) return false;
        var wasOpen = false;
        try {
            /* Window を直接保持する形式と { window: Window } のラッパー形式の両対応。古い参照の読み取りも try の中で行う / Accept both a bare Window and a { window: Window } wrapper; read a stale reference inside the try too */
            var paletteWindow = paletteRef.close ? paletteRef : paletteRef.window;
            if (paletteWindow && paletteWindow.visible) {
                wasOpen = true;
                paletteWindow.close();
            }
        } catch (staleReferenceError) {}
        $.global[globalName] = null; // onClose でも解放されるが保険 / onClose also releases it; this is a safety net
        return wasOpen;
    }

    for (var i = 0; i < PALETTES.length; i++) {
        if (closePalette(PALETTES[i].global)) closedNames.push(PALETTES[i].name);
    }

    if (SHOW_SUMMARY) showSummary();

})();
