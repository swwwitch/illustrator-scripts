#target illustrator
#targetengine "RenameArtboardsPlusEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.RenameArtboardsPlus
Meta-Default-language=ja
Name=アートボード名の一括変更
Name[en]=Rename artboards for export
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.3.16
Release-Date=2025-04-20
Tags=artboard,アートボード
X-com.swwwitch-Script-Name=RenameArtboardsPlus
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RenameArtboardsPlus.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RenameArtboardsPlus.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n80f9534bc6fb
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/RenameArtboardsPlus.jsx
Description-BEGIN
[ja]
ファイル名・接頭辞・元のアートボード名・連番・接尾辞を組み合わせて、アートボード名を一括で変更します。
プレビューで結果を確認してから適用でき、よく使う組み合わせはプリセットとして書き出せます。
[en]
Renames the artboards in bulk from a combination of the file name, a prefix, the original name, a sequence number and a suffix.
The result is checked in a preview before it is applied, and a favourite combination can be exported as a preset.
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
    "Version": "1.3.16",
    "Name": "アートボード名の一括変更",
    "X-com.swwwitch-Script-Name": "RenameArtboardsPlus",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RenameArtboardsPlus.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RenameArtboardsPlus.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n80f9534bc6fb",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/RenameArtboardsPlus.jsx"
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

    /* 内蔵プリセット定義（label はローカライズしない固定文字列）。
       ［書き出し］で保存したテキストをそのまま貼り付けて追加できる
       Built-in presets (label is a fixed, non-localized string); paste an exported preset here to add it */
    var BUILTIN_NAMING_PRESETS = [
        {
            label: "ファイル名+連番3",
            useFilename: true,
            prefixSeparator: "-",
            prefix: "",
            nameStyleKey: "none",
            separator: "",
            formatKey: "numeric",
            start: "001",
            increment: "1",
            suffix: ""
        },
        {
            label: "アートボード名と連番",
            useFilename: false,
            prefixSeparator: "-",
            prefix: "",
            nameStyleKey: "name",
            separator: "-",
            formatKey: "numeric",
            start: "1",
            increment: "1",
            suffix: ""
        }
    ];

    /* 連番形式ごとの開始値デフォルト / Default start value per numbering format */
    var DEFAULT_START_VALUES = { numeric: "1", alphaUpper: "A", alphaLower: "a" };

    /* プレビューに表示する最大件数 / Maximum number of preview rows */
    var PREVIEW_MAX_ROWS = 18;

    // =========================================
    // レイアウト / Layout
    // =========================================

    // UIレイアウト（再利用パーツ） / UI layout (reusable)

    /* ウィンドウ・パネルの余白と間隔 / Window & panel margins and spacing */
    var WINDOW_MARGINS = 16;                 /* ウィンドウ外周の余白 / window margin */
    var WINDOW_SPACING = 12;                 /* ウィンドウ内の要素間隔 / window spacing */
    var PANEL_MARGINS  = [16, 20, 16, 12];   /* パネル余白 [左,上,右,下] / panel margins */
    var PANEL_SPACING  = 12;                 /* パネル内の要素間隔 / panel spacing */
    var COLUMN_SPACING = 12;                 /* 2カラムの間隔 / gap between columns */
    var TAB_MARGINS    = [15, 20, 5, 10];    /* タブ余白 [左,上,右,下] / tab margins */

    /**
     * ウィンドウの共通設定
     * @param {Window} targetWindow - 対象のウィンドウ
     * @param {number} [spacing] - 要素間隔（省略時は WINDOW_SPACING）
     * @returns {void}
     */
    function setupWindow(targetWindow, spacing) {
        targetWindow.orientation = "column";
        targetWindow.alignChildren = "fill";
        targetWindow.margins = WINDOW_MARGINS;
        targetWindow.spacing = (typeof spacing === "number") ? spacing : WINDOW_SPACING;
    }

    /**
     * パネルの共通設定（子は幅いっぱい。ボタンは alignment = "left" で広げない）
     * @param {Panel} targetPanel - 対象のパネル
     * @param {number} [spacing] - 要素間隔（省略時は PANEL_SPACING）
     * @returns {void}
     */
    function setupPanel(targetPanel, spacing) {
        targetPanel.orientation = "column";
        targetPanel.alignChildren = ["fill", "top"];
        targetPanel.alignment = "fill";
        targetPanel.margins = PANEL_MARGINS;
        targetPanel.spacing = (typeof spacing === "number") ? spacing : PANEL_SPACING;
    }

    /**
     * タブの共通設定
     * @param {Tab} targetTab - 対象のタブ
     * @param {number} [spacing] - 要素間隔（省略時は変えない）
     * @returns {void}
     */
    function setupTab(targetTab, spacing) {
        targetTab.orientation = "column";
        targetTab.alignChildren = "fill";
        targetTab.margins = TAB_MARGINS;
        if (typeof spacing === "number") targetTab.spacing = spacing;
    }

    /**
     * 横並びの行グループの共通設定（ボタン列など）。
     * alignment と alignChildren を対で指定し、中のボタンが横に伸びたり天地がずれたりしないようにする
     * @param {Group} rowGroup - 対象のグループ
     * @param {string|string[]} [rowAlignment] - 横方向の alignment（省略時は "left"）。配列ならそのまま使う
     * @param {number} [spacing] - 要素間隔（省略時は PANEL_SPACING）
     * @returns {void}
     */
    function setupRow(rowGroup, rowAlignment, spacing) {
        rowGroup.orientation = "row";
        rowGroup.alignment = (rowAlignment instanceof Array) ? rowAlignment : [rowAlignment || "left", "center"];
        rowGroup.alignChildren = ["left", "center"];
        rowGroup.spacing = (typeof spacing === "number") ? spacing : PANEL_SPACING;
    }

    /**
     * ボタンの高さを指定した px だけ詰める（レイアウトが決まったあとに呼ぶ）
     * @param {Button} targetButton - 対象のボタン
     * @param {number} trimPixels - 詰める量（px）
     * @returns {void}
     */
    function trimButtonHeight(targetButton, trimPixels) {
        /* レイアウト前は size が無い / size is not set until the layout runs */
        if (!targetButton.size) return;
        targetButton.size = [targetButton.size.width, targetButton.size.height - trimPixels];
    }

    // UIレイアウト（再利用パーツ）ここまで / End of the reusable UI layout

    var FIELD_SPACING = 6;                   /* 入力欄が並ぶパネル内の間隔 / spacing inside input-heavy panels */

    /* 入力欄の幅（文字数） / Input widths in characters */
    var TEXT_FIELD_CHARACTERS = 16;          /* 接頭辞・接尾辞の文字列 / prefix & suffix text */
    var NUMBER_FIELD_CHARACTERS = 5;         /* 開始番号・増分 / start number & increment */

    /* プレビューパネルの大きさ / Preview panel size */
    var PREVIEW_PANEL_WIDTH = 250;
    var PREVIEW_PANEL_HEIGHT = 440;

    /**
     * ラベル付きパネルを生成する（共通レイアウト適用）
     * @param {Group} parentGroup - 追加先のグループ
     * @param {string} panelTitle - パネル見出し
     * @param {number} [spacing] - 要素間隔（省略時は PANEL_SPACING）
     * @returns {Panel} 追加したパネル
     */
    function addPanel(parentGroup, panelTitle, spacing) {
        var titledPanel = parentGroup.add("panel");
        titledPanel.text = panelTitle;
        setupPanel(titledPanel, spacing);
        return titledPanel;
    }

    // =========================================
    // 定数 / Constants
    // =========================================

    /* 連番形式キー（LABELS.dropdown.numberingFormat のキーを兼ね、dropdown の表示順になる。"none" は連番なし）
       Numbering format keys (also LABELS.dropdown.numberingFormat keys; the array order is the dropdown order) */
    var NUMBERING_FORMAT_KEYS = ["none", "numeric", "alphaUpper", "alphaLower"];

    /* アートボード名スタイルキー（LABELS.dropdown.nameStyle のキーを兼ね、dropdown の表示順になる）
       Artboard name style keys (also LABELS.dropdown.nameStyle keys; the array order is the dropdown order) */
    var ARTBOARD_NAME_STYLE_KEYS = ["none", "number", "name", "numberDashName", "numberUnderscoreName"];

    /* 区切り文字の候補（ラジオボタンの並び順になる）/ Separator choices (the array order is the radio button order) */
    var SEPARATOR_VALUES = ["", "-", "_"];

    /* プリセットに保存する項目（label 以外。書き出し時の並び順になる。書き出したファイルとの互換のためキー名は変えない）
       Preset fields other than label (the array order is the export order; keep the names for exported files) */
    var PRESET_KEYS = [
        "useFilename", "prefixSeparator", "prefix", "nameStyleKey",
        "separator", "formatKey", "start", "increment", "suffix"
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

    /* 日英ラベル定義 / Japanese-English label definitions */
    var LABELS = {
        dialog: {
            title: { ja: "アートボード名の一括設定", en: "Batch Rename Artboards" }
        },
        panel: {
            prefix:  { ja: "接頭辞", en: "Prefix" },
            name:    { ja: "アートボード名と番号", en: "Artboard Name & Number" },
            suffix:  { ja: "接尾辞", en: "Suffix" },
            preset:  { ja: "プリセット", en: "Preset" },
            preview: { ja: "プレビュー", en: "Preview" }
        },
        fieldLabel: {
            fileName:    { ja: "ファイル名", en: "File Name" },
            separator:   { ja: "区切り文字", en: "Separator" },
            string:      { ja: "文字列", en: "String" },
            format:      { ja: "連番形式", en: "Numbering Format" },
            startNumber: { ja: "開始番号", en: "Start Number" },
            increment:   { ja: "増分", en: "Increment" }
        },
        radio: {
            useFileNo:     { ja: "参照しない", en: "Do not use" },
            useFileYes:    { ja: "参照する", en: "Use" },
            separatorNone: { ja: "なし", en: "None" }
        },
        dropdown: {
            nameStyle: {
                none:                 { ja: "なし", en: "None" },
                number:               { ja: "番号", en: "Number" },
                name:                 { ja: "名称", en: "Name" },
                numberDashName:       { ja: "番号-名称", en: "Number-Name" },
                numberUnderscoreName: { ja: "番号_名称", en: "Number_Name" }
            },
            numberingFormat: {
                none:       { ja: "なし", en: "None" },
                numeric:    { ja: "数字", en: "Number" },
                alphaUpper: { ja: "アルファベット（大文字）", en: "Alphabet (Upper)" },
                alphaLower: { ja: "アルファベット（小文字）", en: "Alphabet (Lower)" }
            }
        },
        tooltip: {
            useFile:     { ja: "接頭辞にドキュメントのファイル名（拡張子なし）を使います。", en: "Uses the document file name, without its extension, as the prefix." },
            separator:   { ja: "接頭辞・名前・接尾辞のあいだに入れる文字です。", en: "Character placed between the prefix, the name and the suffix." },
            string:      { ja: "接頭辞／接尾辞として入れる文字列です。", en: "Text used as the prefix or the suffix." },
            nameStyle:   { ja: "アートボード名の本体を、番号・名称・その組み合わせのどれにするかを選びます。", en: "Chooses whether the main part of the name is the number, the name, or a combination." },
            format:      { ja: "連番に使う文字種です。数字のほか、大文字・小文字のアルファベットを選べます。", en: "Which characters the sequence uses: digits, or upper- or lower-case letters." },
            startNumber: { ja: "連番の開始値です。", en: "The number the sequence starts from." },
            increment:   { ja: "連番を1つ進めるときの増分です。", en: "How much the sequence advances each time." },
            preset:      { ja: "保存した設定を読み込みます。", en: "Loads a saved set of settings." },
            exportPreset: { ja: "いまの設定に名前を付けて保存します。", en: "Saves the current settings under a name." }
        },
        preset: {
            none: { ja: "(未選択)", en: "(None)" },
            savePrompt: {
                ja: "プリセットを書き出す場所と名前を指定してください",
                en: "Specify the location and name to export the preset"
            }
        },
        preview: {
            invalid:   { ja: "※数値が正しくありません", en: "※ Invalid number" },
            truncated: { ja: "...（以下省略）", en: "... (more)" }
        },
        button: {
            ok:           { ja: "OK", en: "OK" },
            cancel:       { ja: "キャンセル", en: "Cancel" },
            exportPreset: { ja: "書き出し", en: "Export" }
        },
        alert: {
            title:        { ja: "エラー", en: "Error" },
            exportFailed: { ja: "ファイルを書き込めませんでした。", en: "Could not write the file." },
            exportSuccess: {
                ja: "プリセットを書き出しました：\n",
                en: "Preset exported:\n"
            },
            exportError: {
                ja: "プリセットの保存に失敗しました：\n",
                en: "Failed to save preset:\n"
            },
            generalError: {
                ja: "エラーが発生しました：\n",
                en: "An error occurred:\n"
            },
            invalidInput: {
                ja: "入力内容に誤りがあります。\n正しい数値を指定してください。",
                en: "There is an error in your input.\nPlease enter valid numbers."
            },
            emptyName: {
                ja: "アートボード名が空になります。\n接頭辞・名称・接尾辞・連番のいずれかを指定してください。",
                en: "Artboard name would be empty.\nSpecify at least one of prefix, name, suffix, or numbering."
            }
        }
    };

    /**
     * キー配列をローカライズ済みのドロップダウン項目に変換する
     * @param {string} listName - LABELS.dropdown の中のリスト名
     * @param {string[]} labelKeys - リスト内のキーを表示順に並べた配列
     * @returns {string[]} 表示用ラベルの配列
     */
    function toLabelList(listName, labelKeys) {
        var displayLabels = [];
        for (var i = 0; i < labelKeys.length; i++) displayLabels.push(getLabel("dropdown." + listName + "." + labelKeys[i]));
        return displayLabels;
    }

    // =========================================
    // 補助関数群 / Helper functions
    // =========================================

    /**
     * 数値をゼロ埋めした文字列にする
     * @param {number} value - 対象の数値
     * @param {number} digits - 最低桁数
     * @returns {string} ゼロ埋めした文字列
     */
    function padNumberWithZeros(value, digits) {
        var paddedText = String(value);
        while (paddedText.length < digits) paddedText = "0" + paddedText;
        return paddedText;
    }

    /**
     * 0始まりインデックスからアルファベットラベルを生成する（A, B, ... Z, AA, AB, ...）
     * @param {number} index - 0始まりのインデックス
     * @param {boolean} useLowercase - 小文字で返すかどうか
     * @returns {string} アルファベットラベル
     */
    function buildAlphaLabel(index, useLowercase) {
        var alphaLabel = "";
        while (index >= 0) {
            alphaLabel = String.fromCharCode((index % 26) + 65) + alphaLabel;
            index = Math.floor(index / 26) - 1;
        }
        return useLowercase ? alphaLabel.toLowerCase() : alphaLabel;
    }

    /**
     * アルファベット文字列を1始まりのインデックスに変換する
     * @param {string} alphaText - "A" や "ab" などのアルファベット文字列
     * @returns {number} 1始まりのインデックス（アルファベット以外を含む場合は NaN）
     */
    function getIndexFromAlphaLabel(alphaText) {
        var upperText = alphaText.toUpperCase();
        var alphaIndex = 0;
        for (var i = 0; i < upperText.length; i++) {
            var charCode = upperText.charCodeAt(i);
            if (charCode < 65 || charCode > 90) return NaN;
            alphaIndex = alphaIndex * 26 + (charCode - 64);
        }
        return alphaIndex;
    }

    /**
     * 前後の空白を取り除く（ES3 には String#trim がないため）
     * @param {string} text - 対象の文字列
     * @returns {string} 前後の空白を除いた文字列
     */
    function trimText(text) {
        return String(text).replace(/^\s+|\s+$/g, "");
    }

    /**
     * 数字だけで構成された文字列を整数に変換する（"1あ" のような入力を弾く）
     * @param {string} text - 入力文字列（前後の空白は除去済みであること）
     * @returns {number} 変換した整数、数字以外を含む場合は NaN
     */
    function parseDigitsOnly(text) {
        if (!/^\d+$/.test(text)) return NaN;
        return parseInt(text, 10);
    }

    /**
     * 開始番号の入力文字列からゼロ埋め桁数を求める
     * @param {string} startText - 開始番号の入力文字列（前後の空白は除去済みであること）
     * @returns {number} 数字のみなら文字数、それ以外は 0
     */
    function getPadDigitsFromStartText(startText) {
        return isNaN(parseDigitsOnly(startText)) ? 0 : startText.length;
    }

    /**
     * キー配列から一致するインデックスを返す（ES3 には Array#indexOf がないため）
     * @param {string[]} keys - 検索対象のキー配列
     * @param {string} targetKey - 探すキー
     * @returns {number} 見つかったインデックス、なければ -1
     */
    function findKeyIndex(keys, targetKey) {
        for (var i = 0; i < keys.length; i++) if (keys[i] === targetKey) return i;
        return -1;
    }

    /**
     * ドロップダウンの選択位置に対応するキーを取得する
     * @param {DropDownList} dropdown - 対象のドロップダウン
     * @param {string[]} keys - 表示順に並んだキー配列
     * @returns {string} 選択中のキー
     */
    function getSelectedKey(dropdown, keys) {
        return keys[dropdown.selection.index];
    }

    /**
     * 区切り文字ラジオ群から選択中の区切り文字を取得する
     * @param {Array<RadioButton>} separatorRadios - 区切り文字のラジオボタン群
     * @returns {string} 選択中の区切り文字（未選択なら空文字）
     */
    function getSelectedSeparator(separatorRadios) {
        for (var i = 0; i < separatorRadios.length; i++) {
            if (separatorRadios[i].value) return separatorRadios[i]._separator;
        }
        return "";
    }

    /**
     * 区切り文字の値からラジオボタンの選択状態を設定する
     * @param {Array<RadioButton>} separatorRadios - 区切り文字のラジオボタン群
     * @param {string} separatorValue - 選択したい区切り文字
     * @returns {void}
     */
    function selectSeparatorRadio(separatorRadios, separatorValue) {
        for (var i = 0; i < separatorRadios.length; i++) {
            separatorRadios[i].value = (separatorRadios[i]._separator === separatorValue);
        }
    }

    /**
     * 複数のコントロールに同じイベントハンドラを割り当てる
     * @param {Array<Object>} controls - ScriptUI コントロールの配列
     * @param {string} eventName - "onClick" などのイベント名
     * @param {function} handler - 割り当てるハンドラ
     * @returns {void}
     */
    function bindEventToAll(controls, eventName, handler) {
        for (var i = 0; i < controls.length; i++) controls[i][eventName] = handler;
    }

    /**
     * 複数のコントロールの活性状態をまとめて切り替える
     * @param {Array<Object>} controls - ScriptUI コントロールの配列
     * @param {boolean} isEnabled - 有効にするかどうか
     * @returns {void}
     */
    function setControlsEnabled(controls, isEnabled) {
        for (var i = 0; i < controls.length; i++) controls[i].enabled = isEnabled;
    }

    // =========================================
    // 名前の組み立て / Name building
    // =========================================

    /**
     * アートボード名スタイルに応じた名称部分を組み立てる
     * @param {number} artboardIndex - 0始まりのアートボード番号
     * @param {string} nameStyleKey - ARTBOARD_NAME_STYLE_KEYS のいずれか
     * @param {string[]} originalNames - 変更前のアートボード名
     * @returns {string} 名称部分（スタイルが "none" なら空文字）
     */
    function buildNameSegment(artboardIndex, nameStyleKey, originalNames) {
        var positionNumberText = (artboardIndex + 1).toString();
        var originalName = originalNames[artboardIndex];
        switch (nameStyleKey) {
            case "number": return positionNumberText;
            case "name": return originalName;
            case "numberDashName": return positionNumberText + "-" + originalName;
            case "numberUnderscoreName": return positionNumberText + "_" + originalName;
            default: return "";
        }
    }

    /**
     * リネーム設定一式
     * @typedef {Object} RenameContext
     * @property {boolean} hasNumber - 連番を付けるかどうか
     * @property {boolean} isNumeric - 連番が数字かどうか
     * @property {boolean} isLowerAlpha - 連番が小文字アルファベットかどうか
     * @property {number} startValue - 連番の開始値（アルファベットは1始まりインデックス）
     * @property {number} incrementValue - 連番の増分（数字のときのみ使用）
     * @property {number} padDigits - ゼロ埋め桁数
     * @property {string} nameStyleKey - アートボード名スタイルキー
     * @property {string} composedPrefix - 組み立て済みの接頭辞
     * @property {string} numberSeparator - 名称と連番の間に入れる区切り文字
     * @property {string} suffixText - 接尾辞の文字列
     * @property {boolean} isValid - 入力値が妥当かどうか
     */

    /**
     * 指定インデックスのアートボード名を組み立てる
     * @param {number} artboardIndex - 0始まりのアートボード番号
     * @param {RenameContext} renameContext - リネーム設定
     * @param {string[]} originalNames - 変更前のアートボード名
     * @returns {string} 新しいアートボード名
     */
    function buildArtboardName(artboardIndex, renameContext, originalNames) {
        var nameSegment = buildNameSegment(artboardIndex, renameContext.nameStyleKey, originalNames);
        if (!renameContext.hasNumber) {
            return renameContext.composedPrefix + nameSegment + renameContext.suffixText;
        }
        var offset = renameContext.isNumeric ? artboardIndex * renameContext.incrementValue : artboardIndex;
        var numberValue = renameContext.startValue + offset;
        var numberLabel = renameContext.isNumeric ?
            padNumberWithZeros(numberValue, renameContext.padDigits) :
            buildAlphaLabel(numberValue - 1, renameContext.isLowerAlpha);
        return renameContext.composedPrefix + nameSegment + renameContext.numberSeparator + numberLabel + renameContext.suffixText;
    }

    // =========================================
    // プリセット書き出し / Preset export
    // =========================================

    /**
     * JSリテラルに埋め込めるよう文字列をエスケープする（\ と " のみ。改行はテキストフィールドに入らない想定）
     * @param {string} text - エスケープ対象の文字列
     * @returns {string} エスケープ済みの文字列
     */
    function escapeForJSLiteral(text) {
        return String(text).replace(/\\/g, "\\\\").replace(/"/g, '\\"');
    }

    /**
     * プリセット設定を BUILTIN_NAMING_PRESETS へ直接貼り付けられるテキストに変換する
     * @param {string} presetLabel - プリセット名
     * @param {Object} presetSettings - collectCurrentSettings() が返す設定
     * @returns {string} オブジェクトリテラル形式の文字列
     */
    function serializePreset(presetLabel, presetSettings) {
        var literalFields = ['label: "' + escapeForJSLiteral(presetLabel) + '"'];
        for (var i = 0; i < PRESET_KEYS.length; i++) {
            var presetKey = PRESET_KEYS[i];
            var settingValue = presetSettings[presetKey];
            var literal = (typeof settingValue === "boolean") ? String(settingValue) : '"' + escapeForJSLiteral(settingValue) + '"';
            literalFields.push(presetKey + ": " + literal);
        }
        return "{ " + literalFields.join(", ") + " }";
    }

    /**
     * プリセットをテキストファイルに書き出す
     * @param {Object} presetSettings - collectCurrentSettings() が返す設定
     * @returns {void}
     */
    function exportPresetToFile(presetSettings) {
        var presetFile = File.saveDialog(getLabel("preset.savePrompt"), "*.txt");
        if (!presetFile) return;
        if (presetFile.name.indexOf(".") === -1) presetFile = new File(presetFile.fsName + ".txt");

        var presetLabel = decodeURIComponent(presetFile.name.replace(/\.txt$/i, "")); // 日本語ファイル名もOK / Handles JA filenames
        presetFile.encoding = "UTF-8"; /* 日本語ラベルの文字化けを防ぐ / Keep JA labels readable */
        if (!presetFile.open("w")) {
            alert(getLabel("alert.exportFailed"));
            return;
        }

        var didWrite = presetFile.write(serializePreset(presetLabel, presetSettings));
        presetFile.close();
        if (!didWrite) {
            alert(getLabel("alert.exportError") + presetFile.error);
            return;
        }
        alert(getLabel("alert.exportSuccess") + presetFile.fsName);
    }

    // =========================================
    // UI構築 / UI builders
    // =========================================

    // ダイアログの位置と不透明度（再利用パーツ） / Dialog position and opacity (reusable)

    var DIALOG_OPACITY = 0.98;       /* ダイアログの不透明度 / dialog opacity */
    var DIALOG_AVOID_MARGIN = 60;    /* 選択範囲の推定位置の両側に取る余裕（px）/ margin on each side of the estimated selection (px) */
    var DIALOG_AVOID_MAX_ITEMS = 100; /* 選択範囲を測るオブジェクトの上限 / max items measured for the selection bounds */

    /**
     * ダイアログの不透明度を設定し、前回閉じた位置で開いて、動かした位置を記録するようにする。
     * 開く位置が選択中のオブジェクトに重なりそうなときは、左右の反対側へずらす（Illustrator のみ）。
     * 既存の onShow / onMove / onClose は先に呼んでから、位置の復元・記録を行う。
     * @param {Window} dialog - 対象のダイアログ
     * @param {string} storageKey - 位置を覚えるキー（ふつうは SCRIPT_NAME）
     * @returns {void}
     */
    function prepareDialogWindow(dialog, storageKey) {
        /* 同じダイアログを開き直すときは、選択範囲を測り直すだけにする（ハンドラーを重ねない）
           When the same dialog is shown again, only re-measure the selection (don't stack handlers) */
        if (dialog.dialogWindowState) {
            dialog.dialogWindowState.selectionSpan = getSelectionViewSpan();
            dialog.dialogWindowState.avoidedLocation = null;
            return;
        }
        var locationKey = "__" + storageKey + "_DialogLocation";
        var previousOnShow = dialog.onShow;
        var previousOnMove = dialog.onMove;
        var previousOnClose = dialog.onClose;
        var windowState = {
            selectionSpan: getSelectionViewSpan(), /* 選択範囲は show() の前に測る / measured before show() */
            screenWidth: null,                     /* 最初に開いたときに推定する / estimated on the first show */
            avoidedLocation: null                  /* 避けるためにずらした位置（記録しない）/ location set to avoid the selection (not remembered) */
        };
        dialog.dialogWindowState = windowState;

        dialog.opacity = DIALOG_OPACITY;

        /* 今の位置を記録する / Remember the current location */
        function rememberDialogLocation() {
            var currentLocation = [dialog.location[0], dialog.location[1]];
            var avoidedLocation = windowState.avoidedLocation;
            if (avoidedLocation && currentLocation[0] === avoidedLocation[0] && currentLocation[1] === avoidedLocation[1]) return;
            $.global[locationKey] = currentLocation;
        }

        dialog.onShow = function () {
            /* 最初に開くときの既定の位置は画面の横中央なので、画面の幅を逆算できる。2回目からは前回の位置なので使い回す
               On the first show the default location is centered horizontally, which gives the screen width; reuse it afterwards */
            if (windowState.screenWidth === null) windowState.screenWidth = dialog.location[0] * 2 + dialog.bounds.width;
            if (previousOnShow) previousOnShow.apply(this, arguments);
            /* $.screens は実際の画面の大きさと合わない（Mac で 1280×524 など）ので、画面内かは判定しない
               $.screens does not match the real display (e.g. 1280x524 on a Mac), so no on-screen check */
            var savedLocation = $.global[locationKey];
            if (savedLocation) dialog.location = [savedLocation[0], savedLocation[1]];
            if (windowState.selectionSpan) {
                var avoidLeft = findDialogLeftAvoidingSelection(dialog.location[0], dialog.bounds.width, windowState.screenWidth, windowState.selectionSpan);
                if (avoidLeft !== null) {
                    dialog.location = [avoidLeft, dialog.location[1]];
                    /* 代入後の値で比べる（丸められることがある）/ Compare with the value after assignment, which may be rounded */
                    windowState.avoidedLocation = [dialog.location[0], dialog.location[1]];
                }
            }
        };
        dialog.onMove = function () {
            if (previousOnMove) previousOnMove.apply(this, arguments);
            rememberDialogLocation();
        };
        dialog.onClose = function () {
            rememberDialogLocation();
            /* false を返すと閉じるのを取りやめるので、戻り値は元の onClose のものを返す
               Returning false cancels the close, so pass the original onClose result through */
            if (previousOnClose) return previousOnClose.apply(this, arguments);
        };
    }

    /**
     * 選択中のオブジェクトが、ドキュメントの表示域の左端から画面上で何 px の範囲にあるかを返す。
     * @returns {{left: number, right: number, viewWidth: number}|null} 選択が無い・測れないときは null
     */
    function getSelectionViewSpan() {
        try {
            if (app.name !== "Adobe Illustrator" || !app.documents.length) return null;
            var targetDoc = app.activeDocument;
            var selectedItems = targetDoc.selection;
            /* 文字ツールで文字を選択しているときは TextRange が返り、[0] が無い / Selecting characters with the Type tool returns a TextRange, which has no [0] */
            if (!selectedItems || selectedItems.typename === "TextRange" || !selectedItems.length || !selectedItems[0].visibleBounds) return null;
            var itemCount = Math.min(selectedItems.length, DIALOG_AVOID_MAX_ITEMS);
            var spanLeft = Infinity;
            var spanRight = -Infinity;
            for (var i = 0; i < itemCount; i++) {
                var itemBounds = selectedItems[i].visibleBounds;
                if (itemBounds[0] < spanLeft) spanLeft = itemBounds[0];
                if (itemBounds[2] > spanRight) spanRight = itemBounds[2];
            }
            var activeView = targetDoc.activeView; /* 複数ウィンドウで開いていても今のウィンドウ / the current window even with multiple windows */
            var viewBounds = activeView.bounds;
            var zoom = activeView.zoom;
            var viewWidth = (viewBounds[2] - viewBounds[0]) * zoom;
            /* 表示域の外にはみ出した部分は数えない / Ignore the part outside the view */
            var left = Math.max(0, (spanLeft - viewBounds[0]) * zoom);
            var right = Math.min(viewWidth, (spanRight - viewBounds[0]) * zoom);
            if (right <= left) return null;
            return { left: left, right: right, viewWidth: viewWidth };
        } catch (e) {
            /* テキスト編集中など測れないときは避けない / Do not avoid when it cannot be measured, e.g. while editing text */
            return null;
        }
    }

    /**
     * ダイアログが選択範囲に重なるなら、重ならない左端の位置を返す。
     * 表示域は画面の横中央にあるとみなし、ずれは DIALOG_AVOID_MARGIN で吸収する。
     * @param {number} dialogLeft - 今のダイアログの左端
     * @param {number} dialogWidth - ダイアログの幅
     * @param {number} screenWidth - 画面の幅
     * @param {{left: number, right: number, viewWidth: number}} selectionSpan - getSelectionViewSpan() の結果
     * @returns {number|null} ずらした左端。重ならない・どちらにも収まらないときは null
     */
    function findDialogLeftAvoidingSelection(dialogLeft, dialogWidth, screenWidth, selectionSpan) {
        var viewLeft = (screenWidth - selectionSpan.viewWidth) / 2;
        var avoidLeft = viewLeft + selectionSpan.left - DIALOG_AVOID_MARGIN;
        var avoidRight = viewLeft + selectionSpan.right + DIALOG_AVOID_MARGIN;
        if (dialogLeft + dialogWidth <= avoidLeft || dialogLeft >= avoidRight) return null;

        var leftSideLeft = avoidLeft - dialogWidth;   /* 選択範囲の左に置くとき / placed left of the selection */
        var rightSideLeft = avoidRight;               /* 選択範囲の右に置くとき / placed right of the selection */
        var fitsLeft = leftSideLeft >= 0;
        var fitsRight = rightSideLeft + dialogWidth <= screenWidth;
        /* 選択範囲が画面の右寄りなら左へ、左寄りなら右へ逃がす / Move away from the side the selection leans to */
        var preferLeft = (avoidLeft + avoidRight) / 2 > screenWidth / 2;
        if (preferLeft && fitsLeft) return leftSideLeft;
        if (fitsRight) return rightSideLeft;
        if (fitsLeft) return leftSideLeft;
        return null;
    }

    // ダイアログの位置と不透明度（再利用パーツ）ここまで / End of the reusable dialog position and opacity

    // ボタン行（再利用パーツ） / Button row (reusable)

    var BUTTON_ROW_TOP_MARGIN = 5; /* ボタン行の上の余白 / top margin of the button row */
    var BUTTON_ROW_BOTTOM_MARGIN = 14; /* ボタン行の下の余白。ダイアログの下余白と合わせて約30px（Illustrator 標準のダイアログに合わせる） / bottom margin; with the dialog margin about 30px, like Illustrator's own dialogs */
    var BUTTON_ROW_SPACING = 10;   /* ボタンどうしの間隔 / spacing between buttons */
    var BUTTON_ROW_CENTER_MAX_WIDTH = 240; /* 右のボタンだけの行を中央に置く、ダイアログの内側の最大幅（px、左右の余白を除く）。広いダイアログは右揃え / max inner dialog width (px, margins excluded) that centers a right-only row; wider dialogs keep it right-aligned */

    /**
     * ダイアログ下部のボタン行を作る。
     * 通常は「左のグループ・伸びるスペーサー・右のグループ」、centered なら行そのものを左右中央に置く
     * @param {Window|Group|Panel} parent - 行を足す先（ふつうはダイアログ）
     * @param {Object} [rowOptions] - { centered: true } で左右中央に並べる
     * @returns {{rowGroup: Group, leftGroup: Group|null, rightGroup: Group|null}} 行と左右のグループ（centered のときは左右が null）
     */
    function addButtonRow(parent, rowOptions) {
        var isCentered = !!(rowOptions && rowOptions.centered);
        var btnRowGroup = parent.add("group");
        btnRowGroup.orientation = "row";
        btnRowGroup.margins = [0, BUTTON_ROW_TOP_MARGIN, 0, BUTTON_ROW_BOTTOM_MARGIN];
        btnRowGroup.spacing = BUTTON_ROW_SPACING;

        if (isCentered) {
            btnRowGroup.alignment = ["center", "bottom"];
            btnRowGroup.alignChildren = ["center", "center"];
            return { rowGroup: btnRowGroup, leftGroup: null, rightGroup: null };
        }

        btnRowGroup.alignment = ["fill", "bottom"];

        var btnLeftGroup = btnRowGroup.add("group");
        btnLeftGroup.alignChildren = ["left", "center"];
        btnLeftGroup.spacing = BUTTON_ROW_SPACING;

        /* 余りの幅を吸って、右のグループを右端に寄せる / Absorbs the extra width so the right group sits at the right edge */
        var spacer = btnRowGroup.add("group");
        spacer.alignment = ["fill", "fill"];
        spacer.minimumSize.width = 0;

        var btnRightGroup = btnRowGroup.add("group");
        btnRightGroup.alignChildren = ["right", "center"];
        btnRightGroup.spacing = BUTTON_ROW_SPACING;

        return { rowGroup: btnRowGroup, leftGroup: btnLeftGroup, rightGroup: btnRightGroup };
    }

    /**
     * 左のグループにボタンが無い（右のボタンだけの）行を、ダイアログの幅に合わせて揃える。
     * 内側の幅（左右の余白を除く）が BUTTON_ROW_CENTER_MAX_WIDTH 以下なら左右中央、それより広ければ右揃えのまま。
     * 幅はレイアウトが決まるまで分からないので、ダイアログを表示した時点（show イベント）で判定する。
     * ボタンをすべて足したあと、show() の前に呼ぶ。centered で作った行や、左にボタンがある行はそのまま
     * @param {{rowGroup: Group, leftGroup: Group|null, rightGroup: Group|null}} buttonRow - addButtonRow() の戻り値
     * @returns {void}
     */
    function alignRightOnlyButtonRow(buttonRow) {
        if (!buttonRow.leftGroup || buttonRow.leftGroup.children.length > 0) return;
        var dialogWindow = buttonRow.rowGroup.window;
        dialogWindow.addEventListener("show", function () {
            if (!buttonRow.leftGroup) return;
            var btnRowGroup = buttonRow.rowGroup;
            /* 行の幅＝ダイアログの内側の幅（左右の余白を除く）/ The row spans the dialog's inner width (margins excluded) */
            if (!btnRowGroup.size || btnRowGroup.size.width > BUTTON_ROW_CENTER_MAX_WIDTH) return;
            /* 左のグループとスペーサーを外し、右のグループだけを中央に置く / Drop the left group and the spacer so only the right group remains, centered */
            btnRowGroup.remove(buttonRow.leftGroup);
            btnRowGroup.remove(btnRowGroup.children[0]); /* 左のグループを外すと先頭はスペーサー / the spacer is first once the left group is gone */
            btnRowGroup.alignment = ["center", "bottom"];
            btnRowGroup.alignChildren = ["center", "center"];
            buttonRow.leftGroup = null;
            dialogWindow.layout.layout(true);
        });
    }

    // ボタン行（再利用パーツ）ここまで / End of the reusable button row

    // UI の明暗（再利用パーツ） / UI theme (reusable)

    /**
     * UI がダークテーマかどうかを判定する（Illustrator は uiBrightness、InDesign は uiBrightnessPreference）
     * @returns {boolean} ダークなら true。取得できない環境では false（明るいUI扱い）
     */
    function isDarkUI() {
        try {
            if (app.preferences && app.preferences.getRealPreference) {
                return app.preferences.getRealPreference("uiBrightness") <= 0.5; /* Illustrator */
            }
            return app.generalPreferences.uiBrightnessPreference <= 0.5; /* InDesign */
        } catch (e) {
            return false;
        }
    }

    // UI の明暗（再利用パーツ）ここまで / End of the reusable UI theme

    // バージョン表示（再利用パーツ） / Version footer (reusable)

    var VERSION_FOOTER_TOP_MARGIN = 4;    /* バージョンの行の上に足す余白（px。ウィンドウの間隔に足す）/ extra space above the version row, added to the window spacing */
    var VERSION_FOOTER_BOTTOM_MARGIN = 8; /* バージョンの行の下の余白（px。ウィンドウの下余白をこの値にする）/ space below the version row (replaces the window's bottom margin) */
    var VERSION_FOOTER_PIXEL_SIZE = 1;    /* ドット1つの大きさ（px）/ size of one dot (px) */
    var VERSION_FOOTER_LETTER_GAP = 1;    /* 字の間（ドット）/ gap between glyphs (dots) */
    var VERSION_FOOTER_BRAND = "DTP Transit"; /* 右下に出す名前（字形にある文字だけ）/ name shown at the bottom right (glyph characters only) */
    var VERSION_FOOTER_COLOR = isDarkUI() ? [0.45, 0.45, 0.45, 1] : [0.62, 0.62, 0.62, 1]; /* 文字の色（ディム表示に近い灰色）/ text color, a gray close to the dimmed look */

    /* 字形：Sigi 7px Regular（Rasmus Andersson、CC0。https://github.com/rsms/sigi-pixel-font）の大文字・数字・「. - _ +」・空白を
       9 行のドット（# が点。上7行が大文字の高さ、下2行は小文字の下に出る部分）に写したもの。Sigi に小文字が無いので、a〜z は同じ大きさで描き足した。I は l と見分けるよう上下に横棒を足した
       / Glyphs: uppercase, digits, ". - _ +" and space from Sigi 7px Regular by Rasmus Andersson (CC0, https://github.com/rsms/sigi-pixel-font),
         nine rows each ("#" is a dot; seven rows of cap height plus two for descenders). Sigi has no lowercase, so a-z were drawn to match. I has top and bottom bars to tell it from l */
    var VERSION_FOOTER_GLYPH_HEIGHT = 9;  /* 字の高さ（ドット。下2行は g・j・p・q・y の下に出る部分）/ glyph height (dots), including two descender rows */
    var VERSION_FOOTER_GLYPHS = {
        "A": [".###.", "#...#", "#...#", "#####", "#...#", "#...#", "#...#", ".....", "....."],
        "B": ["####.", "#...#", "#...#", "####.", "#...#", "#...#", "####.", ".....", "....."],
        "C": [".###.", "#...#", "#....", "#....", "#....", "#...#", ".###.", ".....", "....."],
        "D": ["####.", "#...#", "#...#", "#...#", "#...#", "#...#", "####.", ".....", "....."],
        "E": ["#####", "#....", "#....", "####.", "#....", "#....", "#####", ".....", "....."],
        "F": ["#####", "#....", "#....", "####.", "#....", "#....", "#....", ".....", "....."],
        "G": [".###.", "#...#", "#....", "#..##", "#...#", "#...#", ".###.", ".....", "....."],
        "H": ["#...#", "#...#", "#...#", "#####", "#...#", "#...#", "#...#", ".....", "....."],
        "I": ["###", ".#.", ".#.", ".#.", ".#.", ".#.", "###", "...", "..."],
        "J": ["....#", "....#", "....#", "....#", "....#", "#...#", ".###.", ".....", "....."],
        "K": ["#...#", "#..#.", "#.#..", "##...", "#.#..", "#..#.", "#...#", ".....", "....."],
        "L": ["#...", "#...", "#...", "#...", "#...", "#...", "####", "....", "...."],
        "M": ["#...#", "##.##", "#.#.#", "#...#", "#...#", "#...#", "#...#", ".....", "....."],
        "N": ["#...#", "#...#", "##..#", "#.#.#", "#..##", "#...#", "#...#", ".....", "....."],
        "O": [".###.", "#...#", "#...#", "#...#", "#...#", "#...#", ".###.", ".....", "....."],
        "P": ["####.", "#...#", "#...#", "####.", "#....", "#....", "#....", ".....", "....."],
        "Q": [".###.", "#...#", "#...#", "#...#", "#...#", "#..##", ".####", ".....", "....."],
        "R": ["####.", "#...#", "#...#", "####.", "#.#..", "#..#.", "#...#", ".....", "....."],
        "S": [".###.", "#...#", "#....", ".###.", "....#", "#...#", ".###.", ".....", "....."],
        "T": ["#####", "..#..", "..#..", "..#..", "..#..", "..#..", "..#..", ".....", "....."],
        "U": ["#...#", "#...#", "#...#", "#...#", "#...#", "#...#", ".###.", ".....", "....."],
        "V": ["#...#", "#...#", "#...#", ".#.#.", ".#.#.", "..#..", "..#..", ".....", "....."],
        "W": ["#..#..#", "#..#..#", "#..#..#", "#..#..#", "#..#..#", "#..#..#", ".##.##.", ".......", "......."],
        "X": ["#...#", "#...#", ".#.#.", "..#..", ".#.#.", "#...#", "#...#", ".....", "....."],
        "Y": ["#...#", "#...#", ".#.#.", "..#..", "..#..", "..#..", "..#..", ".....", "....."],
        "Z": ["#####", "....#", "...#.", "..#..", ".#...", "#....", "#####", ".....", "....."],
        "a": ["....", "....", ".##.", "...#", ".###", "#..#", ".###", "....", "...."],
        "b": ["#...", "#...", "###.", "#..#", "#..#", "#..#", "###.", "....", "...."],
        "c": ["....", "....", ".###", "#...", "#...", "#...", ".###", "....", "...."],
        "d": ["...#", "...#", ".###", "#..#", "#..#", "#..#", ".###", "....", "...."],
        "e": ["....", "....", ".##.", "#..#", "####", "#...", ".###", "....", "...."],
        "f": ["..#", ".#.", "###", ".#.", ".#.", ".#.", ".#.", "...", "..."],
        "g": ["....", "....", ".###", "#..#", "#..#", "#..#", ".###", "...#", "###."],
        "h": ["#...", "#...", "###.", "#..#", "#..#", "#..#", "#..#", "....", "...."],
        "i": ["#", ".", "#", "#", "#", "#", "#", ".", "."],
        "j": [".#", "..", ".#", ".#", ".#", ".#", ".#", ".#", "#."],
        "k": ["#...", "#...", "#..#", "#.#.", "##..", "#.#.", "#..#", "....", "...."],
        "l": ["#.", "#.", "#.", "#.", "#.", "#.", ".#", "..", ".."],
        "m": [".....", ".....", "####.", "#.#.#", "#.#.#", "#.#.#", "#.#.#", ".....", "....."],
        "n": ["....", "....", "###.", "#..#", "#..#", "#..#", "#..#", "....", "...."],
        "o": ["....", "....", ".##.", "#..#", "#..#", "#..#", ".##.", "....", "...."],
        "p": ["....", "....", "###.", "#..#", "#..#", "#..#", "###.", "#...", "#..."],
        "q": ["....", "....", ".###", "#..#", "#..#", "#..#", ".###", "...#", "...#"],
        "r": ["...", "...", "#.#", "##.", "#..", "#..", "#..", "...", "..."],
        "s": ["....", "....", ".###", "#...", ".##.", "...#", "###.", "....", "...."],
        "t": ["...", ".#.", "###", ".#.", ".#.", ".#.", ".##", "...", "..."],
        "u": ["....", "....", "#..#", "#..#", "#..#", "#..#", ".###", "....", "...."],
        "v": [".....", ".....", "#...#", "#...#", ".#.#.", ".#.#.", "..#..", ".....", "....."],
        "w": [".....", ".....", "#...#", "#...#", "#.#.#", "#.#.#", ".#.#.", ".....", "....."],
        "x": ["....", "....", "#..#", "#..#", ".##.", "#..#", "#..#", "....", "...."],
        "y": ["....", "....", "#..#", "#..#", "#..#", "#..#", ".###", "...#", "###."],
        "z": ["....", "....", "####", "...#", ".##.", "#...", "####", "....", "...."],
        "0": [".###.", "#...#", "#...#", "#...#", "#...#", "#...#", ".###.", ".....", "....."],
        "1": [".#.", "##.", ".#.", ".#.", ".#.", ".#.", "###", "...", "..."],
        "2": [".###.", "#...#", "....#", "...#.", "..#..", ".#...", "#####", ".....", "....."],
        "3": [".###.", "#...#", "....#", "..##.", "....#", "#...#", ".###.", ".....", "....."],
        "4": ["...#.", "..##.", ".#.#.", "#..#.", "#####", "...#.", "...#.", ".....", "....."],
        "5": ["#####", "#....", "####.", "....#", "....#", "#...#", ".###.", ".....", "....."],
        "6": [".###.", "#...#", "#....", "####.", "#...#", "#...#", ".###.", ".....", "....."],
        "7": ["#####", "....#", "....#", "...#.", "...#.", "..#..", "..#..", ".....", "....."],
        "8": [".###.", "#...#", "#...#", ".###.", "#...#", "#...#", ".###.", ".....", "....."],
        "9": [".###.", "#...#", "#...#", ".####", "....#", "#...#", ".###.", ".....", "....."],
        ".": [".", ".", ".", ".", ".", ".", "#", ".", "."],
        "-": ["...", "...", "...", "###", "...", "...", "...", "...", "..."],
        "_": ["....", "....", "....", "....", "....", "....", "####", "....", "...."],
        "+": [".....", "..#..", "..#..", "#####", "..#..", "..#..", ".....", ".....", "....."],
        " ": ["...", "...", "...", "...", "...", "...", "...", "...", "..."]
    };

    /**
     * ウィンドウの下端の左にスクリプト名とバージョン（SCRIPT_NAME・SCRIPTMETA の Version）、右に VERSION_FOOTER_BRAND を小さく薄く入れる。部品をすべて足したあと、show() の直前に呼ぶ。
     * 直前の行（ボタン行など）の下余白を 0 にし、ウィンドウの下余白を VERSION_FOOTER_BOTTOM_MARGIN にする。
     * InDesign の ScriptUI は文字サイズの指定を無視するので、onDraw でドットを並べて描く（UITheme の isDarkUI() を使う）
     * @param {Window} targetWindow - ダイアログまたはパレット（縦並び）
     * @returns {Group|null} バージョンを描くグループ。すでに足してあれば null
     */
    function addVersionFooter(targetWindow) {
        if (targetWindow.versionFooter) return null;

        /* ボタン行の下余白（BUTTON_ROW_BOTTOM_MARGIN）は、この行が引き受ける / this row takes over the button row's bottom margin */
        var lastChild = targetWindow.children[targetWindow.children.length - 1];
        if (lastChild && lastChild.type === "group") {
            var rowMargins = lastChild.margins;
            lastChild.margins = [rowMargins[0], rowMargins[1], rowMargins[2], 0];
        }
        var windowMargins = targetWindow.margins;
        targetWindow.margins = [windowMargins[0], windowMargins[1], windowMargins[2], VERSION_FOOTER_BOTTOM_MARGIN];

        var footerGroup = targetWindow.add("group");
        footerGroup.orientation = "row";
        footerGroup.alignment = ["fill", "bottom"];
        footerGroup.alignChildren = ["left", "center"];
        footerGroup.margins = [0, VERSION_FOOTER_TOP_MARGIN, 0, 0];

        /* 左は「スクリプト名 バージョン」。字形に無い文字（日本語など）を含む名前や、幅が足りないときはバージョンだけ。
           左の欄は余りの幅まで伸ばし、ダイアログの幅はバージョンの分しか求めない（名前でダイアログを広げない）
           / Left: "script name version", or just the version when the name has characters without glyphs (e.g. Japanese)
             or does not fit. The left area takes the extra width and only asks for the version's width, so the name never widens the dialog */
        var versionText = getVersionInfoValue("version");
        var leftCandidates = [versionText];
        if (typeof SCRIPT_NAME === "string" && hasVersionFooterGlyphs(SCRIPT_NAME)) leftCandidates.unshift(SCRIPT_NAME + " " + versionText);
        var versionCanvas = addVersionFooterCanvas(footerGroup, leftCandidates);
        versionCanvas.alignment = ["fill", "center"];
        bindVersionInfoClick(versionCanvas); /* クリックで「このスクリプトについて」を開く / click opens About This Script */
        var brandCanvas = addVersionFooterCanvas(footerGroup, [VERSION_FOOTER_BRAND]);
        brandCanvas.alignment = ["right", "center"];
        brandCanvas.maximumSize = brandCanvas.preferredSize;
        targetWindow.versionFooter = footerGroup;
        return versionCanvas;
    }

    /**
     * 文字列のすべての文字に字形があるかを返す
     * @param {string} dotText - 文字列
     * @returns {boolean} すべてあれば true
     */
    function hasVersionFooterGlyphs(dotText) {
        for (var i = 0; i < dotText.length; i++) {
            if (!VERSION_FOOTER_GLYPHS.hasOwnProperty(dotText.charAt(i))) return false;
        }
        return dotText.length > 0;
    }

    /**
     * ドットで文字列を描くグループを足す。候補のうち、欄の幅に収まる最初のものを描く
     * @param {Group} parentGroup - 足す先
     * @param {string[]} dotTexts - 描く文字列の候補（長い順。いちばん短いものの幅を欄の幅として求める）
     * @returns {Group} 描くグループ
     */
    function addVersionFooterCanvas(parentGroup, dotTexts) {
        var dotCanvas = parentGroup.add("group");
        var shortestText = dotTexts[dotTexts.length - 1];
        dotCanvas.preferredSize = [measureVersionFooterDots(shortestText) * VERSION_FOOTER_PIXEL_SIZE, VERSION_FOOTER_GLYPH_HEIGHT * VERSION_FOOTER_PIXEL_SIZE];
        dotCanvas.helpTip = dotTexts[0];
        dotCanvas.onDraw = function () {
            var availableWidth = this.size ? this.size.width : 0;
            var drawText = shortestText;
            for (var i = 0; i < dotTexts.length; i++) {
                if (measureVersionFooterDots(dotTexts[i]) * VERSION_FOOTER_PIXEL_SIZE <= availableWidth) {
                    drawText = dotTexts[i];
                    break;
                }
            }
            drawVersionFooterDots(this.graphics, drawText);
        };
        return dotCanvas;
    }

    /**
     * 文字列の幅をドットの数で返す（字形に無い文字は数えない）
     * @param {string} versionText - 文字列
     * @returns {number} 幅（ドット）
     */
    function measureVersionFooterDots(versionText) {
        var dotCount = 0;
        for (var i = 0; i < versionText.length; i++) {
            var glyphRows = VERSION_FOOTER_GLYPHS[versionText.charAt(i)];
            if (!glyphRows) continue;
            if (dotCount > 0) dotCount += VERSION_FOOTER_LETTER_GAP;
            dotCount += glyphRows[0].length;
        }
        return dotCount;
    }

    /**
     * 文字列をドットで描く。横に続くドットは1つの四角にまとめて塗る
     * @param {ScriptUIGraphics} canvasGraphics - 描く先の graphics
     * @param {string} versionText - 文字列
     * @returns {void}
     */
    function drawVersionFooterDots(canvasGraphics, versionText) {
        var footerBrush = canvasGraphics.newBrush(canvasGraphics.BrushType.SOLID_COLOR, VERSION_FOOTER_COLOR);
        var dotSize = VERSION_FOOTER_PIXEL_SIZE;
        var cursorDots = 0;
        canvasGraphics.newPath();
        for (var i = 0; i < versionText.length; i++) {
            var glyphRows = VERSION_FOOTER_GLYPHS[versionText.charAt(i)];
            if (!glyphRows) continue;
            if (cursorDots > 0) cursorDots += VERSION_FOOTER_LETTER_GAP;
            for (var row = 0; row < glyphRows.length; row++) {
                var rowText = glyphRows[row];
                var runStart = -1;
                for (var col = 0; col <= rowText.length; col++) {
                    var isDot = col < rowText.length && rowText.charAt(col) === "#";
                    if (isDot && runStart < 0) runStart = col;
                    if (!isDot && runStart >= 0) {
                        canvasGraphics.rectPath((cursorDots + runStart) * dotSize, row * dotSize, (col - runStart) * dotSize, dotSize);
                        runStart = -1;
                    }
                }
            }
            cursorDots += glyphRows[0].length;
        }
        canvasGraphics.fillPath(footerBrush);
    }

    // -----------------------------------------
    // このスクリプトについて / About this script
    // -----------------------------------------
    /* 左下のスクリプト名・バージョンをクリックすると開く。SCRIPTMETA の項目を getScriptMetaValue() で直接読み（スクリプト情報の部品）、
       この部品だけで動くよう、文言（VERSION_INFO_LABELS）とレイアウトの値も部品の中に持つ
       Opened by clicking the name and version at the bottom left. Reads the SCRIPTMETA fields directly with getScriptMetaValue(),
       and keeps its own labels and layout values so the part works on its own */

    var VERSION_INFO_LANG = (String($.locale || "").indexOf("ja") === 0) ? "ja" : "en"; /* 文言の言語 / label language */
    var VERSION_INFO_IS_INDESIGN = (String(app.name).indexOf("InDesign") >= 0);         /* InDesign で動いているか / running in InDesign */
    /* 実行中のスクリプトのファイル。ボタンを押すころには $.fileName が別のものを指すことがあるので、読み込んだ時点で控える
       The running script file, captured at load time; $.fileName may point elsewhere by the time the button is clicked */
    var VERSION_INFO_SCRIPT_FILE = new File($.fileName);
    var VERSION_INFO_REVEAL_APP_PATH = "/Applications/RevealInFinder.app";   /* Finder で選択表示する補助アプリ / helper app that reveals a file in the Finder */
    var VERSION_INFO_REVEAL_PATH_FILE = "/tmp/illustrator_reveal_path.txt";  /* 補助アプリが読むパス（アプリの旧名のまま。変えると読めない）/ path the helper reads (keeps the app's old name) */
    var VERSION_INFO_FILE_VIEWER_APP_PATH = "/Applications/OpenInFileViewer.app";   /* Path Finder が起動中なら Path Finder、そうでなければ Finder で選択表示する補助アプリ / helper app that reveals a file in Path Finder when it is running, otherwise in the Finder */
    var VERSION_INFO_FILE_VIEWER_PATH_FILE = "/tmp/open_in_file_viewer_path.txt"; /* OpenInFileViewer.app が読むパス / path the helper reads */

    var VERSION_INFO_WINDOW_MARGINS = 16;               /* ウィンドウの余白 / window margin */
    var VERSION_INFO_WINDOW_SPACING = 12;               /* ウィンドウ内の間隔 / window spacing */
    var VERSION_INFO_PANEL_MARGINS = [16, 20, 16, 12];  /* パネルの余白 [左,上,右,下] / panel margins */
    var VERSION_INFO_ROW_SPACING = 6;                   /* 項目名と値の間隔 / gap between a label and its value */
    var VERSION_INFO_BUTTON_SPACING = 10;               /* ボタンどうしの間隔 / gap between buttons */
    var VERSION_INFO_BUTTON_ROW_MARGINS = [0, 5, 0, 14]; /* ボタン行の余白（Illustrator 標準のダイアログに合わせる）/ button row margins */
    var VERSION_INFO_COPY_BUTTON_SIZE = 22;             /* コピーボタンの一辺 / copy button size */
    /* コピーボタンの配色。∧∨（ステップボタン）と同じく、背景に重ねる半透明 / Copy button colors, translucent overlays like the stepper */
    var VERSION_INFO_COPY_FILL_COLOR    = isDarkUI() ? [0, 0, 0, 0.10] : [1, 1, 1, 0.50]; /* 地 / background */
    var VERSION_INFO_COPY_FRAME_COLOR   = isDarkUI() ? [1, 1, 1, 0.12] : [0, 0, 0, 0.15]; /* 枠線 / frame */
    var VERSION_INFO_COPY_PRESSED_COLOR = isDarkUI() ? [1, 1, 1, 0.12] : [0, 0, 0, 0.13]; /* 押下中 / pressed */
    var VERSION_INFO_COPY_ICON_COLOR    = isDarkUI() ? [1, 1, 1, 0.85] : [0, 0, 0, 0.70]; /* アイコン / icon */

    var VERSION_INFO_LABELS = {
        dialog: {
            title: { ja: "このスクリプトについて", en: "About This Script" }
        },
        panel: {
            generalInfo: { ja: "基本情報", en: "General" },
            links: { ja: "リンク", en: "Links" }
        },
        fieldLabel: {
            scriptName: { ja: "スクリプト名", en: "Script Name" },
            scriptFeature: { ja: "機能", en: "Feature" },
            scriptVersion: { ja: "バージョン", en: "Version" }
        },
        button: {
            openReadme: { ja: "README", en: "README" },
            openSourceCode: { ja: "ソースコード", en: "Source Code" },
            openArticle: { ja: "記事（note）", en: "Article (note)" },
            revealInFinder: { ja: "Finder に表示", en: "Show in Finder" },
            revealInExplorer: { ja: "エクスプローラーに表示", en: "Show in Explorer" },
            close: { ja: "閉じる", en: "Close" }
        },
        tooltip: {
            versionInfo: { ja: "クリックで、このスクリプトについての情報を表示", en: "Click for info about this script" },
            copyScriptName: { ja: "スクリプト名をコピー", en: "Copy Script Name" }
        },
        alert: {
            copyFailed: { ja: "スクリプト名をコピーできませんでした。", en: "Could not copy the script name." }
        }
    };

    /**
     * VERSION_INFO_LABELS の文言を今の言語で返す
     * @param {Object} labelEntry - { ja, en }
     * @returns {string} 文言
     */
    function getVersionInfoLabel(labelEntry) {
        return labelEntry[VERSION_INFO_LANG] || labelEntry.en;
    }

    /**
     * 「このスクリプトについて」とフッターに出す値を返す。SCRIPTMETA の項目を getScriptMetaValue() で直接読み、名前は SCRIPT_NAME。
     * getScriptMetaValue() が無いスクリプトは従来の SCRIPT_* を typeof で読む（未定義でも例外にならない）
     * @param {string} variableKey - "name" / "version" / "feature" / "readme" / "source" / "article"
     * @returns {string} 値（バージョンは「v1.2.0」の形）。無ければ空文字
     */
    function getVersionInfoValue(variableKey) {
        var infoValue = "";
        if (variableKey === "name") {
            infoValue = (typeof SCRIPT_NAME !== "undefined") ? SCRIPT_NAME : "";
        } else if (typeof getScriptMetaValue === "function") {
            var isJapanese = (VERSION_INFO_LANG === "ja");
            if (variableKey === "version") infoValue = getScriptMetaValue("Version") ? "v" + getScriptMetaValue("Version") : "";
            else if (variableKey === "feature") infoValue = getScriptMetaValue("Name");
            else if (variableKey === "readme") infoValue = getScriptMetaValue(isJapanese ? "X-com.swwwitch-README-JA" : "X-com.swwwitch-README-EN");
            else if (variableKey === "source") infoValue = getScriptMetaValue("X-com.swwwitch-Source-URL");
            else if (variableKey === "article") infoValue = getScriptMetaValue("X-com.swwwitch-Article-URL");
        } else {
            if (variableKey === "version") infoValue = (typeof SCRIPT_VERSION !== "undefined") ? SCRIPT_VERSION : "";
            else if (variableKey === "feature") infoValue = (typeof SCRIPT_DESCRIPTION_JA !== "undefined") ? SCRIPT_DESCRIPTION_JA : "";
            else if (variableKey === "readme") {
                if (VERSION_INFO_LANG === "ja") infoValue = (typeof SCRIPT_README_JA !== "undefined") ? SCRIPT_README_JA : "";
                else infoValue = (typeof SCRIPT_README_EN !== "undefined") ? SCRIPT_README_EN : "";
            }
            else if (variableKey === "source") infoValue = (typeof SCRIPT_SOURCE_URL !== "undefined") ? SCRIPT_SOURCE_URL : "";
            else if (variableKey === "article") infoValue = (typeof SCRIPT_ARTICLE_URL !== "undefined") ? SCRIPT_ARTICLE_URL : "";
        }
        return (infoValue === undefined || infoValue === null) ? "" : String(infoValue);
    }

    /**
     * 左下のスクリプト名・バージョンをクリックしたら、「このスクリプトについて」のダイアログを開くようにする
     * @param {Group} versionCanvas - addVersionFooterCanvas() で作った左の欄
     * @returns {void}
     */
    function bindVersionInfoClick(versionCanvas) {
        versionCanvas.helpTip = getVersionInfoLabel(VERSION_INFO_LABELS.tooltip.versionInfo);
        /* mousedown で開くと、離したときのイベントが閉じたあとの欄に届くので mouseup で開く
           Open on mouseup so the release does not land on the footer after the dialog closes */
        versionCanvas.addEventListener("mouseup", function () {
            showVersionInfoDialog(versionCanvas.window.type === "palette");
        });
    }

    /**
     * 「このスクリプトについて」のダイアログを開く。スクリプト名（コピーボタン付き）・機能・バージョンの［基本情報］パネル、
     * README・ソースコード・記事を開く［リンク］パネル、［Finder に表示］［閉じる］を並べる
     * @param {boolean} isFromPalette - 常駐パレットから開いたなら true（Illustrator のコピーを BridgeTalk 経由にする）
     * @returns {void}
     */
    function showVersionInfoDialog(isFromPalette) {
        var infoDialog = new Window("dialog", getVersionInfoLabel(VERSION_INFO_LABELS.dialog.title));
        infoDialog.orientation = "column";
        infoDialog.alignChildren = "fill";
        infoDialog.margins = VERSION_INFO_WINDOW_MARGINS;
        infoDialog.spacing = VERSION_INFO_WINDOW_SPACING;

        var infoPanel = addVersionInfoPanel(infoDialog, VERSION_INFO_LABELS.panel.generalInfo);
        /* コピーボタンはスクリプト名だけ / Only the script name gets a copy button */
        addVersionInfoRow(infoPanel, VERSION_INFO_LABELS.fieldLabel.scriptName, getVersionInfoValue("name"), isFromPalette);
        /* 機能は README の見出しで日本語だけなので、日本語の画面だけに出す / The feature is the Japanese README title, shown only in the Japanese UI */
        if (VERSION_INFO_LANG === "ja" && getVersionInfoValue("feature") !== "") {
            addVersionInfoRow(infoPanel, VERSION_INFO_LABELS.fieldLabel.scriptFeature, getVersionInfoValue("feature"), null);
        }
        addVersionInfoRow(infoPanel, VERSION_INFO_LABELS.fieldLabel.scriptVersion, getVersionInfoValue("version"), null);
        alignVersionInfoLabels(infoPanel);

        /* URL が無いボタンはディム表示にして、並びはスクリプトごとに変えない / Dim buttons without a URL; keep the same buttons everywhere */
        var linksPanel = addVersionInfoPanel(infoDialog, VERSION_INFO_LABELS.panel.links);
        var linkButtonRow = linksPanel.add("group");
        linkButtonRow.orientation = "row";
        linkButtonRow.alignment = ["left", "center"];
        linkButtonRow.alignChildren = ["left", "center"];
        linkButtonRow.spacing = VERSION_INFO_BUTTON_SPACING;
        addVersionInfoLinkButton(infoDialog, linkButtonRow, VERSION_INFO_LABELS.button.openReadme, getVersionInfoValue("readme"));
        addVersionInfoLinkButton(infoDialog, linkButtonRow, VERSION_INFO_LABELS.button.openSourceCode, getVersionInfoValue("source"));
        addVersionInfoLinkButton(infoDialog, linkButtonRow, VERSION_INFO_LABELS.button.openArticle, getVersionInfoValue("article"));

        /* ボタン行：左に［Finder に表示］、右に［閉じる］ / Button row: Show in Finder at the left, Close at the right */
        var buttonRow = infoDialog.add("group");
        buttonRow.orientation = "row";
        buttonRow.alignment = ["fill", "bottom"];
        buttonRow.alignChildren = ["left", "center"];
        buttonRow.margins = VERSION_INFO_BUTTON_ROW_MARGINS;
        buttonRow.spacing = VERSION_INFO_BUTTON_SPACING;
        var revealLabel = (File.fs === "Windows") ? VERSION_INFO_LABELS.button.revealInExplorer : VERSION_INFO_LABELS.button.revealInFinder;
        var revealButton = buttonRow.add("button", undefined, getVersionInfoLabel(revealLabel));
        if (VERSION_INFO_SCRIPT_FILE.exists) {
            revealButton.helpTip = VERSION_INFO_SCRIPT_FILE.fsName;
            revealButton.onClick = function () {
                revealVersionInfoScriptFile(VERSION_INFO_SCRIPT_FILE);
                infoDialog.close();
            };
        } else {
            revealButton.enabled = false;
        }
        /* 余りの幅を吸って、［閉じる］を右端に寄せる / Absorbs the extra width so Close sits at the right edge */
        var buttonSpacer = buttonRow.add("group");
        buttonSpacer.alignment = ["fill", "fill"];
        buttonSpacer.minimumSize.width = 0;
        var closeButton = buttonRow.add("button", undefined, getVersionInfoLabel(VERSION_INFO_LABELS.button.close), { name: "ok" });
        closeButton.alignment = ["right", "center"];
        /* return でも esc でも閉じる / Close with both Return and Esc */
        infoDialog.defaultElement = closeButton;
        infoDialog.cancelElement = closeButton;
        infoDialog.onShow = function () {
            pinVersionInfoCopyButton(infoPanel);
        };
        infoDialog.show();
    }

    /**
     * 「このスクリプトについて」のダイアログにパネルを足す
     * @param {Window} infoDialog - 足す先のダイアログ
     * @param {Object} titleEntry - パネル名の文言 { ja, en }
     * @returns {Panel} パネル
     */
    function addVersionInfoPanel(infoDialog, titleEntry) {
        var infoPanel = infoDialog.add("panel", undefined, getVersionInfoLabel(titleEntry));
        infoPanel.orientation = "column";
        infoPanel.alignChildren = ["fill", "top"];
        infoPanel.alignment = "fill";
        infoPanel.margins = VERSION_INFO_PANEL_MARGINS;
        infoPanel.spacing = VERSION_INFO_WINDOW_SPACING;
        return infoPanel;
    }

    /**
     * ［基本情報］パネルに「項目名 : 値」の1行を足す（値は見せるだけなので statictext）
     * @param {Panel} infoPanel - 足す先のパネル
     * @param {Object} labelEntry - 項目名の文言 { ja, en }
     * @param {string} valueText - 表示する値
     * @param {boolean|null} copyFromPalette - 値の右にコピーボタンを置くなら true / false（常駐パレットから開いたか）、置かないなら null
     * @returns {StaticText} 値の statictext
     */
    function addVersionInfoRow(infoPanel, labelEntry, valueText, copyFromPalette) {
        var infoRow = infoPanel.add("group");
        infoRow.orientation = "row";
        infoRow.alignment = ["fill", "center"];
        infoRow.alignChildren = ["left", "center"];
        infoRow.spacing = VERSION_INFO_ROW_SPACING;
        /* 項目名のコロンは日本語が「 :」、英語が「:」 / Colon: " :" in Japanese, ":" in English */
        var rowLabel = infoRow.add("statictext", undefined, getVersionInfoLabel(labelEntry) + (VERSION_INFO_LANG === "ja" ? " :" : ":"));
        rowLabel.justify = "right";
        var valueLabel = infoRow.add("statictext", undefined, valueText);
        if (copyFromPalette === null) return valueLabel;
        /* statictext の fill では伸びないことがあるので、伸びるスペーサーでコピーボタンをパネルの右端に寄せる
           A stretching spacer (statictext fill is unreliable) pushes the copy button to the panel's right edge */
        var copySpacer = infoRow.add("group");
        copySpacer.alignment = ["fill", "fill"];
        copySpacer.minimumSize.width = 0;
        infoRow.copyButton = addVersionInfoCopyButton(infoRow, valueLabel, copyFromPalette);
        return valueLabel;
    }

    /**
     * コピーボタンを［基本情報］パネルの右端に置き直す（表示時、レイアウトが決まったあとに呼ぶ）。
     * 行の fill・スペーサーだけでは、項目の値が短い行がパネルの幅まで伸びないことがあるので、行の幅とボタンの位置を直接入れる
     * @param {Panel} infoPanel - ［基本情報］パネル
     * @returns {void}
     */
    function pinVersionInfoCopyButton(infoPanel) {
        var innerWidth = infoPanel.size.width - VERSION_INFO_PANEL_MARGINS[0] - VERSION_INFO_PANEL_MARGINS[2];
        for (var i = 0; i < infoPanel.children.length; i++) {
            var infoRow = infoPanel.children[i];
            if (!infoRow.copyButton || !infoRow.size || infoRow.size.width >= innerWidth) continue;
            infoRow.size = [innerWidth, infoRow.size.height];
            infoRow.copyButton.location = [innerWidth - infoRow.copyButton.size.width, infoRow.copyButton.location[1]];
        }
    }

    /**
     * ［基本情報］パネルの項目名を、いちばん長いものの幅にそろえる
     * @param {Panel} infoPanel - 対象のパネル
     * @returns {void}
     */
    function alignVersionInfoLabels(infoPanel) {
        var rowLabels = [];
        var labelWidth = 0;
        for (var i = 0; i < infoPanel.children.length; i++) {
            var rowLabel = infoPanel.children[i].children[0]; /* 行の先頭は項目名 / each row starts with its label */
            rowLabels.push(rowLabel);
            labelWidth = Math.max(labelWidth, rowLabel.graphics.measureString(rowLabel.text)[0]);
        }
        for (var j = 0; j < rowLabels.length; j++) {
            rowLabels[j].preferredSize.width = Math.ceil(labelWidth) + 2;
        }
    }

    /**
     * URL を開くボタンを足す。URL が無ければディム表示にする。開いたらダイアログは閉じる
     * @param {Window} infoDialog - ボタンを置くダイアログ
     * @param {Group} buttonGroup - 足す先のグループ
     * @param {Object} labelEntry - ボタンの文言 { ja, en }
     * @param {string} targetUrl - 開く URL（空ならディム表示）
     * @returns {void}
     */
    function addVersionInfoLinkButton(infoDialog, buttonGroup, labelEntry, targetUrl) {
        var linkButton = buttonGroup.add("button", undefined, getVersionInfoLabel(labelEntry));
        if (!targetUrl) {
            linkButton.enabled = false;
            return;
        }
        linkButton.helpTip = targetUrl;
        linkButton.onClick = function () {
            openVersionInfoUrl(targetUrl);
            infoDialog.close();
        };
    }

    /**
     * 値をクリップボードへコピーするアイコンのボタンを足す。コピーしたらアイコンをチェックマークに変え、ポインタが外れたら戻す
     * @param {Group} infoRow - 足す先の行
     * @param {StaticText} valueLabel - コピーする値の statictext
     * @param {boolean} isFromPalette - 常駐パレットから開いたなら true
     * @returns {Group} ボタンとして使う group
     */
    function addVersionInfoCopyButton(infoRow, valueLabel, isFromPalette) {
        var buttonSize = VERSION_INFO_COPY_BUTTON_SIZE;
        var copyButton = infoRow.add("group");
        copyButton.preferredSize = [buttonSize, buttonSize];
        copyButton.minimumSize = [buttonSize, buttonSize];
        copyButton.maximumSize = [buttonSize, buttonSize];
        copyButton.helpTip = getVersionInfoLabel(VERSION_INFO_LABELS.tooltip.copyScriptName);
        copyButton.isPressed = false;
        copyButton.isCopied = false;

        copyButton.onDraw = function () {
            var buttonGraphics = copyButton.graphics;
            var fillColor = copyButton.isPressed ? VERSION_INFO_COPY_PRESSED_COLOR : VERSION_INFO_COPY_FILL_COLOR;
            buttonGraphics.newPath();
            buttonGraphics.rectPath(0, 0, buttonSize, buttonSize);
            buttonGraphics.fillPath(buttonGraphics.newBrush(buttonGraphics.BrushType.SOLID_COLOR, fillColor));
            buttonGraphics.newPath();
            buttonGraphics.rectPath(0.5, 0.5, buttonSize - 1, buttonSize - 1);
            buttonGraphics.strokePath(buttonGraphics.newPen(buttonGraphics.PenType.SOLID_COLOR, VERSION_INFO_COPY_FRAME_COLOR, 1));
            if (copyButton.isCopied) drawVersionInfoCheckIcon(buttonGraphics, buttonSize);
            else drawVersionInfoCopyIcon(buttonGraphics, buttonSize);
        };

        /**
         * 状態を変えて描き直す（group には notify() が無いので隠して再表示する）
         * @param {boolean} isPressed - 押下中なら true
         * @param {boolean} isCopied - コピー済みなら true
         * @returns {void}
         */
        function repaint(isPressed, isCopied) {
            if (copyButton.isPressed === isPressed && copyButton.isCopied === isCopied) return;
            copyButton.isPressed = isPressed;
            copyButton.isCopied = isCopied;
            copyButton.hide();
            copyButton.show();
        }
        copyButton.addEventListener("mousedown", function () { repaint(true, false); });
        copyButton.addEventListener("mouseup", function () {
            if (!copyButton.isPressed) return;
            var hasCopied = copyVersionInfoText(valueLabel.text, isFromPalette);
            repaint(false, hasCopied);
            if (!hasCopied) alert(getVersionInfoLabel(VERSION_INFO_LABELS.alert.copyFailed));
        });
        /* 押したまま外へ出たとき・コピーのあと離れたときは元の見た目に戻す / Reset when the pointer leaves */
        copyButton.addEventListener("mouseout", function () { repaint(false, false); });
        return copyButton;
    }

    /**
     * コピーのアイコン（後ろの四角に前の四角を重ねた形）を描く
     * @param {ScriptUIGraphics} buttonGraphics - 描画先
     * @param {number} buttonSize - ボタンの一辺
     * @returns {void}
     */
    function drawVersionInfoCopyIcon(buttonGraphics, buttonSize) {
        var iconPen = buttonGraphics.newPen(buttonGraphics.PenType.SOLID_COLOR, VERSION_INFO_COPY_ICON_COLOR, 1);
        var sheetSize = 9;
        var offset = 3;
        var frontLeft = Math.round((buttonSize - sheetSize - offset) / 2) + offset + 0.5;
        var frontTop = Math.round((buttonSize - sheetSize - offset) / 2) + offset + 0.5;
        var backLeft = frontLeft - offset;
        var backTop = frontTop - offset;
        /* 後ろの四角は、前の四角に隠れる部分を描かない（上と左の辺だけ）/ Draw only the visible top and left of the back sheet */
        buttonGraphics.newPath();
        buttonGraphics.moveTo(frontLeft, backTop + sheetSize);
        buttonGraphics.lineTo(backLeft, backTop + sheetSize);
        buttonGraphics.lineTo(backLeft, backTop);
        buttonGraphics.lineTo(backLeft + sheetSize, backTop);
        buttonGraphics.lineTo(backLeft + sheetSize, frontTop);
        buttonGraphics.strokePath(iconPen);
        buttonGraphics.newPath();
        buttonGraphics.rectPath(frontLeft, frontTop, sheetSize, sheetSize);
        buttonGraphics.strokePath(iconPen);
    }

    /**
     * コピーしたあとのチェックマークを描く
     * @param {ScriptUIGraphics} buttonGraphics - 描画先
     * @param {number} buttonSize - ボタンの一辺
     * @returns {void}
     */
    function drawVersionInfoCheckIcon(buttonGraphics, buttonSize) {
        var center = buttonSize / 2;
        buttonGraphics.newPath();
        buttonGraphics.moveTo(center - 4.5, center);
        buttonGraphics.lineTo(center - 1.5, center + 3);
        buttonGraphics.lineTo(center + 4.5, center - 3.5);
        buttonGraphics.strokePath(buttonGraphics.newPen(buttonGraphics.PenType.SOLID_COLOR, VERSION_INFO_COPY_ICON_COLOR, 1.5));
    }

    /**
     * 文字列をクリップボードにコピーする。
     * InDesign は AppleScript（Windows は VBScript）の doScript で書き込む。
     * Illustrator は文字列を直接送る API が無いので、一時レイヤーのテキストフレームを選んでコピーする（プレーンテキストも入る）。
     * Illustrator の常駐パレットからは DOM に触れないので、同じ処理を BridgeTalk でメインエンジンに渡す
     * @param {string} copyText - コピーする文字列
     * @param {boolean} isFromPalette - 常駐パレットから開いたなら true
     * @returns {boolean} コピーの操作まで進めたら true
     */
    function copyVersionInfoText(copyText, isFromPalette) {
        try {
            if (VERSION_INFO_IS_INDESIGN) {
                if (File.fs === "Windows") {
                    app.doScript('CreateObject("htmlfile").parentWindow.clipboardData.setData "text", "' + copyText.replace(/"/g, '""') + '"', ScriptLanguage.VISUAL_BASIC);
                } else {
                    app.doScript('set the clipboard to "' + copyText.replace(/\\/g, "\\\\").replace(/"/g, '\\"') + '"', ScriptLanguage.APPLESCRIPT_LANGUAGE);
                }
                return true;
            }
            var copyScript = buildVersionInfoCopyScript(copyText);
            if (!isFromPalette) return eval(copyScript) === true;
            var copyMessage = new BridgeTalk();
            copyMessage.target = BridgeTalk.appSpecifier; /* 複数バージョンを起動していても、今のバージョンに送る / the running version, even with several installed */
            copyMessage.body = copyScript;
            copyMessage.send();
            return true;
        } catch (e) {
            return false;
        }
    }

    /**
     * Illustrator でコピーする処理を文字列で組み立てる（BridgeTalk でも送れるよう、関数の toString() は使わない）。
     * 一時レイヤーにテキストフレームを作り、フレームを選んでメニューコマンドでコピーして、レイヤーごと消す。
     * 文字として選択（textRange.select()）してコピーすると「オブジェクトをコピーできません」の警告が出るので使わない。
     * 選択と作業レイヤーは元に戻す。ドキュメントが無ければ一時ドキュメントを作って閉じる
     * @param {string} copyText - コピーする文字列
     * @returns {string} 実行すると true / false を返すスクリプト
     */
    function buildVersionInfoCopyScript(copyText) {
        return [
            "(function (copyText) {",
            "    var usingTempDoc = (app.documents.length === 0);",
            "    var targetDoc = usingTempDoc ? app.documents.add() : app.activeDocument;",
            "    var savedSelection = (!usingTempDoc && targetDoc.selection instanceof Array) ? targetDoc.selection : [];",
            "    var savedActiveLayer = usingTempDoc ? null : targetDoc.activeLayer;",
            "    var tempLayer = null;",
            "    var hasCopied = false;",
            "    try {",
            "        tempLayer = targetDoc.layers.add();",
            "        var tempFrame = tempLayer.textFrames.add();",
            "        tempFrame.contents = copyText;",
            "        app.redraw();",
            "        app.executeMenuCommand('deselectall');",
            "        tempFrame.selected = true;",
            "        app.redraw();",
            "        app.executeMenuCommand('copy');",
            "        app.redraw();",
            "        hasCopied = true;",
            "    } catch (e) { }",
            "    if (tempLayer) { try { tempLayer.remove(); } catch (e) { } }",
            "    if (usingTempDoc) { targetDoc.close(SaveOptions.DONOTSAVECHANGES); return hasCopied; }",
            "    try { targetDoc.activeLayer = savedActiveLayer; } catch (e) { }",
            "    targetDoc.selection = null;",
            "    for (var i = 0; i < savedSelection.length; i++) { try { savedSelection[i].selected = true; } catch (e) { } }",
            "    app.redraw();",
            "    return hasCopied;",
            "})(" + quoteVersionInfoString(copyText) + ");"
        ].join(" "); /* 行コメントを含まないので1行につなぐ（BridgeTalk の転送で改行が化けない）/ joined on one line; there are no line comments */
    }

    /**
     * 文字列を、スクリプトに埋め込める二重引用符のリテラルにする
     * @param {string} sourceText - 文字列
     * @returns {string} "…" の形のリテラル
     */
    function quoteVersionInfoString(sourceText) {
        return '"' + String(sourceText).replace(/\\/g, "\\\\").replace(/"/g, '\\"').replace(/\r/g, "\\r").replace(/\n/g, "\\n") + '"';
    }

    /**
     * ファイルを選択した状態で表示する。OpenInFileViewer.app があれば Path Finder が起動中なら Path Finder、そうでなければ Finder で表示し、
     * 無ければ RevealInFinder.app で Finder に表示する。どちらも無いときは入っているフォルダーを開く
     * @param {File} scriptFile - 表示するファイル
     * @returns {void}
     */
    function revealVersionInfoScriptFile(scriptFile) {
        if (launchVersionInfoHelperApp(VERSION_INFO_FILE_VIEWER_APP_PATH, VERSION_INFO_FILE_VIEWER_PATH_FILE, scriptFile.fsName)) return;
        if (launchVersionInfoHelperApp(VERSION_INFO_REVEAL_APP_PATH, VERSION_INFO_REVEAL_PATH_FILE, scriptFile.fsName)) return;
        /* アプリが無い・起動できないときは、何も起きないままにせずフォルダーを開く / Otherwise open the enclosing folder */
        scriptFile.parent.execute();
    }

    /**
     * 補助アプリが読む一時ファイルにパスを書き出してから、アプリを起動する
     * @param {string} appPath - 補助アプリ（.app）のパス
     * @param {string} pathFilePath - アプリが読む一時ファイルのパス
     * @param {string} targetPath - 表示するファイルの絶対パス
     * @returns {boolean} 起動できたら true。Mac 以外・アプリが無い・起動できないときは false
     */
    function launchVersionInfoHelperApp(appPath, pathFilePath, targetPath) {
        /* .app は実体がフォルダーなので File.exists が false になる環境がある。Folder でも確かめる / An .app is a folder, so check with Folder too */
        if (File.fs !== "Macintosh" || !(new Folder(appPath).exists || new File(appPath).exists)) return false;
        return writeVersionInfoRevealPath(pathFilePath, targetPath) && new File(appPath).execute();
    }

    /**
     * 補助アプリに渡すパスを一時ファイルへ書き出す（UTF-8、改行なし）
     * @param {string} pathFilePath - 一時ファイルのパス
     * @param {string} targetPath - 絶対パス
     * @returns {boolean} 書き出せたら true
     */
    function writeVersionInfoRevealPath(pathFilePath, targetPath) {
        var pathFile = new File(pathFilePath);
        pathFile.encoding = "UTF-8";
        pathFile.lineFeed = "Unix";
        if (!pathFile.open("w")) return false;
        var hasWritten = pathFile.write(targetPath);
        pathFile.close();
        return hasWritten;
    }

    /**
     * URL を既定のブラウザーで開く（一時的なショートカットファイルを作って開く）
     * @param {string} targetUrl - 開く URL
     * @returns {void}
     */
    function openVersionInfoUrl(targetUrl) {
        var isMac = (File.fs === "Macintosh");
        var shortcutFile = new File(Folder.temp.fsName + "/VersionInfoLink" + (isMac ? ".webloc" : ".url"));
        shortcutFile.encoding = "UTF-8";
        shortcutFile.open("w");
        if (isMac) {
            var escapedUrl = targetUrl.replace(/&/g, "&amp;").replace(/</g, "&lt;");
            shortcutFile.write('<?xml version="1.0" encoding="UTF-8"?>\n'
                + '<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">\n'
                + '<plist version="1.0"><dict><key>URL</key><string>' + escapedUrl + '</string></dict></plist>\n');
        } else {
            shortcutFile.write("[InternetShortcut]\r\nURL=" + targetUrl + "\r\n");
        }
        shortcutFile.close();
        shortcutFile.execute();
    }

    // バージョン表示（再利用パーツ）ここまで / End of the reusable version footer

    /**
     * ［ファイル名を参照］のラジオボタンを追加する
     * @param {Group} parentGroup - 追加先のグループ
     * @param {string} radioLabel - ラジオのラベル
     * @returns {RadioButton} 追加したラジオボタン
     */
    function addUseFileRadio(parentGroup, radioLabel) {
        var useFileRadio = parentGroup.add("radiobutton", undefined, radioLabel);
        useFileRadio.helpTip = getLabel("tooltip.useFile");
        return useFileRadio;
    }

    /**
     * 「区切り文字：なし / - / _」のラジオ行を構築する
     * @param {Object} parentPanel - 追加先のパネル
     * @returns {Array<RadioButton>} 区切り文字のラジオボタン群（各ラジオが _separator に値を持つ）
     */
    function buildSeparatorRadioRow(parentPanel) {
        var separatorGroup = parentPanel.add("group");
        setupRow(separatorGroup);
        separatorGroup.add("statictext", undefined, labelText("fieldLabel.separator"));

        var separatorRadios = [];
        for (var i = 0; i < SEPARATOR_VALUES.length; i++) {
            var separatorValue = SEPARATOR_VALUES[i];
            var radioLabel = (separatorValue === "") ? getLabel("radio.separatorNone") : separatorValue;
            var separatorRadio = separatorGroup.add("radiobutton", undefined, radioLabel);
            separatorRadio.helpTip = getLabel("tooltip.separator");
            /* ラジオ配列の順序に依存せず値を引けるよう、ラジオ自身に持たせる / Keep the value on the radio so callers don't depend on order */
            separatorRadio._separator = separatorValue;
            separatorRadios.push(separatorRadio);
        }
        separatorRadios[0].value = true;
        return separatorRadios;
    }

    /**
     * 「ラベル：入力欄」の1行を構築する
     * @param {Object} parentPanel - 追加先のパネル
     * @param {string} labelKey - LABELS.fieldLabel のキー
     * @param {string} tooltipKey - LABELS.tooltip のキー
     * @param {string} initialText - 入力欄の初期値
     * @param {number} charWidth - 入力欄の幅（文字数）
     * @returns {EditText} 追加した入力欄
     */
    function buildLabeledInput(parentPanel, labelKey, tooltipKey, initialText, charWidth) {
        var inputRowGroup = parentPanel.add("group");
        setupRow(inputRowGroup);
        inputRowGroup.add("statictext", undefined, labelText("fieldLabel." + labelKey));
        var textInput = inputRowGroup.add("edittext", undefined, initialText);
        textInput.helpTip = getLabel("tooltip." + tooltipKey);
        textInput.characters = charWidth;
        return textInput;
    }

    /**
     * 接頭辞パネルを構築する
     * @param {Object} parentGroup - 追加先のグループ
     * @returns {Object} useFilenameRadios / prefixSeparatorRadios / prefixTextInput を持つオブジェクト
     */
    function buildPrefixPanel(parentGroup) {
        var prefixPanel = addPanel(parentGroup, getLabel("panel.prefix"), FIELD_SPACING);

        var useFilenameGroup = prefixPanel.add("group");
        setupRow(useFilenameGroup);
        useFilenameGroup.add("statictext", undefined, labelText("fieldLabel.fileName"));
        var useFilenameRadios = [
            addUseFileRadio(useFilenameGroup, getLabel("radio.useFileNo")),
            addUseFileRadio(useFilenameGroup, getLabel("radio.useFileYes"))
        ];
        useFilenameRadios[0].value = true;

        var prefixSeparatorRadios = buildSeparatorRadioRow(prefixPanel);
        var prefixTextInput = buildLabeledInput(prefixPanel, "string", "string", "", TEXT_FIELD_CHARACTERS);

        return {
            useFilenameRadios: useFilenameRadios,
            prefixSeparatorRadios: prefixSeparatorRadios,
            prefixTextInput: prefixTextInput
        };
    }

    /**
     * アートボード名スタイルのパネルを構築する
     * @param {Object} parentGroup - 追加先のグループ
     * @returns {DropDownList} アートボード名スタイルのドロップダウン
     */
    function buildNameStylePanel(parentGroup) {
        var nameStylePanel = addPanel(parentGroup, getLabel("panel.name"), FIELD_SPACING);
        var nameStyleDropdown = nameStylePanel.add("dropdownlist", undefined, toLabelList("nameStyle", ARTBOARD_NAME_STYLE_KEYS));
        nameStyleDropdown.helpTip = getLabel("tooltip.nameStyle");
        nameStyleDropdown.selection = findKeyIndex(ARTBOARD_NAME_STYLE_KEYS, "none");
        /* ドロップダウンはパネル幅いっぱいに広げない / Keep the dropdown at its natural width */
        nameStyleDropdown.alignment = "left";
        return nameStyleDropdown;
    }

    /**
     * 接尾辞パネル（区切り文字・連番・接尾辞文字列）を構築する
     * @param {Object} parentGroup - 追加先のグループ
     * @returns {Object} numberSeparatorRadios / numberingFormatDropdown / startValueInput / incrementInput / suffixTextInput を持つオブジェクト
     */
    function buildSuffixPanel(parentGroup) {
        var suffixPanel = addPanel(parentGroup, getLabel("panel.suffix"), FIELD_SPACING);

        var numberSeparatorRadios = buildSeparatorRadioRow(suffixPanel);

        var numberingFormatGroup = suffixPanel.add("group");
        setupRow(numberingFormatGroup);
        numberingFormatGroup.add("statictext", undefined, labelText("fieldLabel.format"));
        var numberingFormatDropdown = numberingFormatGroup.add("dropdownlist", undefined, toLabelList("numberingFormat", NUMBERING_FORMAT_KEYS));
        numberingFormatDropdown.helpTip = getLabel("tooltip.format");
        numberingFormatDropdown.selection = findKeyIndex(NUMBERING_FORMAT_KEYS, "numeric");

        var startValueInput = buildLabeledInput(suffixPanel, "startNumber", "startNumber", DEFAULT_START_VALUES.numeric, NUMBER_FIELD_CHARACTERS);
        var incrementInput = buildLabeledInput(suffixPanel, "increment", "increment", "1", NUMBER_FIELD_CHARACTERS);
        var suffixTextInput = buildLabeledInput(suffixPanel, "string", "string", "", TEXT_FIELD_CHARACTERS);

        return {
            numberSeparatorRadios: numberSeparatorRadios,
            numberingFormatDropdown: numberingFormatDropdown,
            startValueInput: startValueInput,
            incrementInput: incrementInput,
            suffixTextInput: suffixTextInput
        };
    }

    /**
     * プリセットパネル（プリセット選択・書き出し）を構築する
     * @param {Object} parentGroup - 追加先のグループ
     * @returns {Object} presetDropdown / btnExportPreset を持つオブジェクト
     */
    function buildPresetPanel(parentGroup) {
        var presetPanel = addPanel(parentGroup, getLabel("panel.preset"), FIELD_SPACING);

        var presetRowGroup = presetPanel.add("group");
        setupRow(presetRowGroup, "left");

        var presetItemLabels = [getLabel("preset.none")];
        for (var i = 0; i < BUILTIN_NAMING_PRESETS.length; i++) {
            presetItemLabels.push(BUILTIN_NAMING_PRESETS[i].label);
        }

        var presetDropdown = presetRowGroup.add("dropdownlist", undefined, presetItemLabels);
        presetDropdown.helpTip = getLabel("tooltip.preset");
        presetDropdown.selection = 0;

        /* ボタンは行幅いっぱいに広げない / Keep the button at its natural width */
        var btnExportPreset = presetRowGroup.add("button", undefined, getLabel("button.exportPreset"));
        btnExportPreset.helpTip = getLabel("tooltip.exportPreset");
        btnExportPreset.alignment = "left";

        return {
            presetDropdown: presetDropdown,
            btnExportPreset: btnExportPreset
        };
    }

    /**
     * プレビューパネルを構築する
     * @param {Object} parentGroup - 追加先のグループ
     * @returns {ListBox} プレビュー用のリストボックス
     */
    function buildPreviewPanel(parentGroup) {
        var previewPanel = addPanel(parentGroup, getLabel("panel.preview"));
        previewPanel.preferredSize.width = PREVIEW_PANEL_WIDTH;
        previewPanel.preferredSize.height = PREVIEW_PANEL_HEIGHT;

        var previewListBox = previewPanel.add("listbox", undefined, [], {
            multiselect: false,
            numberOfColumns: 1,
            showHeaders: false
        });
        /* リストだけはパネルいっぱいに広げる / The list is the one control that should fill the panel */
        previewListBox.alignment = ["fill", "fill"];
        return previewListBox;
    }

    /**
     * ダイアログ本体とすべてのコントロールを構築する
     * @typedef {Object} DialogUI
     * @property {Window} renameDialog - ダイアログ本体
     * @property {Object} prefixControls - 接頭辞パネルのコントロール
     * @property {DropDownList} nameStyleDropdown - アートボード名スタイルのドロップダウン
     * @property {Object} suffixControls - 接尾辞パネルのコントロール
     * @property {Object} presetControls - プリセットパネルのコントロール
     * @property {ListBox} previewListBox - プレビュー用のリストボックス
     * @property {Button} btnOK - OKボタン
     *
     * @returns {DialogUI} ダイアログとコントロール一式
     */
    function buildRenameDialog() {
        var renameDialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(renameDialog);

        var dialogBodyRow = renameDialog.add("group");
        dialogBodyRow.orientation = "row";
        dialogBodyRow.alignChildren = ["top", "fill"];
        dialogBodyRow.spacing = COLUMN_SPACING;

        var settingsColumnGroup = dialogBodyRow.add("group");
        settingsColumnGroup.orientation = "column";
        settingsColumnGroup.alignChildren = ["fill", "top"];
        settingsColumnGroup.spacing = PANEL_SPACING;

        /* 組み立ての順がそのままUIの並び順になる / Build order is the on-screen order */
        var prefixControls = buildPrefixPanel(settingsColumnGroup);
        var nameStyleDropdown = buildNameStylePanel(settingsColumnGroup);
        var suffixControls = buildSuffixPanel(settingsColumnGroup);
        var presetControls = buildPresetPanel(settingsColumnGroup);
        var previewListBox = buildPreviewPanel(dialogBodyRow);

        /* ボタン行（右にキャンセル → OK）/ Button row (Cancel, OK on the right) */
        var buttonRow = addButtonRow(renameDialog);
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);

        return {
            renameDialog: renameDialog,
            prefixControls: prefixControls,
            nameStyleDropdown: nameStyleDropdown,
            suffixControls: suffixControls,
            presetControls: presetControls,
            previewListBox: previewListBox,
            btnOK: btnOK
        };
    }

    // =========================================
    // ダイアログ制御 / Dialog controller
    // =========================================

    /**
     * ダイアログの状態を読み書きする操作一式を作る
     * @param {DialogUI} dialogUI - 構築済みのダイアログとコントロール
     * @param {Document} activeDoc - 対象のドキュメント
     * @returns {Object} プレビュー更新・プリセット反映・リネーム実行などの関数を持つオブジェクト
     */
    function createRenameController(dialogUI, activeDoc) {
        var prefixControls = dialogUI.prefixControls;
        var suffixControls = dialogUI.suffixControls;
        var artboards = activeDoc.artboards;
        var documentBaseName = activeDoc.name.replace(/\.[^\.]+$/, "");

        /* 変更前のアートボード名を控えておく（何度リネームしても元の名前から組み立てられる）
           Snapshot the original names so every rename starts from the same baseline */
        var originalArtboardNames = [];
        for (var i = 0; i < artboards.length; i++) originalArtboardNames.push(artboards[i].name);
        var artboardCount = originalArtboardNames.length;

        /**
         * 現在のUI状態から接頭辞文字列を組み立てる
         * @returns {string} 接頭辞（ファイル名参照時はファイル名＋区切り文字を前置）
         */
        function composePrefixText() {
            var prefixText = prefixControls.prefixTextInput.text;
            if (prefixControls.useFilenameRadios[1].value) {
                prefixText = documentBaseName + getSelectedSeparator(prefixControls.prefixSeparatorRadios) + prefixText;
            }
            return prefixText;
        }

        /**
         * 現在のUI状態からリネーム設定を組み立てる
         * @returns {RenameContext} リネーム設定
         */
        function buildRenameContext() {
            var formatKey = getSelectedKey(suffixControls.numberingFormatDropdown, NUMBERING_FORMAT_KEYS);
            var hasNumber = (formatKey !== "none");
            var isNumeric = (formatKey === "numeric");
            var startText = trimText(suffixControls.startValueInput.text);
            var startValue = !hasNumber ? 0 : (isNumeric ? parseDigitsOnly(startText) : getIndexFromAlphaLabel(startText));
            var incrementValue = parseDigitsOnly(trimText(suffixControls.incrementInput.text));

            var isStartValid = !isNaN(startValue) && startValue > 0;
            var isIncrementValid = !isNumeric || (!isNaN(incrementValue) && incrementValue > 0);

            return {
                hasNumber: hasNumber,
                isNumeric: isNumeric,
                isLowerAlpha: (formatKey === "alphaLower"),
                startValue: startValue,
                incrementValue: incrementValue,
                padDigits: getPadDigitsFromStartText(startText),
                nameStyleKey: getSelectedKey(dialogUI.nameStyleDropdown, ARTBOARD_NAME_STYLE_KEYS),
                composedPrefix: composePrefixText(),
                numberSeparator: getSelectedSeparator(suffixControls.numberSeparatorRadios),
                suffixText: suffixControls.suffixTextInput.text,
                isValid: !hasNumber || (isStartValid && isIncrementValid)
            };
        }

        /**
         * 入力を検証したうえでリネーム設定を返す（不正ならアラートを表示）
         * @returns {RenameContext|null} 妥当なリネーム設定、不正な場合は null
         */
        function validateAndBuildContext() {
            var renameContext = buildRenameContext();
            if (!renameContext.isValid) {
                alert(getLabel("alert.invalidInput"), getLabel("alert.title"));
                return null;
            }
            /* 連番なしの場合のみ空名になり得る（連番ありなら連番ラベルが必ず入る）
               Empty name only possible when there is no numbering (the number label is always non-empty otherwise) */
            if (!renameContext.hasNumber) {
                for (var i = 0; i < artboardCount; i++) {
                    if (buildArtboardName(i, renameContext, originalArtboardNames) === "") {
                        alert(getLabel("alert.emptyName"), getLabel("alert.title"));
                        return null;
                    }
                }
            }
            return renameContext;
        }

        /**
         * プレビューリストを現在の設定で更新する
         * @returns {void}
         */
        function refreshPreviewList() {
            var renameContext = buildRenameContext();
            dialogUI.previewListBox.removeAll();

            if (!renameContext.isValid) {
                dialogUI.previewListBox.add("item", getLabel("preview.invalid"));
                return;
            }

            var previewCount = Math.min(PREVIEW_MAX_ROWS, artboardCount);
            for (var i = 0; i < previewCount; i++) {
                dialogUI.previewListBox.add("item", buildArtboardName(i, renameContext, originalArtboardNames));
            }
            if (artboardCount > PREVIEW_MAX_ROWS) {
                dialogUI.previewListBox.add("item", getLabel("preview.truncated"));
            }
        }

        /**
         * 現在のUI設定をプリセット形式のオブジェクトとして取得する
         * @returns {Object} プリセット1件分の設定（PRESET_KEYS の項目を持つ）
         */
        function collectCurrentSettings() {
            return {
                useFilename: prefixControls.useFilenameRadios[1].value,
                prefixSeparator: getSelectedSeparator(prefixControls.prefixSeparatorRadios),
                prefix: prefixControls.prefixTextInput.text,
                nameStyleKey: getSelectedKey(dialogUI.nameStyleDropdown, ARTBOARD_NAME_STYLE_KEYS),
                separator: getSelectedSeparator(suffixControls.numberSeparatorRadios),
                formatKey: getSelectedKey(suffixControls.numberingFormatDropdown, NUMBERING_FORMAT_KEYS),
                start: suffixControls.startValueInput.text,
                increment: suffixControls.incrementInput.text,
                suffix: suffixControls.suffixTextInput.text
            };
        }

        /**
         * ファイル名参照の有無に合わせて、接頭辞の区切り文字ラジオの活性状態をそろえる
         * @returns {void}
         */
        function syncPrefixSeparatorControls() {
            setControlsEnabled(prefixControls.prefixSeparatorRadios, prefixControls.useFilenameRadios[1].value);
        }

        /**
         * 連番形式に合わせて、区切り文字・開始番号・増分の活性状態をそろえる
         * @param {boolean} resetStartValue - 開始番号を形式ごとの既定値に戻すかどうか
         * @returns {void}
         */
        function syncNumberingControls(resetStartValue) {
            var formatKey = getSelectedKey(suffixControls.numberingFormatDropdown, NUMBERING_FORMAT_KEYS);
            var hasNumber = (formatKey !== "none");
            /* 区切り文字は連番の直前にしか入らないため、連番なしのときは操作させない
               The separator only precedes a number, so disable it when there is none */
            setControlsEnabled(suffixControls.numberSeparatorRadios, hasNumber);
            suffixControls.startValueInput.enabled = hasNumber;
            suffixControls.incrementInput.enabled = (formatKey === "numeric");
            if (resetStartValue && hasNumber) suffixControls.startValueInput.text = DEFAULT_START_VALUES[formatKey];
        }

        /**
         * プリセットの値をUIに反映する
         * @param {Object} namingPreset - BUILTIN_NAMING_PRESETS の1件
         * @returns {void}
         */
        function applyPresetToControls(namingPreset) {
            prefixControls.useFilenameRadios[0].value = !namingPreset.useFilename;
            prefixControls.useFilenameRadios[1].value = namingPreset.useFilename;
            selectSeparatorRadio(prefixControls.prefixSeparatorRadios, namingPreset.prefixSeparator);
            prefixControls.prefixTextInput.text = namingPreset.prefix;

            var nameStyleIndex = findKeyIndex(ARTBOARD_NAME_STYLE_KEYS, namingPreset.nameStyleKey);
            if (nameStyleIndex >= 0) dialogUI.nameStyleDropdown.selection = nameStyleIndex;

            selectSeparatorRadio(suffixControls.numberSeparatorRadios, namingPreset.separator);
            var formatIndex = findKeyIndex(NUMBERING_FORMAT_KEYS, namingPreset.formatKey);
            if (formatIndex >= 0) suffixControls.numberingFormatDropdown.selection = formatIndex;

            suffixControls.startValueInput.text = namingPreset.start;
            suffixControls.incrementInput.text = namingPreset.increment;
            suffixControls.suffixTextInput.text = namingPreset.suffix;

            /* 開始番号はプリセットの値を使うため、既定値には戻さない / Keep the preset's start value instead of the per-format default */
            syncPrefixSeparatorControls();
            syncNumberingControls(false);
            refreshPreviewList();
        }

        /**
         * 検証に通ればすべてのアートボードに新しい名前を適用する
         * @returns {boolean} 適用できたかどうか（検証エラー・適用エラーなら false）
         */
        function renameArtboards() {
            var renameContext = validateAndBuildContext();
            if (!renameContext) return false;
            try {
                for (var i = 0; i < artboardCount; i++) {
                    artboards[i].name = buildArtboardName(i, renameContext, originalArtboardNames);
                }
            } catch (e) {
                /* 名前がIllustratorに拒否された場合。途中まで適用された状態で確定させない
                   Illustrator rejected a name; do not commit a partially applied rename */
                alert(getLabel("alert.generalError") + e.message);
                return false;
            }
            return true;
        }

        return {
            refreshPreviewList: refreshPreviewList,
            collectCurrentSettings: collectCurrentSettings,
            applyPresetToControls: applyPresetToControls,
            syncPrefixSeparatorControls: syncPrefixSeparatorControls,
            syncNumberingControls: syncNumberingControls,
            renameArtboards: renameArtboards
        };
    }

    // =========================================
    // イベント配線 / Event wiring
    // =========================================

    /**
     * ダイアログのコントロールにイベントハンドラを割り当てる
     * @param {DialogUI} dialogUI - 構築済みのダイアログとコントロール
     * @param {Object} renameController - createRenameController() が返す操作一式
     * @returns {void}
     */
    function wireDialogEvents(dialogUI, renameController) {
        var prefixControls = dialogUI.prefixControls;
        var suffixControls = dialogUI.suffixControls;
        var refreshPreviewList = renameController.refreshPreviewList;

        /* プリセット選択（先頭は「(未選択)」なので読み飛ばす）/ Preset selection (index 0 is the "(None)" entry) */
        dialogUI.presetControls.presetDropdown.onChange = function () {
            var presetIndex = dialogUI.presetControls.presetDropdown.selection.index;
            if (presetIndex > 0) renameController.applyPresetToControls(BUILTIN_NAMING_PRESETS[presetIndex - 1]);
        };

        /* プリセット書き出し / Export preset */
        dialogUI.presetControls.btnExportPreset.onClick = function () {
            exportPresetToFile(renameController.collectCurrentSettings());
        };

        /* ファイル名参照の切り替え：区切り文字ラジオの有効化を連動 / Toggle separator radios with filename usage */
        prefixControls.useFilenameRadios[0].onClick = prefixControls.useFilenameRadios[1].onClick = function () {
            renameController.syncPrefixSeparatorControls();
            refreshPreviewList();
        };

        /* 連番形式の切り替え：関連コントロールの有効化と開始番号の既定値を更新 / On format change: sync related controls and reset the start value */
        suffixControls.numberingFormatDropdown.onChange = function () {
            renameController.syncNumberingControls(true);
            refreshPreviewList();
        };

        /* 入力変更時に即時プレビュー / Live preview on input change */
        bindEventToAll(prefixControls.prefixSeparatorRadios, "onClick", refreshPreviewList);
        bindEventToAll(suffixControls.numberSeparatorRadios, "onClick", refreshPreviewList);
        prefixControls.prefixTextInput.onChanging = refreshPreviewList;
        suffixControls.startValueInput.onChanging = refreshPreviewList;
        suffixControls.incrementInput.onChanging = refreshPreviewList;
        suffixControls.suffixTextInput.onChanging = refreshPreviewList;
        dialogUI.nameStyleDropdown.onChange = refreshPreviewList;

        /* OKボタン：リネームに成功したときだけ閉じる / OK: close only when the rename succeeded */
        dialogUI.btnOK.onClick = function () {
            if (renameController.renameArtboards()) dialogUI.renameDialog.close();
        };
    }

    // =========================================
    // メイン処理 / Main entry
    // =========================================

    /**
     * ダイアログを表示してアートボード名を一括変更する
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) return;

        var dialogUI = buildRenameDialog();
        var renameController = createRenameController(dialogUI, app.activeDocument);
        wireDialogEvents(dialogUI, renameController);

        /* 初期状態を反映 / Apply the initial state */
        renameController.syncPrefixSeparatorControls();
        renameController.syncNumberingControls(true);
        renameController.refreshPreviewList();

        addVersionFooter(dialogUI.renameDialog);
        prepareDialogWindow(dialogUI.renameDialog, SCRIPT_NAME);
        dialogUI.renameDialog.show();
    }

    main();

})();
