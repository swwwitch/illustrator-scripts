#target illustrator
#targetengine "PDFAIImporterEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.PDFAIImporter
Meta-Default-language=ja
Name=PDF/AIをページ範囲で読み込んで配置
Name[en]=Import a page range from a PDF/AI file
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.4.7
Release-Date=2026-04-13
Tags=file,ファイル
X-com.swwwitch-Script-Name=PDFAIImporter
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/PDFAIImporter.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/PDFAIImporter.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n42595650216f
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/files/PDFAIImporter.jsx
Description-BEGIN
[ja]
PDF/AI ファイルを指定したページ範囲で読み込み、現在のドキュメントまたは新規ドキュメント上に配置します。
各ページを個別のアートボードとして並べるか、アートボードを追加せずオブジェクトとして配置するかを選べます。横長の見開きページは左右に分割できます。
[en]
Imports a PDF/AI file over a given page range and places the pages in the current or a new document.
The pages can be laid out as one artboard each, or placed as objects without adding artboards. Landscape spreads can be split left and right.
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
    "Version": "1.4.7",
    "Name": "PDF/AIをページ範囲で読み込んで配置",
    "X-com.swwwitch-Script-Name": "PDFAIImporter",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/PDFAIImporter.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/PDFAIImporter.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n42595650216f",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/files/PDFAIImporter.jsx"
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

    /* アートボードごと配置時のデフォルト間隔（pt）/ Default gap for per-artboard placement (pt) */
    var DEFAULT_ARTBOARD_GAP = 100;

    /* 自動列のときの最大行幅（in）。これを超えると次行へ折り返す / Max row width for Auto columns (in); wraps beyond this */
    var MAX_AUTO_ROW_WIDTH_IN = 220 / 2; /* 110 in = 7920 pt */

    /* 見開きと判定する横長比（幅 > 高さ × この値） / Aspect ratio that marks a page as a spread (width > height x this) */
    var SPREAD_ASPECT_RATIO = 1.2;

    /* 綴じ方向の判定で読むPDFの行数 / Number of PDF lines scanned for the binding direction */
    var BINDING_SCAN_LINE_LIMIT = 200;

    /* 縮小図のためにページの大きさを読むとき、PDF のオブジェクトの文字列として控える上限（これより長いものは読み飛ばす）
       Longest PDF object text kept when reading page sizes for the thumbnail (longer ones are skipped) */
    var PDF_OBJECT_TEXT_LIMIT = 20000;

    /* 新規ドキュメントのラスタライズ効果解像度（ppi） / Raster effects resolution of a new document (ppi) */
    var NEW_DOCUMENT_RASTER_RESOLUTION = 300;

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

    /* 日英ラベル定義 */

    var LABELS = {
        dialog: {
            title: { ja: "PDF/AI配置", en: "PDF/AI Placement" },
            pickFile: { ja: "PDF/AIを選択してください", en: "Select a PDF/AI" }
        },
        panel: {
            source: { ja: "読み込みファイル", en: "Source File" },
            pages: { ja: "対象ページ", en: "Pages" },
            mode: { ja: "配置方法", en: "Placement Method" },
            placement: { ja: "レイアウト", en: "Layout" },
            option: { ja: "オプション", en: "Options" },
            spread: { ja: "見開き", en: "Spreads" },
            destination: { ja: "配置先", en: "Destination" },
            kei: { ja: "枠線", en: "Stroke" }
        },
        radio: {
            rangeAll: { ja: "全ページ", en: "All Pages" },
            rangeFirst: { ja: "先頭ページのみ", en: "First Page Only" },
            rangeCustom: { ja: "指定ページ", en: "Custom Pages" },
            perArtboard: { ja: "アートボードごと", en: "Per Artboard" },
            ignoreArtboard: { ja: "アートボードを無視", en: "Place as Objects" },
            keiNone: { ja: "なし", en: "None" },
            keiClipGroup: { ja: "枠線を追加", en: "Add stroke" },
            evenPageRight: { ja: "右", en: "Right" },
            evenPageLeft: { ja: "左", en: "Left" },
            destinationCurrent: { ja: "現在のドキュメント", en: "Current document" },
            destinationNew: { ja: "新規ドキュメント", en: "New document" },
            colorModeCMYK: { ja: "CMYK", en: "CMYK" },
            colorModeRGB: { ja: "RGB", en: "RGB" }
        },
        checkbox: {
            roundCorner: { ja: "角丸", en: "Round corners" },
            splitSpreads: { ja: "左右に分割", en: "Split left and right" }
        },
        dropdown: {
            cropArt: { ja: "アート", en: "Art" },
            cropCrop: { ja: "トリミング", en: "Crop" },
            cropTrim: { ja: "仕上がり", en: "Trim" },
            cropBleed: { ja: "裁ち落とし", en: "Bleed" }
        },
        label: {
            notSelected: { ja: "未指定", en: "Not selected" },
            scale: { ja: "倍率", en: "Scale" },
            scaleUnit: { ja: "%", en: "%" },
            gap: { ja: "間隔", en: "Gap" },
            gapUnit: { ja: "pt", en: "pt" },
            columns: { ja: "列数", en: "Columns" },
            columnsAuto: { ja: "自動", en: "Auto" },
            rows: { ja: "行数", en: "Rows" },
            cropMode: { ja: "トリミング", en: "Crop to" },
            evenPage: { ja: "偶数ページ", en: "Even pages" },
            colorMode: { ja: "カラーモード", en: "Color mode" },
            errorDetails: { ja: "詳細", en: "Details" }
        },
        button: {
            selectFile: { ja: "ファイル指定", en: "Select File" },
            cancel: { ja: "キャンセル", en: "Cancel" },
            ok: { ja: "OK", en: "OK" }
        },
        tooltip: {
            stepUp: {
                ja: "値を増やす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Increase (Shift-click to snap to 10s, Option-click by 0.1)"
            },
            stepDown: {
                ja: "値を減らす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Decrease (Shift-click to snap to 10s, Option-click by 0.1)"
            },
            stepUpInteger: { ja: "値を増やす（shift＋クリックで10の倍数へ）", en: "Increase (Shift-click to snap to 10s)" },
            stepDownInteger: { ja: "値を減らす（shift＋クリックで10の倍数へ）", en: "Decrease (Shift-click to snap to 10s)" },
            source: { ja: "PDF または AI ファイルを選択（複数ページ対応）", en: "Choose a PDF or AI file (multi-page supported)" },
            customRange: { ja: "例: 1-10, 1,3,5", en: "e.g. 1-10, 1,3,5" },
            totalPages: { ja: "配置されるページ数 / 総ページ数", en: "Pages to place / total pages" },
            columns: { ja: "1 行あたりの列数。自動はカンバス右端で折り返し", en: "Columns per row; Auto wraps at the canvas edge" },
            estimate: {
                ja: "配置に必要な行数（列数が自動のとき、見開きを分割するときは不定）",
                en: "Rows needed for the layout (unknown when Columns is Auto or spreads are split)"
            },
            gapPerArtboard: { ja: "アートボードの間隔", en: "Artboard gap" },
            gapIgnoreArtboard: { ja: "配置するオブジェクトの間隔", en: "Placed object gap" },
            scale: { ja: "配置倍率（［アートボードを無視］のときのみ有効）", en: "Placement scale (only when ignoring artboards)" },
            perArtboard: { ja: "各ページをアートボードとして並べる（倍率 100%）", en: "Lay out each page as an artboard (100%)" },
            ignoreArtboard: { ja: "アートボードを追加せずオブジェクトとして配置", en: "Place as objects without adding artboards" },
            roundCorner: { ja: "外接矩形の角を丸める", en: "Round the corners of the bounding rectangle" },
            cropMode: {
                ja: "PDF のどのボックスを基準に配置するかを選びます。AI ファイルでは使いません",
                en: "Which PDF box the pages are placed from. Not used for AI files"
            },
            splitSpreads: {
                ja: "横長のページを見開きとみなし、左右2つに切り分けて並べます",
                en: "Treats landscape pages as spreads and lays them out as two halves"
            },
            evenPage: {
                ja: "見開きを分割したとき、偶数ページを置く側です。PDF の綴じ方向から自動で設定します",
                en: "Which side the even pages go to when a spread is split. Detected from the PDF binding direction"
            },
            destinationCurrent: { ja: "現在のドキュメントに配置します", en: "Places into the current document" },
            destinationNew: { ja: "新規ドキュメントを作り、そこに配置します", en: "Creates a new document and places into it" },
            colorMode: {
                ja: "作成する新規ドキュメントのカラーモードです。初期値は現在のドキュメントに合わせます",
                en: "Color mode of the new document. Defaults to that of the current document"
            },
            thumbnail: {
                ja: "配置後の並びの縮小図です。ページの大きさは PDF から読みます（ページ情報が圧縮されたファイルでは表示しません）。見開きを分割したページは「3L」「3R」のように左右を付けて示します",
                en: "Thumbnail of the placement layout. Page sizes are read from the PDF (not shown for files with compressed page data). Split spreads are labeled with their side, such as 3L and 3R"
            }
        },
        alert: {
            needDoc: {
                ja: "ドキュメントを開いてから実行してください。",
                en: "Please open a document before running."
            },
            needFile: {
                ja: "先に［ファイル指定］で読み込みファイルを選択してください。",
                en: "Please select a source file first."
            },
            placeError: {
                ja: "配置中にエラーが発生しました。",
                en: "An error occurred while placing the pages."
            },
            linkUnknown: {
                ja: "画像のリンク先が不明でした。",
                en: "Image link not found."
            },
            pageCountFail: {
                ja: "リンクされたPDF/AIファイルのページ数を取得できませんでした。",
                en: "Could not determine the page count of the linked PDF/AI file."
            },
            pickPdfAi: {
                ja: "PDFまたはAIファイルを選択してください。",
                en: "Please select a PDF or AI file."
            },
            layerLocked: {
                ja: "作業中のレイヤーがロックまたは非表示です。ロックを解除して表示するか、［配置先］を［新規ドキュメント］にしてください。",
                en: "The active layer is locked or hidden. Unlock and show it, or set Destination to New document."
            },
            someSkipped: {
                ja: "一部のページを配置できなかったため、スキップしました。",
                en: "Some pages could not be placed and were skipped."
            }
        }
    };

    // =========================================
    // 単位 / Units
    // =========================================

    /* 単位コードに対応する表示ラベルと、1単位あたりのポイント数
       Unit code -> display label and points per unit */
    var UNITS = [
        { label: "in",    pointsPerUnit: 72 },                /* 0 */
        { label: "mm",    pointsPerUnit: 72 / 25.4 },         /* 1 */
        { label: "pt",    pointsPerUnit: 1 },                 /* 2 */
        { label: "pica",  pointsPerUnit: 12 },                /* 3 */
        { label: "cm",    pointsPerUnit: 72 / 2.54 },         /* 4 */
        { label: "Q",     pointsPerUnit: 72 / 25.4 * 0.25 },  /* 5 */
        { label: "px",    pointsPerUnit: 1 },                 /* 6 */
        { label: "ft/in", pointsPerUnit: 72 * 12 },           /* 7 */
        { label: "m",     pointsPerUnit: 72 / 25.4 * 1000 },  /* 8 */
        { label: "yd",    pointsPerUnit: 72 * 36 },           /* 9 */
        { label: "ft",    pointsPerUnit: 72 * 12 }            /* 10 */
    ];

    /* 単位コード5を「歯（H）」と表示する環境設定キー。文字サイズ（text/units）だけ「級（Q）」
       Preference keys that show unit code 5 as H; only the type size (text/units) shows Q */
    var HA_UNIT_PREF_KEYS = { "rulerType": true, "strokeUnits": true, "text/asianunits": true };

    /**
     * 環境設定キーの単位を返す
     * @param {string} [prefKey] - "rulerType"（既定）/ "strokeUnits" / "text/units" / "text/asianunits"
     * @returns {{code: number, label: string, pointsPerUnit: number}} 単位の情報
     */
    function getUnitInfo(prefKey) {
        var unitKey = prefKey || "rulerType";
        var unitCode = app.preferences.getIntegerPreference(unitKey);
        /* 未知のコードは pt に寄せる / unknown codes fall back to points */
        var unit = UNITS[unitCode] || UNITS[2];
        /* 級（Q）と歯（H）は同じ長さだが、文字サイズは「Q」、距離は「H」と呼び分ける */
        var label = (unitCode === 5 && HA_UNIT_PREF_KEYS[unitKey]) ? "H" : unit.label;
        return { code: unitCode, label: label, pointsPerUnit: unit.pointsPerUnit };
    }

    /**
     * 単位の値を pt に換算する
     * @param {number} value - 単位の値
     * @param {{pointsPerUnit: number}} unit - getUnitInfo() の戻り値か UNITS[i]
     * @returns {number} pt の値
     */
    function unitToPt(value, unit) {
        return value * unit.pointsPerUnit;
    }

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

    /* パネル内のグループの要素間隔 / Spacing inside the groups within panels */
    var GROUP_SPACING = 8;

    /* 配置後の並びの縮小図 / Thumbnail of the placement layout */
    var THUMBNAIL_SIZE = [300, 140];        /* 描画域（幅は最小幅。ダイアログの幅いっぱいに伸ばす）/ canvas (minimum width; fills the dialog width) */
    var THUMBNAIL_PADDING = 10;             /* 描画域の内側の余白 / inner padding */
    var THUMBNAIL_LABEL_FONT_SIZE = 9;      /* ページ番号の文字サイズ / font size of the page numbers */

    /**
     * グループへ共通のレイアウト設定を適用する（row/column で整列を切り替え）
     * @param {object} group - 対象のグループ
     * @param {string} orientation - "row" または "column"
     * @param {number} spacing - 子要素の間隔。省略時は GROUP_SPACING
     * @returns {void}
     */
    function setupGroup(group, orientation, spacing) {
        var groupOrientation = orientation || "column";
        group.orientation = groupOrientation;
        /* row は横並びなので縦中央、column は縦並びなので左揃え / row: vertically centered, column: left-aligned */
        group.alignChildren = (groupOrientation === "row") ? ["left", "center"] : ["left", "top"];
        group.alignment = "fill";
        group.spacing = (typeof spacing === "number") ? spacing : GROUP_SPACING;
    }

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

    // ステップボタン（再利用パーツ） / Stepper buttons (reusable)

    // -----------------------------------------
    // ステップボタンの寸法・増減量 / Stepper metrics and steps
    // -----------------------------------------
    var STEPPER_BUTTON_WIDTH   = 20;  /* ∧∨ボタンの幅 / button width */
    var STEPPER_BUTTON_HEIGHT  = 11;  /* ∧∨ボタン1つの高さ（2つ重ねた全体の高さは22） / button height (22 for the pair) */
    var STEPPER_CORNER_RADIUS  = 2;   /* 枠の角丸の半径（ScriptUIは円弧を描けないため短い線分で近似） / corner radius, approximated with segments */
    var STEPPER_FIELD_SPACING  = 3;   /* 項目名と∧∨の間隔 / spacing between the label and the stepper */
    var STEPPER_SIDE_MARGIN    = 3;   /* ∧∨の左に足す余白（右は入力欄に突き合わせる） / extra space left of the stepper */
    var STEPPER_SHIFT_MULTIPLE = 10;  /* shift＋クリックでそろえる倍数 / Shift-click snaps to multiples of this */
    var STEPPER_OPTION_STEP    = 0.1; /* option＋クリックの増減量 / Option-click step */

    /* 単位の換算は UnitValue に任せる（in / ft / yd / mm / cm / m / pt / pc / px ほか、単数形・複数形も可）。
       UnitValue に無い単位だけ、ここで UnitValue の単位に読み替える（値は「1単位＝何 unit か」）。
       「p」は「1p6」（1パイカ6ポイント）の形にも使う
       Units UnitValue lacks, mapped onto UnitValue units (how many of `unit` make one) */
    var STEPPER_UNIT_ALIASES = {
        "q": { unit: "mm", amount: 0.25 }, /* 級 / Q */
        "h": { unit: "mm", amount: 0.25 }, /* 歯 / H */
        "p": { unit: "pc", amount: 1 }     /* パイカ / pica */
    };

    // -----------------------------------------
    // ステップボタンの配色 / Stepper colors
    // -----------------------------------------
    var STEPPER_UI_DARK           = isDarkUI();
    /* UIの明るさは4段階あり、段階ごとに背景色が違う。どの段階でも背景に対する差で見せるよう、黒・白の半透明を重ねる。
       ダーク側は Illustrator 標準のスピナー（［グリッドに分割］）で実測、明るい側は最も明るい段階（背景 約0.94）から逆算
       UI brightness has four levels with different backgrounds, so colors are translucent overlays that follow the
       dialog background. Dark values are measured from Illustrator's own spinner; light values derived for the lightest level */
    var STEPPER_FILL_COLOR        = STEPPER_UI_DARK ? [0, 0, 0, 0.10]  : [1, 1, 1, 0.50];  /* 地 / background */
    var STEPPER_FRAME_COLOR       = STEPPER_UI_DARK ? [1, 1, 1, 0.07]  : [0, 0, 0, 0.10];  /* 枠線 / frame */
    var STEPPER_PRESSED_COLOR     = STEPPER_UI_DARK ? [1, 1, 1, 0.12]  : [0, 0, 0, 0.13];  /* 押下中 / pressed */
    var STEPPER_CHEVRON_COLOR     = STEPPER_UI_DARK ? [1, 1, 1, 1]     : [0, 0, 0, 0.70];  /* 山形の線 / chevron */
    var STEPPER_DIM_FILL_COLOR    = STEPPER_UI_DARK ? [1, 1, 1, 0.035] : [1, 1, 1, 0.30];  /* 無効時の地 / background when disabled */
    var STEPPER_DIM_FRAME_COLOR   = STEPPER_UI_DARK ? [1, 1, 1, 0.035] : [0, 0, 0, 0.05];  /* 無効時の枠線（ダークは地と同じで見せない） / frame when disabled */
    var STEPPER_DIM_CHEVRON_COLOR = STEPPER_UI_DARK ? [1, 1, 1, 0.20]  : [0, 0, 0, 0.25];  /* 無効時の山形 / chevron when disabled */

    // -----------------------------------------
    // 数値欄を作る（外から呼ぶ関数） / Public API
    // -----------------------------------------
    /**
     * 「項目名・∧∨・入力欄」をひと組にした数値欄を追加する。
     * ↑↓キーでも∧∨と同じように増減する。直接入力した値も、フォーカスが外れたときに
     * 整数化・下限・上限・単位（「20 mm」の形）へそろえ、数値でなければ直前の値に戻す。
     * 四則演算（+ - * / と括弧）を入れると、確定時に計算した値にする。欄と違う単位で入れた値は欄の単位へ換算する（mm の欄に「1 in」→「25.4 mm」）
     * @param {Group|Panel} parent - 追加先
     * @param {Object} fieldOptions - label（コロン込みの項目名）/ labelWidth / text / characters /
     *     step / min / max / integer（true で整数のみ）/ unit / onStep
     * @returns {EditText} 入力欄（項目名は .fieldLabel、∧∨は .stepperGroup で参照できる）
     */
    function addSteppedField(parent, fieldOptions) {
        var fieldRowGroup = parent.add("group");
        fieldRowGroup.orientation = "row";
        fieldRowGroup.alignChildren = ["left", "center"];
        fieldRowGroup.spacing = STEPPER_FIELD_SPACING;

        var fieldLabel = fieldRowGroup.add("statictext", undefined, fieldOptions.label || "");
        if (fieldOptions.labelWidth) {
            fieldLabel.preferredSize.width = fieldOptions.labelWidth;
            fieldLabel.justify = "right";
        }

        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var stepperInputGroup = fieldRowGroup.add("group");
        stepperInputGroup.orientation = "row";
        stepperInputGroup.alignChildren = ["left", "center"];
        stepperInputGroup.spacing = 0;
        stepperInputGroup.margins = 0;

        var numberInput;
        var stepperGroup = addStepper(stepperInputGroup, function () { return numberInput; }, fieldOptions);
        numberInput = stepperInputGroup.add("edittext", undefined, fieldOptions.text || "");
        numberInput.characters = fieldOptions.characters || 6;
        numberInput.fieldLabel = fieldLabel;
        numberInput.stepperGroup = stepperGroup;

        /* ↑↓キーも∧∨と同じ処理で増減する（増減量・下限・上限・単位・修飾キーをそろえる） / arrow keys share the stepper's logic */
        bindSteppedArrowKeys(numberInput, stepperGroup);

        /* 項目名のクリックで入力欄にフォーカスを移す / clicking the label focuses the field */
        fieldLabel.addEventListener("click", function () { focusNumberInput(numberInput); });

        /* 直接入力をそろえる。計算式は計算し、数値でなければ直前の値に戻す / normalize typed values; evaluate arithmetic, revert non-numbers */
        numberInput.lastValidText = numberInput.text;
        numberInput.onChange = function () {
            var value = evaluateArithmetic(numberInput.text, fieldOptions.unit);
            if (isNaN(value)) {
                numberInput.text = numberInput.lastValidText;
                return;
            }
            writeSteppedValue(numberInput, value, fieldOptions);
        };
        return numberInput;
    }

    /**
     * 数値欄の有効／無効を、項目名・∧∨ごとまとめて切り替える
     * @param {EditText} numberInput - addSteppedField() で作った入力欄
     * @param {boolean} isEnabled - 有効にするなら true
     * @returns {void}
     */
    function setSteppedFieldEnabled(numberInput, isEnabled) {
        numberInput.enabled = isEnabled;
        numberInput.fieldLabel.enabled = isEnabled;
        numberInput.stepperGroup.enabled = isEnabled;
        /* ∧∨は自作描画なので、描き直してディム表示を切り替える / redraw the custom-drawn buttons to update the dimming */
        for (var i = 0; i < numberInput.stepperGroup.children.length; i++) {
            redrawStepperGroup(numberInput.stepperGroup.children[i]);
        }
    }

    /**
     * 入力欄の値を増減する∧∨ボタンを、隙間なく縦に積んで追加する
     * @param {Group|Panel} parent - 追加先
     * @param {Function} getNumberInput - 対象の入力欄を返す関数（入力欄を∧∨より後に作れるよう、クリック時に引く）
     * @param {Object} stepOptions - step（増減量）/ min / max / integer / unit（例 " mm"）/ onStep(numberInput)
     * @returns {Group} ∧∨をまとめた group（.stepBy(direction) で同じ増減を呼べる）
     */
    function addStepper(parent, getNumberInput, stepOptions) {
        var stepperGroup = parent.add("group");
        stepperGroup.orientation = "column";
        stepperGroup.spacing = 0; /* 2つのボタンをつなげて1つの枠に見せる / join the buttons into one frame */
        stepperGroup.margins = [STEPPER_SIDE_MARGIN, 0, 0, 0]; /* 右は入力欄に突き合わせる / butt against the field on the right */
        stepperGroup.alignment = ["left", "center"];

        /**
         * 入力欄の値を増減する（shift を押しながらなら STEPPER_SHIFT_MULTIPLE の倍数へ、option なら STEPPER_OPTION_STEP ずつ。下限・上限で止める）
         * @param {number} direction - 増やすなら 1、減らすなら -1
         * @returns {void}
         */
        function stepBy(direction) {
            var numberInput = getNumberInput();
            if (!isStepperEnabledInTree(numberInput)) return; /* 入力欄か親が無効の間は動かさない */
            var value = evaluateArithmetic(numberInput.text, stepOptions.unit); /* 確定前の計算式も計算してから増減 / evaluate an uncommitted expression first */
            if (isNaN(value)) value = parseFloat(numberInput.text); /* 計算できなければ従来どおり先頭の数値 / fall back to the leading number */
            if (isNaN(value)) value = 0;
            writeSteppedValue(numberInput, computeSteppedValue(value, direction, stepOptions), stepOptions);
            if (stepOptions.onStep) stepOptions.onStep(numberInput);
        }

        /**
         * ∧∨を離したときに入力欄へフォーカスを移す（mousedown で移しても、離したときに外れる）
         * @param {Group} chevronButton - makeStepperChevronButton() で作ったボタン
         * @returns {Group} 渡したボタン
         */
        function focusInputOnRelease(chevronButton) {
            chevronButton.addEventListener("mouseup", function () {
                var numberInput = getNumberInput();
                if (isStepperEnabledInTree(numberInput)) focusNumberInput(numberInput);
            });
            return chevronButton;
        }

        /* 整数の欄では option＋クリックの0.1刻みが効かないので、説明から外す / integer fields have no 0.1 step */
        var upTooltip = stepOptions.integer ? LABELS.tooltip.stepUpInteger : LABELS.tooltip.stepUp;
        var downTooltip = stepOptions.integer ? LABELS.tooltip.stepDownInteger : LABELS.tooltip.stepDown;
        focusInputOnRelease(makeStepperChevronButton(stepperGroup, "up", function () { stepBy(1); })).helpTip = getLabel(upTooltip);
        focusInputOnRelease(makeStepperChevronButton(stepperGroup, "down", function () { stepBy(-1); })).helpTip = getLabel(downTooltip);
        stepperGroup.stepBy = stepBy; /* ↑↓キーからも同じ処理で増減できるよう公開 / shared with the arrow keys */
        stepperGroup.stepOptions = stepOptions; /* 確定時の計算で欄の単位を引けるよう公開 / lets the commit-time evaluation find the unit */
        return stepperGroup;
    }

    /**
     * 入力欄の↑↓キーを、∧∨と同じ処理で増減させる。ほかのキーは素通し。
     * あわせて、確定時に計算式・単位付きの値を計算して書き戻す（各スクリプトの onChange より先に呼ばれるので、onChange は計算後の値を読む）
     * @param {EditText} numberInput - 対象の入力欄
     * @param {Group} stepperGroup - addStepper() で作った∧∨
     * @returns {void}
     */
    function bindSteppedArrowKeys(numberInput, stepperGroup) {
        numberInput.addEventListener("keydown", function (event) {
            if (event.keyName !== "Up" && event.keyName !== "Down") return;
            stepperGroup.stepBy(event.keyName === "Up" ? 1 : -1);
            event.preventDefault(); /* カーソル移動を止める / keep the caret from moving */
        });
        numberInput.addEventListener("change", function () {
            var fieldUnit = stepperGroup.stepOptions ? stepperGroup.stepOptions.unit : undefined;
            var value = evaluateArithmetic(numberInput.text, fieldUnit);
            if (isNaN(value)) return; /* 計算できなければ各スクリプトの処理に任せる / leave it to the script's own handler */
            /* 式か、換算で値が変わったときだけ書き戻す（ただの数値は書式を崩さない） / rewrite only expressions and converted values */
            var hasOperator = /[*\/()\u00D7\u00F7\uFF0A\uFF0F\uFF08\uFF09]|[\d.\uFF10-\uFF19][^\d.\uFF10-\uFF19]*[+\-\u2212\uFF0B\uFF0D]/.test(numberInput.text);
            if (!hasOperator && value === parseFloat(numberInput.text)) return;
            numberInput.text = formatStepperNumber(value) + (fieldUnit || "");
        });
    }

    // -----------------------------------------
    // 値の計算 / Value helpers
    // -----------------------------------------
    /**
     * 押された修飾キーに応じて、1回分増減した値を返す
     * （shift なら STEPPER_SHIFT_MULTIPLE の倍数へ、option なら STEPPER_OPTION_STEP ずつ、それ以外は step の倍数へ（1.5→2、1.5→1）。
     * 整数の欄では option を無視して step の倍数へ）
     * @param {number} value - 元の値
     * @param {number} direction - 増やすなら 1、減らすなら -1
     * @param {Object} stepOptions - step（通常の増減量。省略時は 1）/ integer
     * @returns {number} 増減した値（下限・上限は未適用）
     */
    function computeSteppedValue(value, direction, stepOptions) {
        var keyState = ScriptUI.environment.keyboardState;
        if (keyState.shiftKey) return snapStepperToNextMultiple(value, STEPPER_SHIFT_MULTIPLE, direction);
        if (keyState.altKey && !stepOptions.integer) return value + direction * STEPPER_OPTION_STEP;
        return snapStepperToNextMultiple(value, stepOptions.step || 1, direction);
    }

    /**
     * 値を、指定した方向にある次の倍数へ移す（230→240、232→240、下げるときは 232→230、230→220）
     * @param {number} value - 元の値
     * @param {number} multiple - 倍数の単位（例 10）
     * @param {number} direction - 上げるなら 1、下げるなら -1
     * @returns {number} 移した値
     */
    function snapStepperToNextMultiple(value, multiple, direction) {
        /* 0.29 / 0.01 = 28.999… のような浮動小数の誤差で同じ値に戻らないよう、商を丸めてから切り捨て・切り上げる
           round the quotient first so float error (0.29 / 0.01 = 28.999…) does not step back to the same value */
        var quotient = Math.round(value / multiple * 1e6) / 1e6;
        if (direction > 0) return Math.round((Math.floor(quotient) + 1) * multiple * 1e6) / 1e6;
        return Math.round((Math.ceil(quotient) - 1) * multiple * 1e6) / 1e6;
    }

    /**
     * 値を下限・上限の範囲に収める
     * @param {number} value - 数値
     * @param {Object} rangeOptions - min / max（どちらも省略可）
     * @returns {number} 範囲に収めた値
     */
    function clampSteppedValue(value, rangeOptions) {
        if (rangeOptions.min !== undefined && value < rangeOptions.min) return rangeOptions.min;
        if (rangeOptions.max !== undefined && value > rangeOptions.max) return rangeOptions.max;
        return value;
    }

    /**
     * 入力欄の文字列を四則演算（+ - * / と括弧）として計算する。eval は使わない。
     * 数値の後ろの単位は UnitValue で欄の単位へ換算する（mm の欄に「1in」→ 25.4、「1p6」は1パイカ6ポイント）。単位のない数値は欄の単位とみなす。
     * 全角の数字・記号と × ÷ は半角に直す
     * @param {string} text - 入力欄の文字列
     * @param {string} [fieldUnit] - 欄の単位（例 " mm"。前後の空白は無視）
     * @returns {number} 欄の単位での計算結果（式として読めない・換算できない単位・0で割ったときは NaN）
     */
    function evaluateArithmetic(text, fieldUnit) {
        var source = String(text)
            .replace(/[！-～]/g, function (ch) { return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0); })
            .replace(/×/g, "*")
            .replace(/÷/g, "/")
            .replace(/[−–—]/g, "-")
            .replace(/\s/g, "");
        if (source === "") return NaN;
        var fieldUnitKey = String(fieldUnit || "").replace(/^\s+|\s+$/g, "").toLowerCase();
        var fieldUnitValue = createStepperUnitValue(1, fieldUnitKey); /* 欄の単位の1単位（換算できない欄は null） / one field unit */
        var position = 0;

        /**
         * 加減算の並び（項 ± 項 …）を読む
         * @returns {number} 値（読めなければ NaN）
         */
        function readSum() {
            var total = readProduct();
            while (position < source.length && (source.charAt(position) === "+" || source.charAt(position) === "-")) {
                var operator = source.charAt(position++);
                var operand = readProduct();
                total = (operator === "+") ? total + operand : total - operand;
            }
            return total;
        }

        /**
         * 乗除算の並び（因子 × 因子 …）を読む
         * @returns {number} 値（読めなければ NaN）
         */
        function readProduct() {
            var total = readFactor();
            while (position < source.length && (source.charAt(position) === "*" || source.charAt(position) === "/")) {
                var operator = source.charAt(position++);
                var operand = readFactor();
                if (operator === "/" && operand === 0) return NaN;
                total = (operator === "*") ? total * operand : total / operand;
            }
            return total;
        }

        /**
         * 符号付きの数値（単位付きなら欄の単位へ換算）か、括弧で囲んだ式を読む
         * @returns {number} 値（読めなければ NaN）
         */
        function readFactor() {
            var ch = source.charAt(position);
            if (ch === "+" || ch === "-") {
                position++;
                var signedValue = readFactor();
                return (ch === "-") ? -signedValue : signedValue;
            }
            if (ch === "(") {
                position++;
                var innerValue = readSum();
                if (source.charAt(position) !== ")") return NaN;
                position++;
                return innerValue;
            }
            var numberMatch = /^(\d+\.?\d*|\.\d+)/.exec(source.substring(position));
            if (!numberMatch) return NaN;
            position += numberMatch[0].length;
            return readUnitSuffix(parseFloat(numberMatch[0]));
        }

        /**
         * 数値の直後の単位を読み、欄の単位へ換算する
         * @param {number} value - 単位の前の数値
         * @returns {number} 欄の単位での値（換算できない単位なら NaN）
         */
        function readUnitSuffix(value) {
            var unitMatch = /^([A-Za-z]+|%|°)/.exec(source.substring(position));
            if (!unitMatch) return value; /* 単位なしは欄の単位 / no unit means the field's unit */
            position += unitMatch[0].length;
            var unitKey = unitMatch[0].toLowerCase();
            if (unitKey === fieldUnitKey) return value;
            var typedValue = createStepperUnitValue(value, unitKey);
            if (!typedValue || !fieldUnitValue) return NaN; /* 知らない単位・単位のない欄 / unknown unit or unitless field */
            var points = typedValue.as("pt");
            /* 「1p6」＝1パイカ6ポイント / pica-point notation */
            if (unitKey === "p") {
                var pointMatch = /^(\d+\.?\d*|\.\d+)/.exec(source.substring(position));
                if (pointMatch) {
                    position += pointMatch[0].length;
                    points += parseFloat(pointMatch[0]);
                }
            }
            return points / fieldUnitValue.as("pt");
        }

        var result = readSum();
        if (position !== source.length || !isFinite(result)) return NaN; /* 読み残しがあれば式として不正 / leftovers mean a malformed expression */
        return result;
    }

    /**
     * 数値と単位から UnitValue を作る。Q・H・p は STEPPER_UNIT_ALIASES で UnitValue の単位に読み替える。
     * %（percent）は基準の長さが無いと換算できないので扱わない
     * @param {number} value - 数値
     * @param {string} unitKey - 単位（小文字。例 "mm"、"inches"、"q"）
     * @returns {UnitValue|null} UnitValue（UnitValue が知らない単位・空・% なら null）
     */
    function createStepperUnitValue(value, unitKey) {
        if (unitKey === "" || unitKey === "%") return null;
        var alias = STEPPER_UNIT_ALIASES[unitKey];
        var unitValue = alias ? new UnitValue(value * alias.amount, alias.unit) : new UnitValue(value, unitKey);
        if (unitValue.type === "?" || unitValue.type === "%") return null; /* 知らない単位は例外にならず "?" になる。"percent" も除く / unknown units become "?" */
        return unitValue;
    }

    /**
     * 値を整数化・下限・上限でそろえ、単位を付けて入力欄に書き込む（直前の正しい値としても控える）
     * @param {EditText} numberInput - 書き込む入力欄
     * @param {number} value - 数値
     * @param {Object} valueOptions - integer / min / max / unit（どれも省略可）
     * @returns {void}
     */
    function writeSteppedValue(numberInput, value, valueOptions) {
        numberInput.text = formatSteppedValue(value, valueOptions);
        numberInput.lastValidText = numberInput.text;
    }

    /**
     * 値を整数化・下限・上限でそろえ、丸めて単位を付けた表示用の文字列にする。
     * 整数化してから下限で止めるので、「整数・下限1」の欄に 0.4 が入っても 1 になる
     * @param {number} value - 数値
     * @param {Object} valueOptions - integer / min / max / unit（どれも省略可）
     * @returns {string} 入力欄に入れる文字列（例 "20 mm"）
     */
    function formatSteppedValue(value, valueOptions) {
        if (valueOptions.integer) value = Math.round(value);
        return formatStepperNumber(clampSteppedValue(value, valueOptions)) + (valueOptions.unit || "");
    }

    /**
     * 小数第2位で丸めた数値を文字列で返す
     * @param {number} value - 数値
     * @returns {string} 表示用の数値文字列
     */
    function formatStepperNumber(value) {
        return String(Math.round(value * 100) / 100);
    }

    // -----------------------------------------
    // ∧∨ボタンの描画 / Drawing
    // -----------------------------------------
    /**
     * 山形（∧／∨）の極小ボタンを作成する。
     * 上下2つを隙間なく積んで1つの枠に見えるよう、枠線は外側の辺だけ描き（上ボタンは上側、下ボタンは下側）、
     * 継ぎ目に線は引かない
     * @param {Group|Panel} parent - 追加先
     * @param {string} direction - "up" または "down"
     * @param {Function} onClickFn - クリック時の処理
     * @returns {Group} ボタンとして使う group
     */
    function makeStepperChevronButton(parent, direction, onClickFn) {
        var buttonWidth = STEPPER_BUTTON_WIDTH;
        var buttonHeight = STEPPER_BUTTON_HEIGHT;
        var isUp = (direction === "up");
        var chevronBox = parent.add("group");
        chevronBox.margins = 0;
        chevronBox.spacing = 0;
        chevronBox.preferredSize = [buttonWidth, buttonHeight];
        chevronBox.minimumSize = [buttonWidth, buttonHeight];
        chevronBox.maximumSize = [buttonWidth, buttonHeight];
        chevronBox.isPressed = false;
        chevronBox.isStepperButton = true; /* redrawSteppersIn() の目印 / marker for redrawSteppersIn() */

        chevronBox.onDraw = function () {
            var boxGraphics = chevronBox.graphics;
            /* 自作描画は自動でディムにならないため、無効なら薄い色で描く。親の無効化は子の enabled に出ないので親も見る
               Custom drawing is not dimmed automatically; the parent's state does not reach the child's enabled */
            var isDimmed = !isStepperEnabledInTree(chevronBox);

            /* 枠線の内側の地（押下中は押下色） / background inside the frame, pressed color while pressed */
            var fillColor = isDimmed ? STEPPER_DIM_FILL_COLOR : (chevronBox.isPressed ? STEPPER_PRESSED_COLOR : STEPPER_FILL_COLOR);
            boxGraphics.newPath();
            boxGraphics.rectPath(1, isUp ? 1 : 0, buttonWidth - 2, buttonHeight - 1);
            boxGraphics.fillPath(boxGraphics.newBrush(boxGraphics.BrushType.SOLID_COLOR, fillColor));

            drawStepperFrame(boxGraphics, buttonWidth, buttonHeight, isUp, isDimmed ? STEPPER_DIM_FRAME_COLOR : STEPPER_FRAME_COLOR);
            drawStepperChevron(boxGraphics, buttonWidth, buttonHeight, isUp, isDimmed ? STEPPER_DIM_CHEVRON_COLOR : STEPPER_CHEVRON_COLOR);
        };

        /**
         * 押下状態を変えて描き直す
         * @param {boolean} isPressed - 押下中なら true
         * @returns {void}
         */
        function repaint(isPressed) {
            if (chevronBox.isPressed === isPressed) return;
            chevronBox.isPressed = isPressed;
            redrawStepperGroup(chevronBox);
        }
        chevronBox.addEventListener("mousedown", function () {
            if (!isStepperEnabledInTree(chevronBox)) return;
            repaint(true);
            if (onClickFn) onClickFn();
        });
        chevronBox.addEventListener("mouseup", function () { repaint(false); });
        /* 押したまま外へ出たときも押下色を残さない / reset when the pointer leaves while pressed */
        chevronBox.addEventListener("mouseout", function () { repaint(false); });
        return chevronBox;
    }

    /**
     * 外側の辺だけの枠を描く（角は丸める）。継ぎ目側は開けておき、上下2つで1つの枠に見せる。
     * ScriptUI は円弧を描けないため、角丸は短い線分で近似する
     * @param {ScriptUIGraphics} boxGraphics - 描画先
     * @param {number} boxWidth - ボタンの幅
     * @param {number} boxHeight - ボタンの高さ
     * @param {boolean} isUp - 上のボタンなら true（上側に枠を描く）
     * @param {number[]} frameColor - [r, g, b, a]
     * @returns {void}
     */
    function drawStepperFrame(boxGraphics, boxWidth, boxHeight, isUp, frameColor) {
        var frameLeft = 0.5;
        var frameRight = boxWidth - 0.5;
        var outerY = isUp ? 0.5 : boxHeight - 0.5;
        var seamY = isUp ? boxHeight : 0;
        var towardSeam = isUp ? 1 : -1; /* 外側の辺から継ぎ目へ向かう向き / direction from the outer edge to the seam */
        var radius = STEPPER_CORNER_RADIUS;
        var arcSteps = 4; /* 角丸1つを何本の線分で近似するか / segments per corner */
        var angle, k;

        boxGraphics.newPath();
        boxGraphics.moveTo(frameLeft, seamY);
        /* 左の角丸 / left corner */
        for (k = 0; k <= arcSteps; k++) {
            angle = (Math.PI / 2) * k / arcSteps;
            boxGraphics.lineTo(frameLeft + radius - radius * Math.cos(angle), outerY + towardSeam * (radius - radius * Math.sin(angle)));
        }
        /* 右の角丸 / right corner */
        for (k = 0; k <= arcSteps; k++) {
            angle = (Math.PI / 2) * k / arcSteps;
            boxGraphics.lineTo(frameRight - radius + radius * Math.sin(angle), outerY + towardSeam * (radius - radius * Math.cos(angle)));
        }
        boxGraphics.lineTo(frameRight, seamY);
        boxGraphics.strokePath(boxGraphics.newPen(boxGraphics.PenType.SOLID_COLOR, frameColor, 1));
    }

    /**
     * 山形（∧／∨）を描く。文字グリフの▲▼は上下で大きさやベースラインが揃わないため、線で描く
     * @param {ScriptUIGraphics} boxGraphics - 描画先
     * @param {number} boxWidth - ボタンの幅
     * @param {number} boxHeight - ボタンの高さ
     * @param {boolean} isUp - ∧なら true、∨なら false
     * @param {number[]} chevronColor - [r, g, b, a]
     * @returns {void}
     */
    function drawStepperChevron(boxGraphics, boxWidth, boxHeight, isUp, chevronColor) {
        var centerX = boxWidth / 2;
        var centerY = isUp ? boxHeight / 2 + 0.5 : boxHeight / 2 - 0.5; /* 継ぎ目から少し離す / nudged away from the seam */
        var halfWidth = 3.6; /* 山形の半幅（高さ1.8に対して開き約127°） / half width of the chevron */
        var tipOffsetY = isUp ? -1.8 : 1.8; /* 頂点の中心からのずれ（上向きは上、下向きは下） */
        boxGraphics.newPath();
        boxGraphics.moveTo(centerX - halfWidth, centerY - tipOffsetY);
        boxGraphics.lineTo(centerX, centerY + tipOffsetY);
        boxGraphics.lineTo(centerX + halfWidth, centerY - tipOffsetY);
        boxGraphics.strokePath(boxGraphics.newPen(boxGraphics.PenType.SOLID_COLOR, chevronColor, 1.2));
    }

    /**
     * 入力欄にフォーカスを移す
     * @param {EditText} numberInput - 対象の入力欄
     * @returns {void}
     */
    function focusNumberInput(numberInput) {
        numberInput.active = false; /* 一度外さないとフォーカスが移らないことがある / reset first or focus may not move */
        numberInput.active = true;
    }

    /**
     * コントロールと、その親をたどってすべて有効かを返す（親の無効化は子の enabled に出ない）
     * @param {Object} control - 対象のコントロール
     * @returns {boolean} すべて有効なら true
     */
    function isStepperEnabledInTree(control) {
        for (var node = control; node; node = node.parent) {
            if (!node.enabled) return false;
        }
        return true;
    }

    /**
     * コンテナ以下にある∧∨ボタンをすべて描き直す。行やパネルの enabled を切り替えたあとに呼ぶ
     * @param {Object} container - 行・グループ・パネルなど
     * @returns {void}
     */
    function redrawSteppersIn(container) {
        if (!container.children) return;
        /* 表示前は show() のときに描かれるので、木をたどらない / before the window is shown, show() draws them anyway */
        if (!isStepperWindowVisible(container)) return;
        for (var i = 0; i < container.children.length; i++) {
            var child = container.children[i];
            if (child.isStepperButton) redrawStepperGroup(child);
            else redrawSteppersIn(child);
        }
    }

    /**
     * group の onDraw を呼び直す。group には notify() が無いため、隠して再表示して描き直させる
     * @param {Group} targetGroup - 描き直す group
     * @returns {void}
     */
    function redrawStepperGroup(targetGroup) {
        /* 表示前の hide/show は1回ごとにレイアウトし直して遅い / before show, each hide/show relayouts the window and is slow */
        if (!isStepperWindowVisible(targetGroup)) return;
        targetGroup.hide();
        targetGroup.show();
    }

    /**
     * コントロールのあるウィンドウが表示中かを返す（表示前の描き直しを省くため）
     * @param {Object} control - コントロール・グループ・ウィンドウ
     * @returns {boolean} 表示中なら true（判定できなければ true）
     */
    function isStepperWindowVisible(control) {
        var ownerWindow = control.window || control;
        return ownerWindow.visible !== false;
    }

    // ステップボタン（再利用パーツ）ここまで / End of the reusable stepper

    /**
     * 例外オブジェクトから表示用の詳細文字列を取り出す
     * @param {object} e - 例外オブジェクトまたは文字列
     * @returns {string} 表示用の詳細文字列
     */
    function SC_getErrorDetailText(e) {
        if (e === undefined || e === null) return "";
        try {
            if (typeof e === "string") return e;
            if (e && e.message) return String(e.message);
            return String(e);
        } catch (err) {
            return "";
        }
    }

    /**
     * ラベルエントリと任意のエラーをアラート表示する
     * @param {object} entry - ja / en を持つラベル定義
     * @param {object} e - 併記する例外オブジェクト。省略可
     * @returns {void}
     */
    function SC_alert(entry, e) {
        try {
            var msg = getLabel(entry);
            var detail = SC_getErrorDetailText(e);
            if (detail) msg += "\n\n" + labelText(LABELS.label.errorDetails) + "\n" + detail;
            alert(msg);
        } catch (err) { }
    }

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

    // ========================
    // 配置処理ヘルパー / Placement helpers
    // - 配置前のページ番号指定 / page number to import
    // - 配置サイズの計測 / page size measurement
    // - レイアウト計算 / layout
    // - アートボードの作成 / 更新 / artboard creation and update
    // - 単ページの配置 / placing a single page
    // - 指定範囲が見える表示倍率への調整 / zooming to fit a range
    // ========================

    /* PDF の取り込みページ番号の環境設定キー / Preference key of the PDF page number to import */
    var PDF_PAGE_NUMBER_PREFERENCE_KEY = "plugin/PDFImport/PageNumber";

    /* 控えた取り込みページ番号として信じる上限（未登録のキーは 110215453 のような無意味な値を返す）
       Largest page number trusted as a saved value (an unregistered key returns a meaningless value such as 110215453) */
    var PDF_PAGE_NUMBER_MAX = 100000;

    /**
     * PDF 取り込みページ番号を環境設定にセットする
     * @param {number} pageNum - 取り込むページ番号
     * @returns {void}
     */
    function placementSetImportPageNumber(pageNum) {
        var n = parseInt(pageNum, 10);
        if (isNaN(n) || n < 1) n = 1;
        try {
            app.preferences.setIntegerPreference(PDF_PAGE_NUMBER_PREFERENCE_KEY, n);
        } catch (e) { }
    }

    /**
     * 今の取り込みページ番号を控える（配置後に元へ戻すため）
     * @returns {number} 取り込みページ番号。読めない・範囲外なら 1
     */
    function placementSnapshotImportPageNumber() {
        try {
            var pageNum = app.preferences.getIntegerPreference(PDF_PAGE_NUMBER_PREFERENCE_KEY);
            if (pageNum >= 1 && pageNum <= PDF_PAGE_NUMBER_MAX) return pageNum;
        } catch (e) { }
        return 1;
    }

    /**
     * 指定ページを一時配置してサイズを計測する
     * @param {Layer} measureLayer - 一時配置する先のレイヤー
     * @param {File} fileObj - 読み込み元ファイル
     * @param {number} pageNum - 計測するページ番号
     * @param {number} cropMode - トリミング指定（CropTo の値）
     * @returns {object} width と height を持つオブジェクト
     */
    function placementMeasurePlacedPageSize(measureLayer, fileObj, pageNum, cropMode) {
        if (isPdfLikeFile(fileObj)) {
            SC_setPdfCropPreference(cropMode);
        }
        placementSetImportPageNumber(pageNum);

        var measureItem = null;
        try {
            measureItem = measureLayer.placedItems.add();
            measureItem.file = fileObj;
            return {
                width: measureItem.width,
                height: measureItem.height
            };
        } finally {
            if (measureItem) {
                try { measureItem.remove(); } catch (e) { }
            }
        }
    }

    /**
     * 各ページの素のサイズを求める。PDF から読めたページはその大きさを使い（配置したときの寸法と一致する）、
     * 読めないページだけ一時配置して測る。一時配置は計測用の一時レイヤーに置くので、作業中のレイヤーがロック・非表示でも測れる
     * @param {Document} targetDoc - 一時配置するドキュメント
     * @param {File} fileObj - 読み込み元ファイル
     * @param {Array} targetPages - 対象ページ番号の配列
     * @param {number} cropMode - トリミング指定（CropTo の値）
     * @param {Object[]|null} pageInfos - readPdfPageBoxes() の戻り値
     * @returns {Array} 計測結果の配列。計測できなかったページは null
     */
    function placementMeasurePages(targetDoc, fileObj, targetPages, cropMode, pageInfos) {
        var measured = [];
        var measureLayer = null;
        var previousActiveLayer = null;
        try {
            for (var i = 0; i < targetPages.length; i++) {
                var pageNum = parseInt(targetPages[i], 10);
                if (isNaN(pageNum) || pageNum < 1) pageNum = 1;
                var pageInfo = pageInfos ? pageInfos[pageNum - 1] : null;
                if (pageInfo) {
                    var boxSize = getPdfPageSize(pageInfo, cropMode);
                    measured.push({ page: pageNum, width: boxSize.width, height: boxSize.height });
                    continue;
                }
                try {
                    if (!measureLayer) {
                        previousActiveLayer = targetDoc.activeLayer;
                        measureLayer = targetDoc.layers.add();
                    }
                    var size = placementMeasurePlacedPageSize(measureLayer, fileObj, pageNum, cropMode);
                    measured.push({ page: pageNum, width: size.width, height: size.height });
                } catch (e) {
                    measured.push(null); /* 計測できないページ / Page that cannot be measured */
                }
            }
        } finally {
            if (measureLayer) {
                try { measureLayer.remove(); } catch (e) { }
                try { targetDoc.activeLayer = previousActiveLayer; } catch (e) { }
            }
        }
        return measured;
    }

    /**
     * 見開き（横長）のページを左右の半ページ2つに分ける（DOM は参照しない）
     * 偶数ページが右なら右半分、左なら左半分を先に並べる
     * @param {Array} measured - placementMeasurePages() の戻り値
     * @param {boolean} evenPageOnRight - 偶数ページを右に置くなら true
     * @returns {Array} 半ページには half（"left" / "right"）が付いた計測結果の配列
     */
    function placementSplitSpreads(measured, evenPageOnRight) {
        var pieces = [];
        for (var i = 0; i < measured.length; i++) {
            var m = measured[i];
            if (!m || m.width <= m.height * SPREAD_ASPECT_RATIO) {
                pieces.push(m);
                continue;
            }
            var halfWidth = m.width / 2;
            var firstHalf = evenPageOnRight ? "right" : "left";
            var secondHalf = evenPageOnRight ? "left" : "right";
            pieces.push({ page: m.page, half: firstHalf, width: halfWidth, height: m.height });
            pieces.push({ page: m.page, half: secondHalf, width: halfWidth, height: m.height });
        }
        return pieces;
    }

    /**
     * 計測結果から各ページの配置位置と全体サイズを求める（DOM は参照しない）
     * @param {Array} measured - placementMeasurePages() の戻り値
     * @param {number} scaleFactor - 配置倍率（1 = 100%）
     * @param {number} gap - ページ間の間隔（pt）
     * @param {number} colsPerRow - 1 行あたりの列数。0 は自動
     * @returns {object} slots（配置位置の配列。半ページは half 付き）と width / height を持つオブジェクト
     */
    function placementBuildLayout(measured, scaleFactor, gap, colsPerRow) {
        var slots = [];
        var nextX = 0;
        var topY = 0;
        var colCount = 0;
        var rowMaxH = 0; /* 現在の行で最も高いページの高さ / Tallest page height in the current row */
        var maxRight = 0;
        var minBottom = 0;

        for (var i = 0; i < measured.length; i++) {
            var m = measured[i];
            if (!m) {
                slots.push(null);
                continue;
            }

            var pageW = m.width * scaleFactor;
            var pageH = m.height * scaleFactor;

            /* 指定列数に達した、または行幅が上限を超えるとき次の行へ折り返す
               Wrap to the next row when the column count or the row width limit is reached */
            var wrapByCol = colsPerRow > 0 && colCount >= colsPerRow;
            var wrapByEdge = colsPerRow === 0 && nextX > 0 && nextX + pageW > unitToPt(MAX_AUTO_ROW_WIDTH_IN, UNITS[0]);
            if (wrapByCol || wrapByEdge) {
                topY -= rowMaxH + gap;
                nextX = 0;
                rowMaxH = 0;
                colCount = 0;
            }

            slots.push({ page: m.page, half: m.half || null, x: nextX, y: topY, width: pageW, height: pageH });

            if (nextX + pageW > maxRight) maxRight = nextX + pageW;
            if (topY - pageH < minBottom) minBottom = topY - pageH;

            nextX += pageW + gap;
            colCount++;
            if (pageH > rowMaxH) rowMaxH = pageH;
        }

        return { slots: slots, width: maxRight, height: -minBottom };
    }

    /**
     * レイヤーにオブジェクトを置けるか（そのレイヤーと親のレイヤーがすべてロックされておらず、表示されているか）を返す
     * @param {Layer} targetLayer - 対象のレイヤー
     * @returns {boolean} 置けるなら true
     */
    function isLayerEditable(targetLayer) {
        for (var layerNode = targetLayer; layerNode && layerNode.typename === "Layer"; layerNode = layerNode.parent) {
            if (layerNode.locked || !layerNode.visible) return false;
        }
        return true;
    }

    /**
     * 1 枚目はアクティブアートボードを再利用し、以降は新規追加する
     * @param {Document} targetDoc - 対象ドキュメント
     * @param {number} activeIdx - アクティブアートボードのインデックス
     * @param {Array} abRect - アートボードの矩形 [left, top, right, bottom]
     * @param {number} abCount - これまでに用意したアートボード数
     * @returns {number} 更新後のアートボード数
     */
    function placementUseOrAddArtboard(targetDoc, activeIdx, abRect, abCount) {
        if (abCount === 0) {
            targetDoc.artboards[activeIdx].artboardRect = abRect;
        } else {
            targetDoc.artboards.add(abRect);
        }
        return abCount + 1;
    }

    /**
     * ページを配置する（必要なら倍率を適用）
     * @param {Document} targetDoc - 対象ドキュメント
     * @param {File} fileObj - 読み込み元ファイル
     * @param {number} pageNum - 配置するページ番号
     * @param {Array} pos - 配置位置 [left, top]
     * @param {number} cropMode - トリミング指定（CropTo の値）
     * @param {number} scalePct - 配置倍率（%）
     * @returns {PlacedItem} 配置したアイテム
     */
    function placementPlacePage(targetDoc, fileObj, pageNum, pos, cropMode, scalePct) {
        if (isPdfLikeFile(fileObj)) {
            SC_setPdfCropPreference(cropMode);
        }
        placementSetImportPageNumber(pageNum);

        var item = targetDoc.placedItems.add();
        item.file = fileObj;

        if (typeof scalePct === "number" && scalePct !== 100) {
            item.resize(scalePct, scalePct);
        }
        /* resize() の基準点は position と無関係なため、スケール後に左上位置を確定させる
           resize() uses its own anchor, so set the top-left position after scaling */
        item.position = pos;
        return item;
    }

    /**
     * 矩形群 [left, top, right, bottom] の和を求める
     * @param {Array} rects - 矩形の配列
     * @returns {Array} 外接矩形。求められない場合は null
     */
    function placementUnionRects(rects) {
        var union = null;
        for (var i = 0; i < rects.length; i++) {
            var r = rects[i];
            if (!r || r.length !== 4) continue;
            if (!union) {
                union = [r[0], r[1], r[2], r[3]];
                continue;
            }
            if (r[0] < union[0]) union[0] = r[0];
            if (r[1] > union[1]) union[1] = r[1];
            if (r[2] > union[2]) union[2] = r[2];
            if (r[3] < union[3]) union[3] = r[3];
        }
        return union;
    }

    /**
     * 全アートボードの外接範囲を求める
     * @param {Document} targetDoc - 対象ドキュメント
     * @returns {Array} 外接矩形。求められない場合は null
     */
    function placementGetArtboardsBounds(targetDoc) {
        if (!targetDoc || !targetDoc.artboards) return null;
        var rects = [];
        for (var i = 0; i < targetDoc.artboards.length; i++) {
            rects.push(targetDoc.artboards[i].artboardRect);
        }
        return placementUnionRects(rects);
    }

    /**
     * 複数アイテムの可視境界の和を求める
     * @param {Array} items - 対象アイテムの配列
     * @returns {Array} 外接矩形。求められない場合は null
     */
    function placementGetItemsVisibleBounds(items) {
        if (!items) return null;
        var rects = [];
        for (var i = 0; i < items.length; i++) {
            var it = items[i];
            if (!it) continue;
            try {
                rects.push(it.visibleBounds);
            } catch (e) {
                try { rects.push(it.geometricBounds); } catch (err) { }
            }
        }
        return placementUnionRects(rects);
    }

    /**
     * 指定した範囲全体が見えるよう表示倍率と表示位置を調整する
     * @param {Document} targetDoc - 対象ドキュメント
     * @param {Array} bounds - 表示したい矩形 [left, top, right, bottom]
     * @returns {void}
     */
    function placementFitBoundsInView(targetDoc, bounds) {
        if (!targetDoc || !bounds) return;

        try {
            app.activeDocument = targetDoc;
        } catch (e) { }

        try {
            var view = targetDoc.activeView;
            if (!view) return;

            var unionWidth = bounds[2] - bounds[0];
            var unionHeight = bounds[1] - bounds[3];
            if (unionWidth <= 0 || unionHeight <= 0) return;

            var currentBounds = view.bounds;
            var currentWidth = currentBounds[2] - currentBounds[0];
            var currentHeight = currentBounds[1] - currentBounds[3];
            var currentZoom = view.zoom;
            if (!(currentWidth > 0) || !(currentHeight > 0) || !(currentZoom > 0)) return;

            var paddingScale = 0.9;
            var zoomX = currentZoom * (currentWidth / unionWidth);
            var zoomY = currentZoom * (currentHeight / unionHeight);

            view.centerPoint = [
                (bounds[0] + bounds[2]) / 2,
                (bounds[1] + bounds[3]) / 2
            ];
            view.zoom = Math.min(zoomX, zoomY) * paddingScale;
        } catch (e) { }
    }

    /**
     * 最大キャンバス範囲を求める（OMOTI 氏のアイデア）
     * @param {Document} targetDoc - 対象ドキュメント
     * @returns {Array} キャンバスの矩形 [left, top, right, bottom]
     */
    function getLargestCanvasBounds(targetDoc) {
        var LARGEST_SIZE = 16383;
        try {
            var tempLayer = targetDoc.layers.add();
            var tempText = tempLayer.textFrames.add();
            var left = tempText.matrix.mValueTX;
            var top = tempText.matrix.mValueTY;
            tempLayer.remove();
            return [left, top, left + LARGEST_SIZE, top - LARGEST_SIZE];
        } catch (e) {
            var half = LARGEST_SIZE / 2;
            return [-half, half, half, -half];
        }
    }

    /**
     * 配置先の新規ドキュメントを作成してアクティブにする。サイズは最初に並べるページに合わせる
     * @param {DocumentColorSpace} colorSpace - カラーモード
     * @param {object} layout - placementBuildLayout() の戻り値
     * @param {Document} fallbackDoc - 並べるページが無いときにサイズを借りるドキュメント
     * @returns {Document} 作成したドキュメント
     */
    function createOutputDocument(colorSpace, layout, fallbackDoc) {
        var firstSlot = null;
        for (var i = 0; i < layout.slots.length && !firstSlot; i++) {
            firstSlot = layout.slots[i];
        }
        var docWidth = firstSlot ? firstSlot.width : fallbackDoc.width;
        var docHeight = firstSlot ? firstSlot.height : fallbackDoc.height;

        var outputDoc = app.documents.add(colorSpace, docWidth, docHeight);

        /* ラスタライズ効果解像度の設定に失敗しても配置は続ける / Keep placing even if the raster resolution cannot be set */
        try {
            var rasterSettings = outputDoc.rasterEffectSettings;
            rasterSettings.resolution = NEW_DOCUMENT_RASTER_RESOLUTION;
            outputDoc.rasterEffectSettings = rasterSettings;
        } catch (e) { }

        app.activeDocument = outputDoc;
        return outputDoc;
    }

    // =========================================
    // ケイ処理ヘルパー / Stroke helpers
    // =========================================

    /**
     * 配置アイテムの外接矩形（または指定した矩形）でクリッピングマスクグループを作成する
     * @param {PlacedItem} placedItem - 対象の配置アイテム
     * @param {number[]} [clipRect] - マスクの矩形 [left, top, right, bottom]。省略時は配置アイテムの外接矩形
     * @returns {GroupItem} 作成したクリッピンググループ
     */
    function keiCreateClippingMaskGroup(placedItem, clipRect) {
        var targetLayer = placedItem.layer;
        var rect = clipRect
            ? targetLayer.pathItems.rectangle(clipRect[1], clipRect[0], clipRect[2] - clipRect[0], clipRect[1] - clipRect[3])
            : targetLayer.pathItems.rectangle(placedItem.top, placedItem.left, placedItem.width, placedItem.height);
        rect.stroked = false;
        rect.filled = false;

        var groupItem = targetLayer.groupItems.add();
        placedItem.moveToBeginning(groupItem);
        rect.moveToBeginning(groupItem);
        groupItem.clipped = true;

        return groupItem;
    }

    /**
     * 角丸 LiveEffect を適用する
     * @param {PageItem} targetItem - 対象アイテム
     * @param {number} radius - 角丸の半径（pt）
     * @returns {void}
     */
    function keiApplyRoundCornersLiveEffect(targetItem, radius) {
        if (!targetItem) return;
        var r = Number(radius);
        if (isNaN(r) || r <= 0) return;
        var xml = '<LiveEffect name="Adobe Round Corners"><Dict data="R radius ' + r + ' "/></LiveEffect>';
        try {
            targetItem.applyEffect(xml);
        } catch (e) { }
    }

    /**
     * 配置アイテムにケイ処理を適用する
     * @param {Document} targetDoc - 対象ドキュメント
     * @param {PageItem} placedItem - 対象の配置アイテム。見開きの半ページは切り抜き済みのクリップグループ
     * @param {object} keiOpts - mode / roundCorners / roundRadius を持つ設定
     * @returns {PageItem} 処理後のアイテム。処理しない場合は元のアイテム
     */
    function keiApplyToPlacedItem(targetDoc, placedItem, keiOpts) {
        if (!keiOpts || !placedItem) return placedItem;

        if (keiOpts.mode === 'clipGroup') {
            /* 半ページはすでにクリップグループなので包み直さない / A half page is already a clip group */
            var isClipGroup = placedItem.typename === "GroupItem" && placedItem.clipped;
            var group = isClipGroup ? placedItem : keiCreateClippingMaskGroup(placedItem);

            if (keiOpts.roundCorners && keiOpts.roundRadius > 0) {
                keiApplyRoundCornersLiveEffect(group, keiOpts.roundRadius);
            }

            targetDoc.selection = [group];
            app.executeMenuCommand('Adobe New Stroke Shortcut');
            app.executeMenuCommand('Live Pathfinder Exclude');
            targetDoc.selection = null;
            return group;
        }

        return placedItem;
    }

    // =========================================
    // 配置時のトリミング設定 / Crop setting for placement
    // 効くのは plugin/PDFImport/CropTo だけ。値は 0=アート（ArtBox）/ 1=トリミング（CropBox）/ 2=仕上がり（TrimBox）/ 3=裁ち落とし（BleedBox）/ 4=メディア（実測）
    // Only plugin/PDFImport/CropTo takes effect: 0 Art / 1 Crop / 2 Trim / 3 Bleed / 4 Media (measured)
    // =========================================

    /* トリミングの初期選択。ドロップダウンの番号が CropTo の値と一致する（1 = トリミング / CropBox）。AI ファイルは常にこの値
       Default crop; the dropdown index equals the CropTo value (1 = Crop / CropBox). AI files always use it */
    var DEFAULT_CROP_MODE = 1;

    /* PDF 配置時のトリミングの環境設定キー / Preference key of the crop for placed PDFs */
    var PDF_CROP_PREFERENCE_KEY = "plugin/PDFImport/CropTo";

    /* 控えたトリミングの値として信じる上限（未登録のキーは無意味な値を返す）/ Largest CropTo value trusted as saved (an unregistered key returns a meaningless value) */
    var PDF_CROP_VALUE_MAX = 7;

    /**
     * 配置時のトリミングを環境設定にセットする
     * @param {number} cropVal - CropTo の値
     * @returns {void}
     */
    function SC_setPdfCropPreference(cropVal) {
        try {
            app.preferences.setIntegerPreference(PDF_CROP_PREFERENCE_KEY, cropVal);
        } catch (e) { }
    }

    /**
     * 今のトリミングの環境設定を控える
     * @returns {number|null} CropTo の値。読めない・範囲外なら null
     */
    function SC_snapshotPdfCropPreference() {
        try {
            var cropVal = app.preferences.getIntegerPreference(PDF_CROP_PREFERENCE_KEY);
            if (cropVal >= 0 && cropVal <= PDF_CROP_VALUE_MAX) return cropVal;
        } catch (e) { }
        return null;
    }

    /**
     * 控えたトリミングの環境設定に戻す
     * @param {number|null} snapshot - SC_snapshotPdfCropPreference() の戻り値（null なら戻さない）
     * @returns {void}
     */
    function SC_restorePdfCropPreference(snapshot) {
        if (snapshot === null || snapshot === undefined) return;
        SC_setPdfCropPreference(snapshot);
    }

    // =========================================
    // 縮小図 / Layout thumbnail
    // 配置後の並びをダイアログの中に描く。並びの計算は配置と同じ placementSplitSpreads() / placementBuildLayout() を使う
    // Draws the placement layout in the dialog, using the same placementSplitSpreads() / placementBuildLayout() as the placement
    // =========================================

    var THUMBNAIL_UI_DARK = isDarkUI();
    var THUMBNAIL_COLORS = {
        background: THUMBNAIL_UI_DARK ? [0.16, 0.16, 0.16, 1] : [0.90, 0.90, 0.90, 1], /* 地 / background */
        page:       [1, 1, 1, 1],                                                     /* ページ / page */
        pageFrame:  THUMBNAIL_UI_DARK ? [0.55, 0.55, 0.55, 1] : [0.50, 0.50, 0.50, 1], /* ページの枠 / page frame */
        pageLabel:  [0.40, 0.40, 0.40, 1]                                             /* ページ番号 / page number */
    };

    // 縮小図（再利用パーツ） / Thumbnail canvas (reusable)

    var thumbnailFontCache = {}; /* 文字サイズごとの書体 / fonts per size */
    var THUMBNAIL_MEASURED_FONT_SIZE = 13; /* measureString が文字サイズの指定を無視するときに、実際に測っている文字サイズ（px） / size measureString really uses when it ignores the font size */
    var thumbnailIgnoresFontSize = null;   /* measureString だけが文字サイズの指定を無視するか（最初に測るときに調べる） / whether only measureString ignores the font size; checked on first use */

    /**
     * 縮小図を自作描画する描画域（group）を追加する
     * @param {Window|Panel|Group} parent - 追加先
     * @param {number[]} canvasSize - [幅, 高さ]（px）。fillWidth のときの幅は最小幅
     * @param {Function} drawFn - 描くたびに drawFn(canvasGraphics, canvasWidth, canvasHeight) で呼ぶ関数
     * @param {boolean} [fillWidth] - true なら親の幅いっぱいに伸ばす（ダイアログの幅は広げない）
     * @returns {Group} 描画域
     */
    function addThumbnailCanvas(parent, canvasSize, drawFn, fillWidth) {
        var thumbnailCanvas = parent.add("group");
        thumbnailCanvas.preferredSize = [canvasSize[0], canvasSize[1]];
        thumbnailCanvas.minimumSize = [canvasSize[0], canvasSize[1]];
        thumbnailCanvas.maximumSize = [fillWidth ? 10000 : canvasSize[0], canvasSize[1]];
        if (fillWidth) thumbnailCanvas.alignment = ["fill", "top"];
        thumbnailCanvas.onDraw = function () {
            var drawnSize = thumbnailCanvas.size;
            drawFn(thumbnailCanvas.graphics, drawnSize.width, drawnSize.height);
        };
        return thumbnailCanvas;
    }

    /**
     * 縮小図を描き直す（group には notify() が無いので、隠して再表示する）
     * @param {Group} thumbnailCanvas - addThumbnailCanvas() の戻り値
     * @returns {void}
     */
    function redrawThumbnailCanvas(thumbnailCanvas) {
        thumbnailCanvas.hide();
        thumbnailCanvas.show();
    }

    /**
     * 縮小図に矩形を塗る（rectPath の前に newPath を呼ばないとパスが重なって線画になる）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {number} left - 左（px）
     * @param {number} top - 上（px）
     * @param {number} width - 幅（px）
     * @param {number} height - 高さ（px）
     * @param {number[]} color - RGBA
     * @returns {void}
     */
    function fillThumbnailRect(canvasGraphics, left, top, width, height, color) {
        canvasGraphics.newPath();
        canvasGraphics.rectPath(left, top, width, height);
        canvasGraphics.fillPath(canvasGraphics.newBrush(canvasGraphics.BrushType.SOLID_COLOR, color));
    }

    /**
     * 縮小図に矩形の枠を描く（1px の線が内側に収まるよう 0.5px 内に寄せる）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {number} left - 左（px）
     * @param {number} top - 上（px）
     * @param {number} width - 幅（px）
     * @param {number} height - 高さ（px）
     * @param {number[]} color - RGBA
     * @returns {void}
     */
    function strokeThumbnailRect(canvasGraphics, left, top, width, height, color) {
        canvasGraphics.newPath();
        canvasGraphics.rectPath(left + 0.5, top + 0.5, Math.max(width - 1, 0), Math.max(height - 1, 0));
        canvasGraphics.strokePath(canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, color, 1));
    }

    /**
     * 縮小図の文字の書体を返す（作れない環境ではコントロールの書体を使う）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {number} fontSize - 文字サイズ（px。InDesign では無視される）
     * @returns {ScriptUIFont} 書体
     */
    function getThumbnailFont(canvasGraphics, fontSize) {
        if (thumbnailFontCache[fontSize]) return thumbnailFontCache[fontSize];
        try {
            thumbnailFontCache[fontSize] = ScriptUI.newFont(canvasGraphics.font.name, "REGULAR", fontSize);
        } catch (e) {
            thumbnailFontCache[fontSize] = canvasGraphics.font;
        }
        return thumbnailFontCache[fontSize];
    }

    /**
     * 文字列の幅と高さを、指定した書体の文字サイズで測る。
     * Illustrator の measureString は文字サイズの指定を無視して 13px 相当で測るので、比率で直す
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {string} text - 文字列
     * @param {ScriptUIFont} font - 書体
     * @returns {number[]} [幅, 高さ]（px）
     */
    function measureThumbnailText(canvasGraphics, text, font) {
        if (thumbnailIgnoresFontSize === null) {
            /* InDesign は描くときの文字サイズも無視するので、直さない / InDesign ignores the size when drawing too, so nothing to correct */
            thumbnailIgnoresFontSize = BridgeTalk.appName === "illustrator" &&
                readThumbnailTextSize(canvasGraphics, "MMMM", getThumbnailFont(canvasGraphics, 10))[0] ===
                readThumbnailTextSize(canvasGraphics, "MMMM", getThumbnailFont(canvasGraphics, 20))[0];
        }
        var measuredSize = readThumbnailTextSize(canvasGraphics, text, font);
        var sizeRatio = thumbnailIgnoresFontSize ? font.size / THUMBNAIL_MEASURED_FONT_SIZE : 1;
        return [measuredSize[0] * sizeRatio, measuredSize[1] * sizeRatio];
    }

    /**
     * measureString の戻り値を配列にそろえる（配列か {width, height} で返る）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {string} text - 文字列
     * @param {ScriptUIFont} font - 書体
     * @returns {number[]} [幅, 高さ]（px）
     */
    function readThumbnailTextSize(canvasGraphics, text, font) {
        var measured = canvasGraphics.measureString(text, font);
        if (measured.width !== undefined) return [measured.width, measured.height];
        return [measured[0], measured[1]];
    }

    // 縮小図（再利用パーツ）ここまで / End of the reusable thumbnail canvas

    /**
     * PDF のオブジェクトのうち、ページの大きさを読むのに使うもの（ページ・ページツリー・カタログ・配列）だけを控える。
     * 同じ番号は後から出たもの（増分更新）で上書きする
     * @param {Object} pdfObjects - 番号 → 本文の表（order に出てきた順も控える）
     * @param {string} objectNumber - オブジェクト番号
     * @param {string} objectText - obj から endobj（ストリームなら stream）までの本文
     * @returns {void}
     */
    function storePdfObject(pdfObjects, objectNumber, objectText) {
        /* ExtendScript は量指定と選択を入れ子にした正規表現を誤評価するので、分けて調べる
           ExtendScript misreads regexes that nest quantifiers and alternation, so test separately */
        var isTreeNode = /\/Type\s*\/Pages?\b/.test(objectText) || /\/Type\s*\/Catalog\b/.test(objectText);
        var isArray = /^\s*\[/.test(objectText);
        if (!isTreeNode && !isArray) return;
        pdfObjects.texts[objectNumber] = objectText;
        pdfObjects.order[objectNumber] = pdfObjects.count++;
    }

    /**
     * PDF ファイルを1行ずつ読み、ページ・ページツリー・カタログ・配列のオブジェクトを集める（ストリームの中身は控えない）
     * @param {File} fileObj - 読み込み元ファイル
     * @returns {{texts: Object, order: Object, count: number}} 番号 → 本文の表と出てきた順
     */
    function collectPdfObjects(fileObj) {
        var pdfObjects = { texts: {}, order: {}, count: 0 };
        var headerPattern = /(\d+)\s+\d+\s+obj\b/;
        var streamPattern = /\bstream\b/;
        var objectNumber = null;  /* 読んでいるオブジェクトの番号（外側なら null）/ number of the object being read (null outside) */
        var objectText = "";
        var isSkipping = false;   /* ストリームか長すぎる本文で、endobj まで読み飛ばす / skipping to endobj (stream or oversized body) */
        try {
            fileObj.encoding = "BINARY";
            fileObj.open("r");
            while (!fileObj.eof) {
                var restText = fileObj.readln();
                while (restText !== null) {
                    if (objectNumber === null) {
                        var headerMatch = headerPattern.exec(restText);
                        if (!headerMatch) break;
                        objectNumber = headerMatch[1];
                        objectText = "";
                        isSkipping = false;
                        restText = restText.substring(headerMatch.index + headerMatch[0].length);
                        continue;
                    }
                    var endIndex = restText.indexOf("endobj");
                    if (!isSkipping) {
                        var streamIndex = restText.search(streamPattern);
                        if (streamIndex >= 0 && (endIndex < 0 || streamIndex < endIndex)) {
                            /* ストリームは辞書の部分だけ控える / keep only the dictionary of a stream object */
                            objectText += restText.substring(0, streamIndex);
                            storePdfObject(pdfObjects, objectNumber, objectText);
                            isSkipping = true;
                            restText = restText.substring(streamIndex + 6);
                            continue;
                        }
                    }
                    if (endIndex >= 0) {
                        if (!isSkipping) storePdfObject(pdfObjects, objectNumber, objectText + restText.substring(0, endIndex));
                        objectNumber = null;
                        restText = restText.substring(endIndex + 6);
                        continue;
                    }
                    if (!isSkipping) {
                        objectText += restText + "\n";
                        if (objectText.length > PDF_OBJECT_TEXT_LIMIT) isSkipping = true;
                    }
                    break;
                }
            }
        } finally {
            try { fileObj.close(); } catch (e) { }
        }
        return pdfObjects;
    }

    /**
     * 辞書の中の矩形（/MediaBox など）を読む。間接参照なら参照先の配列を読む
     * @param {string} dictText - 辞書の本文
     * @param {string} boxName - キー名（"MediaBox" など）
     * @param {Object} pdfObjects - collectPdfObjects() の戻り値
     * @returns {number[]|null} [x1, y1, x2, y2]。無ければ null
     */
    function readPdfBox(dictText, boxName, pdfObjects) {
        /* 直接の配列か間接参照か（選択を入れ子にせず2つの正規表現で調べる）/ inline array or indirect reference, tested with two regexes */
        var arrayText = null;
        var inlineMatch = new RegExp("/" + boxName + "\\s*\\[([^\\]]*)\\]").exec(dictText);
        if (inlineMatch) {
            arrayText = inlineMatch[1];
        } else {
            var referenceMatch = new RegExp("/" + boxName + "\\s+(\\d+)\\s+\\d+\\s+R").exec(dictText);
            var referencedText = referenceMatch ? pdfObjects.texts[referenceMatch[1]] : null;
            var arrayMatch = referencedText ? /\[([^\]]*)\]/.exec(referencedText) : null;
            if (!arrayMatch) return null;
            arrayText = arrayMatch[1];
        }
        var numbers = arrayText.replace(/^\s+|\s+$/g, "").split(/\s+/);
        if (numbers.length !== 4) return null;
        var box = [];
        for (var i = 0; i < 4; i++) {
            var value = parseFloat(numbers[i]);
            if (isNaN(value)) return null;
            box.push(value);
        }
        return box;
    }

    /* readPdfPageBoxes() の結果を、ファイルと更新日時ごとに1件だけ控える（ページ数・縮小図・配置で読み直さない）
       Keeps the last readPdfPageBoxes() result per file and modification date, so the page count, thumbnail and placement share it */
    var pdfPageBoxesCache = { key: null, pageInfos: null };

    /**
     * PDF のページツリーをたどり、ページごとの矩形（メディア・トリミング・仕上がり・裁ち落とし・アート）を、ページ順に読む。
     * 一時配置はせず、ファイルの文字列だけから読む。ページ情報が圧縮されている（オブジェクトストリーム）など読めないときは null。
     * 同じファイル（更新日時も同じ）は2回目から控えた結果を返す
     * @param {File} fileObj - 読み込み元ファイル（PDF か、PDF 互換の AI）
     * @returns {Object[]|null} ページごとの { mediaBox, cropBox, trimBox, bleedBox, artBox }
     */
    function readPdfPageBoxes(fileObj) {
        var cacheKey = fileObj.fsName + "|" + fileObj.modified;
        if (pdfPageBoxesCache.key === cacheKey) return pdfPageBoxesCache.pageInfos;
        var pageInfos = readPdfPageBoxesFromFile(fileObj);
        pdfPageBoxesCache.key = cacheKey;
        pdfPageBoxesCache.pageInfos = pageInfos;
        return pageInfos;
    }

    /**
     * readPdfPageBoxes() の本体。ファイルを読んでページごとの矩形を求める
     * @param {File} fileObj - 読み込み元ファイル（PDF か、PDF 互換の AI）
     * @returns {Object[]|null} ページごとの { mediaBox, cropBox, trimBox, bleedBox, artBox }。読めなければ null
     */
    function readPdfPageBoxesFromFile(fileObj) {
        var pdfObjects;
        try {
            pdfObjects = collectPdfObjects(fileObj);
        } catch (e) {
            return null;
        }

        /* 最後に出てきたカタログからページツリーの根をたどる / start from the last catalog in the file */
        var catalogText = null, catalogOrder = -1;
        for (var objectNumber in pdfObjects.texts) {
            if (!pdfObjects.texts.hasOwnProperty(objectNumber)) continue;
            var candidateText = pdfObjects.texts[objectNumber];
            if (/\/Type\s*\/Catalog\b/.test(candidateText) && pdfObjects.order[objectNumber] > catalogOrder) {
                catalogText = candidateText;
                catalogOrder = pdfObjects.order[objectNumber];
            }
        }
        var rootMatch = catalogText ? /\/Pages\s+(\d+)\s+\d+\s+R/.exec(catalogText) : null;
        if (!rootMatch) return null;

        var pageInfos = [];
        var visitedNodes = {};

        /**
         * ページツリーの節を再帰的にたどる（MediaBox・CropBox は親から引き継ぐ）
         * @param {string} nodeNumber - 節のオブジェクト番号
         * @param {Object} inherited - 親から引き継ぐ { mediaBox, cropBox }
         * @param {number} depth - 深さ（壊れたファイルで止まらないための上限に使う）
         * @returns {boolean} たどれたら true
         */
        function walkPageTree(nodeNumber, inherited, depth) {
            var nodeText = pdfObjects.texts[nodeNumber];
            if (!nodeText || visitedNodes[nodeNumber] || depth > 64) return false;
            visitedNodes[nodeNumber] = true;
            var nodeInherited = {
                mediaBox: readPdfBox(nodeText, "MediaBox", pdfObjects) || inherited.mediaBox,
                cropBox: readPdfBox(nodeText, "CropBox", pdfObjects) || inherited.cropBox
            };
            if (/\/Type\s*\/Pages\b/.test(nodeText)) {
                var kidsMatch = /\/Kids\s*\[([^\]]*)\]/.exec(nodeText);
                if (!kidsMatch) return false;
                var kidPattern = /(\d+)\s+\d+\s+R/g;
                var kidMatch;
                while ((kidMatch = kidPattern.exec(kidsMatch[1])) !== null) {
                    if (!walkPageTree(kidMatch[1], nodeInherited, depth + 1)) return false;
                }
                return true;
            }
            if (!nodeInherited.mediaBox) return false;
            pageInfos.push({
                mediaBox: nodeInherited.mediaBox,
                cropBox: nodeInherited.cropBox || nodeInherited.mediaBox,
                trimBox: readPdfBox(nodeText, "TrimBox", pdfObjects),
                bleedBox: readPdfBox(nodeText, "BleedBox", pdfObjects),
                artBox: readPdfBox(nodeText, "ArtBox", pdfObjects)
            });
            return true;
        }

        if (!walkPageTree(rootMatch[1], { mediaBox: null, cropBox: null }, 0)) return null;
        return (pageInfos.length > 0) ? pageInfos : null;
    }

    /**
     * トリミングの指定に対応する矩形から、配置したときの幅と高さ（pt）を求める。
     * 仕上がり・裁ち落とし・アートの矩形が無ければトリミングの矩形を使う。
     * Illustrator は配置するとき /Rotate と /UserUnit を見ないので、ここでも使わない（どれも配置した寸法と一致することを実測）
     * @param {Object} pageInfo - readPdfPageBoxes() の要素
     * @param {number} cropMode - トリミング指定（CropTo の値。0 アート / 1 トリミング / 2 仕上がり / 3 裁ち落とし / 4 メディア）
     * @returns {{width: number, height: number}} 幅と高さ（pt）
     */
    function getPdfPageSize(pageInfo, cropMode) {
        var box = pageInfo.cropBox;
        if (cropMode === 0 && pageInfo.artBox) box = pageInfo.artBox;
        if (cropMode === 2 && pageInfo.trimBox) box = pageInfo.trimBox;
        if (cropMode === 3 && pageInfo.bleedBox) box = pageInfo.bleedBox;
        if (cropMode === 4) box = pageInfo.mediaBox;
        return { width: Math.abs(box[2] - box[0]), height: Math.abs(box[3] - box[1]) };
    }

    /**
     * 対象ページを、PDF から読んだ各ページの大きさで並べた配置結果を求める
     * @param {number[]} targetPages - 対象ページ番号
     * @param {Object[]|null} pageInfos - readPdfPageBoxes() の戻り値
     * @param {number} cropMode - トリミング指定（CropTo の値）
     * @param {object} layoutOptions - splitSpreads / evenPageOnRight / scaleFactor / gap / colsPerRow
     * @returns {object|null} placementBuildLayout() の戻り値（大きさを読めないページがあれば null）
     */
    function buildPlacementThumbnail(targetPages, pageInfos, cropMode, layoutOptions) {
        if (!pageInfos) return null;
        var measured = [];
        for (var i = 0; i < targetPages.length; i++) {
            var pageInfo = pageInfos[targetPages[i] - 1];
            if (!pageInfo) return null;
            var pageSize = getPdfPageSize(pageInfo, cropMode);
            measured.push({ page: targetPages[i], width: pageSize.width, height: pageSize.height });
        }
        if (layoutOptions.splitSpreads) measured = placementSplitSpreads(measured, layoutOptions.evenPageOnRight);
        return placementBuildLayout(measured, layoutOptions.scaleFactor, layoutOptions.gap, layoutOptions.colsPerRow);
    }

    /**
     * 配置後の並びを縮小して描く。ページ番号は収まるときだけ描き、見開きを分割した半ページには L / R を付ける
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {number} canvasWidth - 描画域の幅（px）
     * @param {number} canvasHeight - 描画域の高さ（px）
     * @param {object|null} thumbnailLayout - buildPlacementThumbnail() の戻り値
     * @returns {void}
     */
    function drawPlacementThumbnail(canvasGraphics, canvasWidth, canvasHeight, thumbnailLayout) {
        fillThumbnailRect(canvasGraphics, 0, 0, canvasWidth, canvasHeight, THUMBNAIL_COLORS.background);
        if (!thumbnailLayout || !(thumbnailLayout.width > 0) || !(thumbnailLayout.height > 0)) return;

        var drawableWidth = canvasWidth - THUMBNAIL_PADDING * 2;
        var drawableHeight = canvasHeight - THUMBNAIL_PADDING * 2;
        if (drawableWidth <= 0 || drawableHeight <= 0) return;
        var pixelsPerPoint = Math.min(drawableWidth / thumbnailLayout.width, drawableHeight / thumbnailLayout.height);
        var originLeft = (canvasWidth - thumbnailLayout.width * pixelsPerPoint) / 2;
        var originTop = (canvasHeight - thumbnailLayout.height * pixelsPerPoint) / 2;

        var labelFont = getThumbnailFont(canvasGraphics, THUMBNAIL_LABEL_FONT_SIZE);
        var labelPen = canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, THUMBNAIL_COLORS.pageLabel, 1);
        for (var i = 0; i < thumbnailLayout.slots.length; i++) {
            var slot = thumbnailLayout.slots[i];
            if (!slot) continue;
            /* slot.y は上が0で下へマイナス / slot.y is 0 at the top and negative downward */
            var rectLeft = Math.round(originLeft + slot.x * pixelsPerPoint);
            var rectTop = Math.round(originTop - slot.y * pixelsPerPoint);
            var rectWidth = Math.max(2, Math.round(slot.width * pixelsPerPoint));
            var rectHeight = Math.max(2, Math.round(slot.height * pixelsPerPoint));
            fillThumbnailRect(canvasGraphics, rectLeft, rectTop, rectWidth, rectHeight, THUMBNAIL_COLORS.page);
            strokeThumbnailRect(canvasGraphics, rectLeft, rectTop, rectWidth, rectHeight, THUMBNAIL_COLORS.pageFrame);

            var pageLabelText = String(slot.page) + (slot.half ? (slot.half === "left" ? "L" : "R") : "");
            var labelSize = measureThumbnailText(canvasGraphics, pageLabelText, labelFont);
            if (labelSize[0] + 4 <= rectWidth && labelSize[1] + 2 <= rectHeight) {
                canvasGraphics.drawString(pageLabelText, labelPen,
                    Math.round(rectLeft + (rectWidth - labelSize[0]) / 2),
                    Math.round(rectTop + (rectHeight - labelSize[1]) / 2), labelFont);
            }
        }
    }

    // ============================================================
    // ページ数取得ヘルパー / Page count helpers
    // - 指定ファイル、または選択中の配置画像のリンク元の総ページ数を求める（配置はしない）
    //   Count the pages of the chosen file or of the selected placed image's linked file (nothing is placed)
    // - 現在の選択に対してリンク変更や内容変更は行わない / The current selection is not changed
    // ============================================================

    /**
     * 拡張子から PDF/AI ファイルかどうかを判定する
     * @param {File} f - 対象ファイル
     * @returns {boolean} PDF または AI なら true
     */
    function isPdfLikeFile(f) {
        return /\.(?:pdf|ai)$/i.test(String((f && f.name) || ""));
    }

    /**
     * 拡張子から PDF ファイルかどうかを判定する（トリミングは PDF でだけ選べる）
     * @param {File} f - 対象ファイル
     * @returns {boolean} PDF なら true
     */
    function isPdfFile(f) {
        return /\.pdf$/i.test(String((f && f.name) || ""));
    }

    /**
     * 綴じ方向を判定する。先頭の BINDING_SCAN_LINE_LIMIT 行に /Direction /R2L があれば右綴じとみなす
     * @param {File} f - 対象ファイル
     * @returns {boolean} 右綴じ（偶数ページが右）なら true。読めないときは false
     */
    function isRightBoundFile(f) {
        var isRightBound = false;
        try {
            f.open('r');
            for (var lineIndex = 0; lineIndex < BINDING_SCAN_LINE_LIMIT && !f.eof; lineIndex++) {
                if (/\/Direction\s*\/R2L/.test(f.readln())) {
                    isRightBound = true;
                    break;
                }
            }
        } catch (e) {
            isRightBound = false;
        } finally {
            try { f.close(); } catch (err) { }
        }
        return isRightBound;
    }

    /**
     * 選択範囲から最初の PlacedItem を再帰的に探す
     * @param {Array} items - 探索対象のアイテム配列
     * @returns {PlacedItem} 見つかった配置アイテム。無ければ null
     */
    function pageCountFindFirstPlacedItem(items) {
        if (!items || items.length <= 0) return null;
        for (var i = 0; i < items.length; i++) {
            var item = items[i];
            if (!item) continue;
            var typeName = (item.constructor && item.constructor.name) ? item.constructor.name : '';
            if (typeName === 'PlacedItem') return item;
            if (typeName === 'GroupItem') {
                var hit = pageCountFindFirstPlacedItem(item.pageItems);
                if (hit) return hit;
            }
        }
        return null;
    }

    /**
     * PDF/AI ファイルの総ページ数を求める。ページツリーをたどって数え（readPdfPageBoxes()）、
     * 読めない（ページ情報が圧縮されているなど）ときは、ファイルの文字列から推定する
     * @param {File} file - 対象ファイル
     * @returns {number|null} 総ページ数。求められなければ null
     */
    function getPdfPageCount(file) {
        var pageInfos = readPdfPageBoxes(file);
        if (pageInfos) return pageInfos.length;
        var scannedCount = getPageLengthFromFile(file);
        return (scannedCount > 0) ? scannedCount : null;
    }

    /**
     * PDF/AI ファイルの文字列から総ページ数を推定する（getPdfPageCount() でページツリーを読めないときの代わり）
     * @param {File} file - 対象ファイル
     * @returns {number} 推定した総ページ数。取得できない場合は undefined
     */
    function getPageLengthFromFile(file) {
        var countInDictPattern = /<<\/Count\s(\d+)/;
        var pageRefPattern1 = /<<\/Type\/Page\/Parent/;
        var pageRefPattern2 = /\/Type\s\/Page\s/;
        var pageRefPattern3 = /\/StructParents\s\d+.*\/Type\/Page>>/;
        var linearizedCountPattern = /<<\/Linearized\s.+\/N\s(\d+)\/T\s.+>>/;
        var pagesNodePattern = /\/Type\/Pages/;
        var countPattern = /\/Count\s(\d+)/;

        var pageCount;
        var line;
        var pageRefCount = 0;
        var declaredCount = 0;
        var hasDeclaredCount = false;

        try {
            file.open('r');
            while (!file.eof) {
                line = file.readln();
                if (countInDictPattern.test(line) || linearizedCountPattern.test(line)) {
                    declaredCount = Number(RegExp.$1);
                    if (declaredCount > 0) {
                        pageCount = declaredCount;
                        hasDeclaredCount = true;
                        break;
                    }
                }
                if (pageRefPattern1.test(line) || pageRefPattern2.test(line) || pageRefPattern3.test(line)) pageRefCount++;
                if (pagesNodePattern.test(line)) {
                    line = file.readln();
                    if (countPattern.test(line)) {
                        declaredCount = Number(RegExp.$1);
                        if (pageRefCount < declaredCount) pageRefCount = declaredCount;
                    }
                }
            }
            /* 宣言値を取得できたときは、数え上げた概算で上書きしない
               Keep the declared count; do not overwrite it with the scanned estimate */
            if (!hasDeclaredCount && pageRefCount > 0) pageCount = pageRefCount;
        } catch (e) {
            /* 読めなければ undefined を返し、知らせるのは呼び出し側（アラートを重ねない）
               Return undefined; the caller shows the alert, so it is not shown twice */
        } finally {
            try { file.close(); } catch (err) { }
        }
        return pageCount;
    }

    /**
     * PDF/AI ファイルの総ページ数を求め、求められなければ知らせる
     * @param {File} fileObj - 対象ファイル（PDF か AI）
     * @returns {number|null} 総ページ数。求められなければ null
     */
    function getLastPageFromFile(fileObj) {
        var last = getPdfPageCount(fileObj);
        if (!last) {
            SC_alert(LABELS.alert.pageCountFail);
            return null;
        }
        return last;
    }

    /**
     * 指定ファイル（または選択中の配置画像のリンク元）の総ページ数を求め、読み込みファイルとして設定する。
     * どちらも配置はしないので、作業中のレイヤーがロックされていても使える
     * @param {Document} targetDoc - 対象ドキュメント
     * @param {File} fileObjOrNull - 読み込み元ファイル。null なら選択から取得
     * @param {function} setPathTextFn - 読み込みファイルを設定するコールバック
     * @returns {number} 総ページ数。取得できない場合は null
     */
    function updatePageCountFromPlacedOrFile(targetDoc, fileObjOrNull, setPathTextFn) {
        try {
            /* ファイル指定時 / A file was chosen */
            if (fileObjOrNull) {
                if (!isPdfLikeFile(fileObjOrNull)) {
                    SC_alert(LABELS.alert.pickPdfAi);
                    return null;
                }
                var lastFromFile = getLastPageFromFile(fileObjOrNull);
                if (setPathTextFn) setPathTextFn(fileObjOrNull);
                return lastFromFile;
            }

            /* ファイル未指定時は、選択中の配置画像のリンク元（PDF・AI のときだけ）/ Otherwise use the selected placed image's linked file, only a PDF or AI */
            var placedSel = pageCountFindFirstPlacedItem(targetDoc.selection);
            if (!placedSel) return null;
            var linkedFile = placedSel.file;
            if (!linkedFile) {
                SC_alert(LABELS.alert.linkUnknown);
                return null;
            }
            if (!isPdfLikeFile(linkedFile)) return null;
            var lastFromLink = getLastPageFromFile(linkedFile);
            if (setPathTextFn) setPathTextFn(linkedFile);
            return lastFromLink;
        } catch (e) {
            SC_alert(LABELS.alert.pageCountFail, e);
            return null;
        }
    }

    /**
     * 入力文字列（例: "1-20", "1,3,5"）をページ番号配列へ変換する
     * 重複と範囲外（1..maxPages 以外）は除外する
     * @param {string} inputStr - ページ範囲の文字列
     * @param {number} maxPages - 上限ページ数。0 以下なら上限なし
     * @returns {Array} ページ番号の配列
     */
    function parsePageNumbers(inputStr, maxPages) {
        var result = [];
        var seen = {};
        var hasMax = (typeof maxPages === "number" && maxPages > 0);

        /**
         * 1 件のページ番号を検証して追加する
         * @param {number} num - ページ番号
         * @returns {void}
         */
        function addPage(num) {
            if (isNaN(num) || num < 1) return;
            if (hasMax && num > maxPages) return;
            var key = "p" + num;
            if (seen[key]) return;
            seen[key] = true;
            result.push(num);
        }

        var parts = String(inputStr).split(',');
        for (var i = 0; i < parts.length; i++) {
            var part = parts[i].replace(/^\s+|\s+$/g, '');
            if (part === '') continue;

            if (part.indexOf('-') > -1) {
                var bounds = part.split('-');
                var start = parseInt(bounds[0], 10);
                var end = parseInt(bounds[1], 10);
                if (!isNaN(start) && !isNaN(end)) {
                    var min = Math.min(start, end);
                    var max = Math.max(start, end);
                    for (var j = min; j <= max; j++) {
                        addPage(j);
                    }
                }
            } else {
                addPage(parseInt(part, 10));
            }
        }
        return result;
    }

    /**
     * メイン処理。ダイアログを構築して配置を実行する
     * @returns {void}
     */
    function main() {

        if (app.documents.length === 0) {
            SC_alert(LABELS.alert.needDoc);
            return;
        }

        var doc = app.activeDocument;
        /* 現在の読み込み対象ファイル。未選択時は null / Current source file; null when none is chosen */
        var sourceFile = null;
        var detectedRangeText = "";
        var customRangeText = "";
        /* 直前に［指定ページ］が選択されていたか / Whether custom range was the previous mode */
        var wasCustomRange = false;
        /* OK 押下時の配置指示。ダイアログを閉じてから実行する / Placement request, run after the dialog closes */
        var placementRequest = null;
        /* 縮小図に描く配置結果 / Layout drawn in the thumbnail */
        var thumbnailLayout = null;
        /* 進捗表示用のパレット / Progress palette */
        var progressWin = null;
        var progressBar = null;

        // ------------------------
        // UI構築 / Build the dialog
        // ------------------------
        var win = new Window("dialog", getLabel(LABELS.dialog.title));
        setupWindow(win);

        var bodyGroup = win.add("group");
        bodyGroup.orientation = "row";
        bodyGroup.alignChildren = ["fill", "top"];
        bodyGroup.spacing = COLUMN_SPACING;

        var leftColumnGroup = bodyGroup.add("group");
        leftColumnGroup.orientation = "column";
        leftColumnGroup.alignChildren = "fill";

        var rightColumnGroup = bodyGroup.add("group");
        rightColumnGroup.orientation = "column";
        rightColumnGroup.alignChildren = "fill";

        var sourcePanel = leftColumnGroup.add('panel', undefined, getLabel(LABELS.panel.source));
        setupPanel(sourcePanel, 6);
        var btnBrowse = sourcePanel.add('button', undefined, getLabel(LABELS.button.selectFile));
        /* パネルの alignChildren は fill なので、ボタンだけ自前の幅で左寄せにする
           The panel fills its children, so keep the button at its natural width */
        btnBrowse.alignment = ["left", "center"];
        btnBrowse.helpTip = getLabel(LABELS.tooltip.source);
        var stSourceName = sourcePanel.add('statictext', undefined, getLabel(LABELS.label.notSelected));
        stSourceName.characters = 16;

        var pagesPanel = leftColumnGroup.add('panel', undefined, getLabel(LABELS.panel.pages));
        setupPanel(pagesPanel, 6);
        var rangeModeGroup = pagesPanel.add('group');
        setupGroup(rangeModeGroup, 'column');
        var rbRangeAll = rangeModeGroup.add('radiobutton', undefined, getLabel(LABELS.radio.rangeAll));
        var rbRangeFirst = rangeModeGroup.add('radiobutton', undefined, getLabel(LABELS.radio.rangeFirst));
        var rbRangeCustom = rangeModeGroup.add('radiobutton', undefined, labelText(LABELS.radio.rangeCustom));
        /* 初期状態は「全ページ」を選択 / All Pages is selected at first */
        rbRangeAll.value = true;

        var rangeInputGroup = pagesPanel.add('group');
        setupGroup(rangeInputGroup, 'row');
        var etRange = rangeInputGroup.add('edittext', undefined, '');
        etRange.characters = 10;
        /* 初期選択は「全ページ」なので無効から始める / Starts disabled: the default mode is All Pages */
        etRange.enabled = false;
        etRange.helpTip = getLabel(LABELS.tooltip.customRange);

        var totalPagesGroup = pagesPanel.add('group');
        totalPagesGroup.orientation = 'row';
        totalPagesGroup.alignChildren = ['right', 'center'];
        totalPagesGroup.alignment = ['fill', 'top'];
        var stTotalPages = totalPagesGroup.add('statictext', undefined, '');
        stTotalPages.characters = 8;
        stTotalPages.justify = 'right';
        stTotalPages.alignment = ['right', 'center'];
        stTotalPages.helpTip = getLabel(LABELS.tooltip.totalPages);

        var methodPanel = leftColumnGroup.add("panel", undefined, getLabel(LABELS.panel.mode));
        setupPanel(methodPanel, 6);
        var methodGroup = methodPanel.add("group");
        setupGroup(methodGroup, "column");
        var rbPerArtboard = methodGroup.add("radiobutton", undefined, getLabel(LABELS.radio.perArtboard));
        rbPerArtboard.helpTip = getLabel(LABELS.tooltip.perArtboard);
        var rbIgnoreArtboard = methodGroup.add("radiobutton", undefined, getLabel(LABELS.radio.ignoreArtboard));
        rbIgnoreArtboard.helpTip = getLabel(LABELS.tooltip.ignoreArtboard);
        rbPerArtboard.value = true;

        var destinationPanel = leftColumnGroup.add("panel", undefined, getLabel(LABELS.panel.destination));
        setupPanel(destinationPanel, 6);
        var destinationGroup = destinationPanel.add("group");
        setupGroup(destinationGroup, "column");
        var rbDestinationCurrent = destinationGroup.add("radiobutton", undefined, getLabel(LABELS.radio.destinationCurrent));
        rbDestinationCurrent.helpTip = getLabel(LABELS.tooltip.destinationCurrent);
        var rbDestinationNew = destinationGroup.add("radiobutton", undefined, getLabel(LABELS.radio.destinationNew));
        rbDestinationNew.helpTip = getLabel(LABELS.tooltip.destinationNew);
        rbDestinationCurrent.value = true;

        var colorModeGroup = destinationPanel.add("group");
        setupGroup(colorModeGroup, "row");
        var stColorModeLabel = colorModeGroup.add("statictext", undefined, labelText(LABELS.label.colorMode));
        var rbColorCMYK = colorModeGroup.add("radiobutton", undefined, getLabel(LABELS.radio.colorModeCMYK));
        var rbColorRGB = colorModeGroup.add("radiobutton", undefined, getLabel(LABELS.radio.colorModeRGB));
        stColorModeLabel.helpTip = rbColorCMYK.helpTip = rbColorRGB.helpTip = getLabel(LABELS.tooltip.colorMode);
        /* 現在のドキュメントのカラーモードを初期値にする / Default to the current document's color mode */
        if (doc.documentColorSpace === DocumentColorSpace.RGB) rbColorRGB.value = true;
        else rbColorCMYK.value = true;

        var layoutPanel = rightColumnGroup.add("panel", undefined, getLabel(LABELS.panel.placement));
        setupPanel(layoutPanel, 6);

        var columnsGroup = layoutPanel.add("group");
        setupGroup(columnsGroup, "row");
        var stColsLabel = columnsGroup.add("statictext", undefined, labelText(LABELS.label.columns));
        stColsLabel.justify = "right";
        var colsFieldGroup = columnsGroup.add("group"); /* ∧∨と入力欄は隙間0で突き合わせる / stepper butts the field */
        colsFieldGroup.orientation = "row";
        colsFieldGroup.alignChildren = ["left", "center"];
        colsFieldGroup.spacing = 0;
        colsFieldGroup.margins = 0;
        /* 「自動」で↑を押すと1、1から↓で0になり onChange で「自動」へ戻る / Up from Auto gives 1; Down from 1 returns to Auto via onChange */
        var etCols;
        var colsStepper = addStepper(colsFieldGroup, function () { return etCols; }, {
            integer: true, min: 0, onStep: notifyFieldChange
        });
        etCols = colsFieldGroup.add("edittext", undefined, getLabel(LABELS.label.columnsAuto));
        etCols.characters = 5;
        bindSteppedArrowKeys(etCols, colsStepper);
        etCols.helpTip = getLabel(LABELS.tooltip.columns);
        stColsLabel.helpTip = getLabel(LABELS.tooltip.columns);

        var rowsGroup = layoutPanel.add("group");
        setupGroup(rowsGroup, "row");
        var stRowsLabel = rowsGroup.add("statictext", undefined, labelText(LABELS.label.rows));
        stRowsLabel.justify = "right";
        var stRowsValue = rowsGroup.add("statictext", undefined, "");
        stRowsValue.characters = 5;
        stRowsLabel.helpTip = getLabel(LABELS.tooltip.estimate);
        stRowsValue.helpTip = getLabel(LABELS.tooltip.estimate);

        var gapGroup = layoutPanel.add("group");
        setupGroup(gapGroup, "row");
        var stGapLabel = gapGroup.add("statictext", undefined, labelText(LABELS.label.gap));
        stGapLabel.justify = "right";
        var gapFieldGroup = gapGroup.add("group"); /* ∧∨と入力欄は隙間0で突き合わせる / stepper butts the field */
        gapFieldGroup.orientation = "row";
        gapFieldGroup.alignChildren = ["left", "center"];
        gapFieldGroup.spacing = 0;
        gapFieldGroup.margins = 0;
        var etArtboardGap;
        var gapStepper = addStepper(gapFieldGroup, function () { return etArtboardGap; }, {
            min: 0, onStep: notifyFieldChange
        });
        etArtboardGap = gapFieldGroup.add("edittext", undefined, String(DEFAULT_ARTBOARD_GAP));
        etArtboardGap.characters = 5;
        bindSteppedArrowKeys(etArtboardGap, gapStepper);
        var stGapUnit = gapGroup.add("statictext", undefined, getLabel(LABELS.label.gapUnit));

        /* 倍率は［アートボードを無視］のときだけ効く条件付き項目なので、レイアウトから分ける
           Scale only applies when ignoring artboards, so keep it out of the Layout panel */
        var optionPanel = rightColumnGroup.add("panel", undefined, getLabel(LABELS.panel.option));
        setupPanel(optionPanel, 6);

        var scaleGroup = optionPanel.add("group");
        setupGroup(scaleGroup, "row");
        var stScaleLabel = scaleGroup.add("statictext", undefined, labelText(LABELS.label.scale));
        stScaleLabel.justify = "right";
        var scaleFieldGroup = scaleGroup.add("group"); /* ∧∨と入力欄は隙間0で突き合わせる / stepper butts the field */
        scaleFieldGroup.orientation = "row";
        scaleFieldGroup.alignChildren = ["left", "center"];
        scaleFieldGroup.spacing = 0;
        scaleFieldGroup.margins = 0;
        var etScale;
        var scaleStepper = addStepper(scaleFieldGroup, function () { return etScale; }, {
            min: 1, onStep: notifyFieldChange
        });
        etScale = scaleFieldGroup.add("edittext", undefined, "100");
        etScale.characters = 5;
        bindSteppedArrowKeys(etScale, scaleStepper);
        etScale.helpTip = getLabel(LABELS.tooltip.scale);
        stScaleLabel.helpTip = getLabel(LABELS.tooltip.scale);
        var stScaleUnit = scaleGroup.add("statictext", undefined, getLabel(LABELS.label.scaleUnit));

        var cropGroup = optionPanel.add("group");
        setupGroup(cropGroup, "row");
        var stCropLabel = cropGroup.add("statictext", undefined, labelText(LABELS.label.cropMode));
        stCropLabel.justify = "right";
        /* 並びは CropTo の値の順（0 アート / 1 トリミング / 2 仕上がり / 3 裁ち落とし） / Ordered by CropTo value */
        var ddCropMode = cropGroup.add("dropdownlist", undefined, [
            getLabel(LABELS.dropdown.cropArt),
            getLabel(LABELS.dropdown.cropCrop),
            getLabel(LABELS.dropdown.cropTrim),
            getLabel(LABELS.dropdown.cropBleed)
        ]);
        ddCropMode.selection = DEFAULT_CROP_MODE;
        stCropLabel.helpTip = ddCropMode.helpTip = getLabel(LABELS.tooltip.cropMode);

        var spreadPanel = rightColumnGroup.add("panel", undefined, getLabel(LABELS.panel.spread));
        setupPanel(spreadPanel, 6);
        var cbSplitSpreads = spreadPanel.add("checkbox", undefined, getLabel(LABELS.checkbox.splitSpreads));
        cbSplitSpreads.helpTip = getLabel(LABELS.tooltip.splitSpreads);
        var evenPageGroup = spreadPanel.add("group");
        setupGroup(evenPageGroup, "row");
        var stEvenPageLabel = evenPageGroup.add("statictext", undefined, labelText(LABELS.label.evenPage));
        var rbEvenPageRight = evenPageGroup.add("radiobutton", undefined, getLabel(LABELS.radio.evenPageRight));
        var rbEvenPageLeft = evenPageGroup.add("radiobutton", undefined, getLabel(LABELS.radio.evenPageLeft));
        rbEvenPageRight.value = true;
        stEvenPageLabel.helpTip = rbEvenPageRight.helpTip = rbEvenPageLeft.helpTip = getLabel(LABELS.tooltip.evenPage);

        var keiPanel = rightColumnGroup.add("panel", undefined, getLabel(LABELS.panel.kei));
        setupPanel(keiPanel, 6);
        var keiModeGroup = keiPanel.add("group");
        setupGroup(keiModeGroup, "column");
        var rbKeiNone = keiModeGroup.add("radiobutton", undefined, getLabel(LABELS.radio.keiNone));
        var rbKeiClipGroup = keiModeGroup.add("radiobutton", undefined, getLabel(LABELS.radio.keiClipGroup));
        rbKeiNone.value = true;

        var roundCornerGroup = keiPanel.add("group");
        setupGroup(roundCornerGroup, "row");
        var cbRoundCorner = roundCornerGroup.add("checkbox", undefined, getLabel(LABELS.checkbox.roundCorner));
        var etRoundCorner = roundCornerGroup.add("edittext", undefined, "3");
        etRoundCorner.characters = 5;
        var stRoundCornerUnit = roundCornerGroup.add("statictext", undefined, getUnitInfo().label);
        cbRoundCorner.value = false;
        etRoundCorner.enabled = false;
        cbRoundCorner.helpTip = getLabel(LABELS.tooltip.roundCorner);
        etRoundCorner.helpTip = getLabel(LABELS.tooltip.roundCorner);

        /* 配置後の並びの縮小図（ダイアログの幅いっぱい）/ Thumbnail of the placement layout (full dialog width) */
        var thumbnailCanvas = addThumbnailCanvas(win, THUMBNAIL_SIZE, function (canvasGraphics, canvasWidth, canvasHeight) {
            drawPlacementThumbnail(canvasGraphics, canvasWidth, canvasHeight, thumbnailLayout);
        }, true);
        thumbnailCanvas.helpTip = getLabel(LABELS.tooltip.thumbnail);

        /* ボタンエリア（左スペーサー／右キャンセル・OK）/ Button area (spacer left, cancel+ok right) */
        var buttonRow = addButtonRow(win);
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel(LABELS.button.cancel), { name: "cancel" });
        var btnOk = buttonRow.rightGroup.add("button", undefined, getLabel(LABELS.button.ok), { name: "ok" });

        // ------------------------
        // UI状態の更新 / UI state updates
        // ------------------------

        /**
         * 読み込みファイルの有無に応じて各パネルの有効／無効を切り替える
         * @returns {void}
         */
        function updatePanelEnabledState() {
            var enabled = !!sourceFile;
            pagesPanel.enabled = enabled;
            methodPanel.enabled = enabled;
            destinationPanel.enabled = enabled;
            layoutPanel.enabled = enabled;
            optionPanel.enabled = enabled;
            spreadPanel.enabled = enabled;
            keiPanel.enabled = enabled;
            updateCropEnabledState();
            /* ∧∨のディム表示を切り替える / update stepper dimming */
            redrawSteppersIn(layoutPanel);
            redrawSteppersIn(optionPanel);
        }

        /**
         * トリミングの有効／無効を切り替える（PDF のときだけ選べる）
         * @returns {void}
         */
        function updateCropEnabledState() {
            var enabled = isPdfFile(sourceFile);
            stCropLabel.enabled = enabled;
            ddCropMode.enabled = enabled;
        }

        /**
         * 偶数ページの位置の有効／無効を切り替える（見開きを分割するときだけ選べる）
         * @returns {void}
         */
        function updateEvenPageEnabledState() {
            evenPageGroup.enabled = cbSplitSpreads.value;
        }

        /**
         * カラーモードの有効／無効を切り替える（新規ドキュメントのときだけ選べる）
         * @returns {void}
         */
        function updateColorModeEnabledState() {
            colorModeGroup.enabled = rbDestinationNew.value;
        }

        /**
         * ページ範囲入力欄の有効／無効と表示内容を切り替える
         * @returns {void}
         */
        function updateRangeEnabledState() {
            if (rbRangeCustom.value) {
                etRange.enabled = true;
                etRange.text = customRangeText || detectedRangeText || '';
            } else {
                /* ［指定ページ］から離れるときだけ入力内容を退避する
                   Keep the typed range only when leaving custom mode */
                if (wasCustomRange) customRangeText = etRange.text;
                etRange.enabled = false;
                etRange.text = '';
            }
            wasCustomRange = rbRangeCustom.value;
        }

        /**
         * 検出済みの総ページ数を取得する
         * @returns {number} 総ページ数。未検出なら 0
         */
        function getDetectedTotalPages() {
            if (!detectedRangeText) return 0;
            var m = detectedRangeText.match(/^(?:1-)?(\d+)$/);
            return m ? (parseInt(m[1], 10) || 0) : 0;
        }

        /**
         * 現在の設定で配置されるページ数を求める
         * @param {number} totalPages - 総ページ数
         * @returns {number} 配置されるページ数
         */
        function getPlacedPageCount(totalPages) {
            if (rbRangeAll.value) return totalPages;
            if (rbRangeFirst.value) return totalPages > 0 ? 1 : 0;
            return parsePageNumbers(customRangeText || detectedRangeText || '', totalPages).length;
        }

        /**
         * 「配置ページ数 / 総ページ数」の表示を更新する
         * @returns {void}
         */
        function updateTotalPagesLabel() {
            var totalPages = getDetectedTotalPages();
            var placedPages = getPlacedPageCount(totalPages);
            stTotalPages.text = totalPages > 0 ? (placedPages + ' / ' + totalPages) : '';
        }

        /**
         * 行数の表示を更新する
         * 列数が自動のときは折り返し位置がページ幅次第で、見開きを分割するときは並ぶ数が計測するまで分からないため、空欄にしてディム表示にする
         * @returns {void}
         */
        function updateRowsInfo() {
            var colsPerRow = getColsPerRow();
            var placedPages = getPlacedPageCount(getDetectedTotalPages());
            var known = colsPerRow > 0 && !cbSplitSpreads.value;

            stRowsLabel.enabled = known;
            stRowsValue.enabled = known;
            stRowsValue.text = (known && placedPages > 0) ? String(Math.ceil(placedPages / colsPerRow)) : '';
        }

        /**
         * 倍率欄の有効／無効を切り替える
         * @returns {void}
         */
        function updateScaleEnabledState() {
            var enabled = !rbPerArtboard.value;
            etScale.enabled = enabled;
            stScaleLabel.enabled = enabled;
            stScaleUnit.enabled = enabled;
            scaleStepper.enabled = enabled;
            redrawSteppersIn(scaleStepper); /* ∧∨のディム表示を切り替える / update stepper dimming */
        }

        /**
         * 配置方法に合わせて間隔欄のツールチップを切り替える
         * @returns {void}
         */
        function updateGapHelpTip() {
            var helpText = rbPerArtboard.value ? getLabel(LABELS.tooltip.gapPerArtboard) : getLabel(LABELS.tooltip.gapIgnoreArtboard);
            stGapLabel.helpTip = helpText;
            etArtboardGap.helpTip = helpText;
            stGapUnit.helpTip = helpText;
        }

        // ------------------------
        // UI表示補助 / Display helpers
        // ------------------------

        /**
         * ファイル表示用の名前とパスを求める
         * @param {File} f - 対象ファイル
         * @returns {object} name と path を持つオブジェクト
         */
        function getFileDisplayInfo(f) {
            if (!f) {
                return {
                    name: getLabel(LABELS.label.notSelected),
                    path: ''
                };
            }

            var nameText;
            var pathText;

            try {
                nameText = decodeURIComponent(f.name);
            } catch (e) {
                nameText = String(f.name || getLabel(LABELS.label.notSelected));
            }

            try {
                pathText = decodeURIComponent(f.fsName);
            } catch (e) {
                pathText = String(f.fsName || '');
            }

            return {
                name: nameText,
                path: pathText
            };
        }

        /**
         * File.openDialog のフィルター。フォルダーは辿れるよう通す
         * @param {File} fileObj - 判定対象
         * @returns {boolean} 表示するなら true
         */
        function isPdfOrAiFile(fileObj) {
            if (!fileObj) return false;
            if (fileObj instanceof Folder) return true;
            return isPdfLikeFile(fileObj);
        }

        /**
         * 読み込み対象ファイルを設定し、名前とパスの表示を更新する
         * @param {File} f - 読み込み元ファイル。null で未指定に戻す
         * @returns {void}
         */
        function setPathText(f) {
            sourceFile = f || null;
            updatePanelEnabledState();

            /* 綴じ方向から偶数ページの位置を設定する / Set the even-page side from the binding direction */
            if (sourceFile) {
                if (isRightBoundFile(sourceFile)) rbEvenPageRight.value = true;
                else rbEvenPageLeft.value = true;
            }

            var info = getFileDisplayInfo(f);
            stSourceName.text = info.name;
            stSourceName.helpTip = info.path;
        }

        /**
         * ∧∨・↑↓キーで値を変えたあと、入力欄の onChange を呼ぶ（列数の「自動」への正規化・行数の更新）
         * @param {EditText} numberInput - 値を変えた入力欄
         * @returns {void}
         */
        function notifyFieldChange(numberInput) {
            if (typeof numberInput.onChange === "function") numberInput.onChange();
        }

        // ------------------------
        // 配置オプション取得 / Placement options
        // ------------------------

        /**
         * UI で指定した 1 行あたりの列数を取得する
         * @returns {number} 列数。自動のときは 0
         */
        function getColsPerRow() {
            var v = parseInt(etCols.text, 10);
            if (isNaN(v) || v <= 0) return 0;
            return v;
        }

        /**
         * UI で指定したページ間隔を取得する
         * @returns {number} 間隔（pt）
         */
        function getArtboardGap() {
            var v = parseFloat(etArtboardGap.text);
            if (isNaN(v) || v < 0) v = DEFAULT_ARTBOARD_GAP;
            return v;
        }

        /**
         * UI で指定した配置倍率を取得する
         * @returns {number} 配置倍率（%）
         */
        function getScaleFromUI() {
            var v = parseFloat(etScale.text);
            if (isNaN(v) || v <= 0) v = 100;
            return v;
        }

        /**
         * UI で指定したケイ処理の設定を取得する
         * @returns {object} ケイ処理の設定。処理しない場合は null
         */
        function getKeiOptionsFromUI() {
            if (rbKeiNone.value) {
                return null;
            }
            var radius = parseFloat(etRoundCorner.text);
            if (isNaN(radius) || radius < 0) radius = 0;
            return {
                mode: 'clipGroup',
                roundCorners: cbRoundCorner.value,
                roundRadius: unitToPt(radius, getUnitInfo())
            };
        }

        /**
         * UI で指定したトリミングを CropTo の値で取得する。AI ファイルは DEFAULT_CROP_MODE
         * @returns {number} CropTo の値
         */
        function getCropModeFromUI() {
            if (!isPdfFile(sourceFile) || !ddCropMode.selection) return DEFAULT_CROP_MODE;
            return ddCropMode.selection.index;
        }

        /**
         * UI で指定した対象ページ番号の配列を取得する
         * @returns {Array} ページ番号の配列
         */
        function getTargetPagesFromUI() {
            if (rbRangeAll.value) {
                var lastPage = getDetectedTotalPages();
                if (!lastPage || lastPage < 1) lastPage = 1;
                var pages = [];
                for (var p = 1; p <= lastPage; p++) {
                    pages.push(p);
                }
                return pages;
            }
            if (rbRangeFirst.value) {
                return [1];
            }
            var custom = parsePageNumbers(etRange.text, getDetectedTotalPages());
            return (custom && custom.length > 0) ? custom : [1];
        }

        /**
         * 今の設定で縮小図を作り直して描き直す。ページの大きさは、ファイルが変わったときだけ PDF から読み直す（readPdfPageBoxes() が控える）
         * @returns {void}
         */
        function updateThumbnail() {
            if (!thumbnailCanvas) return;
            thumbnailLayout = null;
            if (sourceFile) {
                var perArtboard = rbPerArtboard.value;
                thumbnailLayout = buildPlacementThumbnail(getTargetPagesFromUI(), readPdfPageBoxes(sourceFile), getCropModeFromUI(), {
                    splitSpreads: cbSplitSpreads.value,
                    evenPageOnRight: rbEvenPageRight.value,
                    scaleFactor: perArtboard ? 1 : (getScaleFromUI() / 100),
                    gap: getArtboardGap(),
                    colsPerRow: getColsPerRow()
                });
            }
            redrawThumbnailCanvas(thumbnailCanvas);
        }

        // ------------------------
        // 進捗表示 / Progress
        // ダイアログを閉じた後に使うため、独立したパレットで表示する
        // Shown in its own palette because the dialog is already closed
        // ------------------------

        /**
         * 進捗表示用のパレットを開く。開けなくても処理は継続する
         * @returns {void}
         */
        function showProgress() {
            try {
                progressWin = new Window("palette", getLabel(LABELS.dialog.title));
                setupWindow(progressWin);
                progressBar = progressWin.add("progressbar", undefined, 0, 100);
                progressBar.preferredSize.width = 300;
                progressBar.preferredSize.height = 8;
                progressWin.show();
                progressWin.update();
            } catch (e) {
                progressWin = null;
                progressBar = null;
            }
        }

        /**
         * 進捗を更新する
         * @param {number} current - 処理済みの件数
         * @param {number} total - 総件数
         * @returns {void}
         */
        function updateProgress(current, total) {
            if (!progressWin || !progressBar || !total) return;
            try {
                progressBar.value = Math.round((current / total) * 100);
                progressWin.update();
            } catch (e) { }
        }

        /**
         * 進捗表示を閉じる
         * @returns {void}
         */
        function hideProgress() {
            if (!progressWin) return;
            try { progressWin.close(); } catch (e) { }
            progressWin = null;
            progressBar = null;
        }

        // ------------------------
        // 実行処理 / Placement
        // ------------------------

        /**
         * 指定ページを配置する。アートボードごと／無視、現在／新規ドキュメント、見開きの分割に対応
         * @param {object} request - OK で控えた配置指示
         * @param {Array} request.pages - 対象ページ番号の配列
         * @param {object} request.keiOpts - ケイ処理の設定。null で処理なし
         * @param {boolean} request.perArtboard - true でページごとにアートボードを作成
         * @param {number} request.scale - 配置倍率（%）。perArtboard が true のときは無視
         * @param {number} request.cropMode - トリミング（CropTo の値）
         * @param {boolean} request.splitSpreads - 見開きを左右に分割するなら true
         * @param {boolean} request.evenPageOnRight - 偶数ページを右に置くなら true
         * @param {boolean} request.placeInNewDoc - 新規ドキュメントに配置するなら true
         * @param {DocumentColorSpace} request.colorSpace - 新規ドキュメントのカラーモード
         * @returns {void}
         */
        function placePages(request) {
            var targetPages = request.pages;
            var keiOpts = request.keiOpts;
            var perArtboard = request.perArtboard;
            var scale = request.scale;
            var cropMode = request.cropMode;
            var scaleFactor = perArtboard ? 1 : (scale / 100);
            var gap = getArtboardGap();
            var colsPerRow = getColsPerRow();

            /* トリミングと取り込みページ番号の環境設定は計測・配置で書き換わるため、先に控えて最後に戻す
               Save the crop and page number preferences first; measuring and placing overwrite them */
            var cropSnapshot = SC_snapshotPdfCropPreference();
            var pageNumberSnapshot = placementSnapshotImportPageNumber();
            var targetDoc = doc;
            var abCount = 0;
            var skippedCount = 0;
            var completed = false;
            var placedItems = [];
            showProgress();

            try {
                /* 全ページの大きさを一度だけ求め（PDF から読めないページだけ一時配置で測る）、レイアウト全体をカンバス中心へ揃える
                   Size every page once (temporarily placing only the pages the PDF does not describe), then center the layout on the canvas */
                var measured = placementMeasurePages(doc, sourceFile, targetPages, cropMode, readPdfPageBoxes(sourceFile));
                if (request.splitSpreads) measured = placementSplitSpreads(measured, request.evenPageOnRight);
                var layout = placementBuildLayout(measured, scaleFactor, gap, colsPerRow);
                if (request.placeInNewDoc) targetDoc = createOutputDocument(request.colorSpace, layout, doc);
                var activeIdx = targetDoc.artboards.getActiveArtboardIndex();
                var canvas = getLargestCanvasBounds(targetDoc);
                var startX = (canvas[0] + canvas[2]) / 2 - layout.width / 2;
                var baseTop = (canvas[1] + canvas[3]) / 2 + layout.height / 2;

                for (var i = 0; i < layout.slots.length; i++) {
                    var slot = layout.slots[i];
                    if (!slot) {
                        skippedCount++; /* 計測できなかったページ / Page that could not be measured */
                    } else {
                        try {
                            var left = startX + slot.x;
                            var top = baseTop + slot.y;

                            var slotRect = [left, top, left + slot.width, top - slot.height];

                            if (perArtboard) {
                                abCount = placementUseOrAddArtboard(targetDoc, activeIdx, slotRect, abCount);
                            }

                            /* 右半分は見開き全体を半ページ分左へずらして置き、枠の外をマスクで隠す
                               The right half is placed one half-width to the left, and the rest is masked out */
                            var placeLeft = (slot.half === "right") ? left - slot.width : left;
                            var item = placementPlacePage(targetDoc, sourceFile, slot.page, [placeLeft, top], cropMode, perArtboard ? 100 : scale);
                            if (slot.half) item = keiCreateClippingMaskGroup(item, slotRect);
                            if (keiOpts) {
                                try { item = keiApplyToPlacedItem(targetDoc, item, keiOpts); } catch (e) { }
                            }
                            placedItems.push(item);
                        } catch (e) {
                            skippedCount++; /* 失敗ページはスキップして継続 / Skip the failed page and continue */
                        }
                    }
                    updateProgress(i + 1, layout.slots.length);
                }
                completed = true;
            } catch (e) {
                SC_alert(LABELS.alert.placeError, e);
            } finally {
                try { placementSetImportPageNumber(pageNumberSnapshot); } catch (e) { }
                try { SC_restorePdfCropPreference(cropSnapshot); } catch (e) { }
                hideProgress();
            }

            if (!completed) return;

            if (perArtboard) {
                placementFitBoundsInView(targetDoc, placementGetArtboardsBounds(targetDoc));
            } else {
                /* 配置したオブジェクトを選択して表示を合わせる / Select the placed objects and fit the view */
                try { targetDoc.selection = null; } catch (e) { }
                for (var j = 0; j < placedItems.length; j++) {
                    try { placedItems[j].selected = true; } catch (e) { }
                }
                placementFitBoundsInView(targetDoc, placementGetItemsVisibleBounds(placedItems));
            }

            if (skippedCount > 0) SC_alert(LABELS.alert.someSkipped);
        }

        // ------------------------
        // UIイベント配線 / Event handlers
        // ------------------------

        /**
         * ダイアログのイベントハンドラーを割り当てる
         * @returns {void}
         */
        function bindDialogEvents() {

            /**
             * ページ範囲まわりの表示をまとめて更新する
             * @returns {void}
             */
            function refreshRangeInfo() {
                updateRangeEnabledState();
                updateTotalPagesLabel();
                updateRowsInfo();
                updateThumbnail();
            }

            /**
             * 角丸まわりの有効／無効を切り替える
             * @returns {void}
             */
            function updateKeiRoundEnabled() {
                var keiActive = !rbKeiNone.value;
                cbRoundCorner.enabled = keiActive;
                etRoundCorner.enabled = keiActive && cbRoundCorner.value;
            }

            btnBrowse.onClick = function () {
                var f = File.openDialog(getLabel(LABELS.dialog.pickFile), isPdfOrAiFile);
                if (!f) return;
                var last = updatePageCountFromPlacedOrFile(doc, f, setPathText);
                detectedRangeText = last ? ('1-' + last) : '';
                if (!customRangeText) {
                    customRangeText = detectedRangeText;
                }
                refreshRangeInfo();
            };

            rbRangeAll.onClick = refreshRangeInfo;
            rbRangeFirst.onClick = refreshRangeInfo;
            rbRangeCustom.onClick = refreshRangeInfo;

            etRange.onChanging = function () {
                if (!rbRangeCustom.value) return;
                customRangeText = etRange.text;
                updateTotalPagesLabel();
                updateRowsInfo();
                updateThumbnail();
            };
            etRange.onChange = etRange.onChanging;

            etCols.onChanging = function () {
                updateRowsInfo();
                updateThumbnail();
            };
            etCols.onChange = function () {
                /* 0 以下や数値でない入力は自動扱いなので、確定時に表示も「自動」へ揃える
                   Zero or non-numeric input means Auto; normalize the field text on commit */
                var autoText = getLabel(LABELS.label.columnsAuto);
                if (getColsPerRow() === 0 && etCols.text !== autoText) etCols.text = autoText;
                updateRowsInfo();
                updateThumbnail();
            };

            /* 間隔・倍率・トリミング・偶数ページの位置は縮小図だけに効く / These only affect the thumbnail */
            etArtboardGap.onChanging = updateThumbnail;
            etArtboardGap.onChange = updateThumbnail;
            etScale.onChanging = updateThumbnail;
            etScale.onChange = updateThumbnail;
            ddCropMode.onChange = updateThumbnail;
            rbEvenPageRight.onClick = updateThumbnail;
            rbEvenPageLeft.onClick = updateThumbnail;

            rbPerArtboard.onClick = function () {
                updateScaleEnabledState();
                updateGapHelpTip();
                updateRowsInfo();
                updateThumbnail();
            };
            rbIgnoreArtboard.onClick = rbPerArtboard.onClick;

            cbSplitSpreads.onClick = function () {
                updateEvenPageEnabledState();
                updateRowsInfo();
                updateThumbnail();
            };

            rbDestinationCurrent.onClick = updateColorModeEnabledState;
            rbDestinationNew.onClick = updateColorModeEnabledState;

            rbKeiNone.onClick = updateKeiRoundEnabled;
            rbKeiClipGroup.onClick = updateKeiRoundEnabled;
            cbRoundCorner.onClick = updateKeiRoundEnabled;
            updateKeiRoundEnabled();

            btnCancel.onClick = function () {
                win.close(2);
            };

            btnOk.onClick = function () {
                if (!sourceFile) {
                    SC_alert(LABELS.alert.needFile);
                    return;
                }
                /* 現在のドキュメントへ配置するとき、作業中のレイヤーに置けなければ知らせて閉じない（配置先を変えられるように）
                   When placing into the current document and the active layer cannot take items, say so and keep the dialog open */
                if (!rbDestinationNew.value && !isLayerEditable(doc.activeLayer)) {
                    SC_alert(LABELS.alert.layerLocked);
                    return;
                }
                /* 配置指示だけ控えて閉じる。実行は win.show() の後
                   Record the request and close; the placement runs after win.show() */
                var perArtboard = rbPerArtboard.value;
                placementRequest = {
                    pages: getTargetPagesFromUI(),
                    keiOpts: getKeiOptionsFromUI(),
                    perArtboard: perArtboard,
                    scale: perArtboard ? 100 : getScaleFromUI(),
                    cropMode: getCropModeFromUI(),
                    splitSpreads: cbSplitSpreads.value,
                    evenPageOnRight: rbEvenPageRight.value,
                    placeInNewDoc: rbDestinationNew.value,
                    colorSpace: rbColorRGB.value ? DocumentColorSpace.RGB : DocumentColorSpace.CMYK
                };
                win.close(1);
            };
        }

        // ------------------------
        // 初期状態反映 / Initial state
        // ------------------------

        /**
         * ダイアログの初期状態を反映する
         * @returns {void}
         */
        function initializeDialogState() {
            updatePanelEnabledState();

            var last = updatePageCountFromPlacedOrFile(doc, null, setPathText);
            detectedRangeText = last ? ('1-' + last) : '';
            if (!customRangeText) {
                customRangeText = detectedRangeText;
            }
            updateRangeEnabledState();
            updateTotalPagesLabel();
            updateScaleEnabledState();
            updateGapHelpTip();
            updateEvenPageEnabledState();
            updateColorModeEnabledState();
            updateRowsInfo();
            updateThumbnail();

            stRoundCornerUnit.text = getUnitInfo().label;
        }

        bindDialogEvents();
        initializeDialogState();

        alignRightOnlyButtonRow(buttonRow);
        addVersionFooter(win);
        prepareDialogWindow(win, SCRIPT_NAME);
        if (win.show() !== 1 || !placementRequest) return;

        /* モーダル表示中は executeMenuCommand が無視されることがあり、閉じ処理も詰まりやすい
           Run after the dialog closes: executeMenuCommand can be ignored while a modal dialog is up */
        placePages(placementRequest);

    }

    main();

}());
