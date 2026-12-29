#target illustrator
#targetengine "SlideCollageEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.SlideCollage
Meta-Default-language=ja
Name=PDF/AIをグリッド配置してサムネイル一覧を作成
Name[en]=Grid AI/PDF files into a thumbnail contact sheet
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.9.5
Release-Date=2026-03-01
Tags=misc,その他
X-com.swwwitch-Script-Name=SlideCollage
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SlideCollage.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SlideCollage.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n9f8c7370f4e5
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/SlideCollage.jsx
Description-BEGIN
[ja]
選んだ .ai / .pdf のアートボード（PDFはページ）を並べ、ポートフォリオ用のサムネイル一覧を作成します。
並べ方は、列と行にそろえる［グリッド］、表紙を中央に置いてほかを奥に散らす［スポットライト］、
1アートボードあたりの列数・行数で並べて入りきらない分はアートボードを足す［コンタクトシート］の3種類です。
[en]
Lays out the artboards (or PDF pages) of the .ai / .pdf file you choose to build a portfolio-style thumbnail sheet.
Three layouts: Grid lines them up in rows and columns; Spotlight centers the cover and scatters the rest in depth;
Contact Sheet fills each artboard with a set number of columns and rows and adds artboards for the rest.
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
    "Version": "1.9.5",
    "Name": "PDF/AIをグリッド配置してサムネイル一覧を作成",
    "X-com.swwwitch-Script-Name": "SlideCollage",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SlideCollage.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SlideCollage.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n9f8c7370f4e5",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/SlideCollage.jsx"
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
    // ユーザー設定 / User Settings
    // =========================================

    /* ダイアログを開いたときの値。距離は pt、角丸の半径は定規の単位で持つ
       Values the dialog opens with. Distances in pt; corner radii in ruler units */
    var DEFAULT_SETTINGS = {
        layoutMode: 0,             /* モード（0 グリッド / 1 スポットライト / 2 コンタクトシート） / layout mode */
        coverScale: 190,           /* スポットライトの表紙の倍率（%、ほかのスライドに対して） / spotlight cover size relative to the others */
        farScale: 50,              /* スポットライトのいちばん奥のスライドの大きさ（%、手前に対して） / size of the farthest slide relative to the nearest */
        scatter: 70,               /* スポットライトの散らばり（%、升目の大きさに対して） / offset from the cell center, relative to the cell */
        dimOpacity: 80,            /* スポットライトで表紙以外を暗くする黒の不透明度（%） / opacity of the black dimming layer */
        cropIndex: 2,             /* 配置範囲（0 アート / 1 トリミング / 2 仕上がり / 3 裁ち落とし） / crop box */
        roundEnabled: false,       /* 角丸 / round corners */
        roundRadius: 10,           /* 角丸の半径（定規の単位） / corner radius (ruler units) */
        splitSpreads: false,       /* 見開きを左右に分割 / split spreads */
        flowMode: 1,               /* 方向（0 横 / 1 縦 / 2 ランダム） / flow */
        columns: 5,                /* 列数 / columns */
        spacingPt: 20,             /* 間隔 / gap */
        evenPlusSlot: false,       /* 偶数列に＋1スロット / one extra slot in even columns */
        evenShiftEnabled: true,    /* 偶数列のずらし / offset even columns */
        evenShift: 0,              /* ずらし量（定規の単位） / offset (ruler units) */
        scale: 100,                /* スケール（%） / scale */
        rotateEnabled: true,       /* 回転 / rotate */
        rotate: -12,               /* 回転角（°） / angle */
        backgroundEnabled: true,   /* 背景色 / background */
        backgroundHex: "#000000",  /* 背景色の HEX / background HEX */
        maskEnabled: true,         /* マスク / mask */
        marginPt: 20,              /* マージン / margin */
        maskRoundEnabled: false,   /* マスクの角丸 / round mask corners */
        maskRoundRadius: 20,       /* マスクの角丸の半径（定規の単位） / mask corner radius (ruler units) */
        artboardColumns: 3,        /* コンタクトシートの1アートボードあたりの列数 / columns per artboard */
        artboardRows: 3,           /* コンタクトシートの1アートボードあたりの行数 / rows per artboard */
        artboardMarginPt: 20,      /* コンタクトシートのマージン / margin inside each artboard */
        artboardFlowMode: 0,       /* コンタクトシートの方向（0 Z / 1 逆N） / flow per artboard */
        artboardScale: 90          /* コンタクトシートのスケール（%、升目に収まる大きさに対して） / scale relative to the cell */
    };

    /* ［リセット］で DEFAULT_SETTINGS から変える値。横方向の位置は左右の余白がそろうよう計算し直す
       Values [Reset] changes from DEFAULT_SETTINGS; the horizontal offset is recomputed to center the grid */
    var RESET_OVERRIDES = {
        columns: 4,
        evenShiftEnabled: false,
        rotateEnabled: false
    };

    /* 列数の上限（入力欄・スライダー共通） / maximum number of columns */
    var MAX_COLUMNS = 30;

    /* コンタクトシートの列数・行数の上限 / maximum columns and rows per artboard */
    var MAX_ARTBOARD_CELLS = 10;

    /* コンタクトシートで足すアートボードどうしの間隔（pt） / gap between artboards added for Contact Sheet */
    var ADDED_ARTBOARD_GAP_PT = 20;

    /* 見開きとみなす横長比（幅 > 高さ × この値） / aspect ratio that marks a page as a spread (width > height x this) */
    var SPREAD_ASPECT_RATIO = 1.2;

    /* 綴じ方向の判定で読む PDF の行数 / number of PDF lines scanned for the binding direction */
    var BINDING_SCAN_LINE_LIMIT = 200;

    /* スポットライトモード / Spotlight mode */
    var SPOTLIGHT_ITEM_FILL = 0.65;  /* 升目の大きさに対するアイテムの大きさ / item size relative to its cell */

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

    var OFFSET_LABEL_WIDTH = 140;              /* 位置調整の項目名の幅 / offset label width */
    var UNIT_LABEL_WIDTH   = 24;               /* 単位の幅 / unit label width */
    var SLIDER_WIDTH       = 140;              /* スライダーの幅 / slider width */
    var SWATCH_SIZE        = 24;               /* 背景色の色見本の大きさ / swatch size */
    var SCALE_SLIDER_SHIFT_STEP = 10;          /* スケールのスライダーを shift＋ドラッグしたときの刻み（%） / Shift-drag step of the scale sliders */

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
            title: { ja: "Slide Collage for Illustrator", en: "Slide Collage for Illustrator" },
            chooseFile: { ja: "PDF/AIを選択してください", en: "Select a PDF or AI file" }
        },
        progress: {
            placing: { ja: "ページを配置中... %1 / %2", en: "Placing... %1 / %2" },
            arranging: { ja: "並べています... %1 / %2", en: "Arranging... %1 / %2" },
            addingArtboards: { ja: "アートボードを追加中...", en: "Adding artboards..." },
            redrawing: { ja: "表示を更新中...", en: "Updating the view..." }
        },
        panel: {
            source: { ja: "読み込みファイル", en: "Source File" },
            artboards: { ja: "アートボードの読み込み", en: "Load Artboards" },
            item: { ja: "アイテム", en: "Items" },
            evenColumns: { ja: "偶数列", en: "Even Columns" },
            layout: { ja: "レイアウト", en: "Layout" },
            artboardMask: { ja: "アートボード背景とマスク", en: "Artboard Background & Mask" }
        },
        fieldLabel: {
            range: { ja: "範囲", en: "Range" },
            count: { ja: "総数", en: "Total" },
            crop: { ja: "配置範囲", en: "Crop To" },
            cover: { ja: "表紙の大きさ", en: "Cover Size" },
            farScale: { ja: "奥の大きさ", en: "Far Size" },
            scatter: { ja: "散らばり", en: "Scatter" },
            dim: { ja: "暗さ", en: "Dimming" },
            evenPage: { ja: "偶数ページ", en: "Even Pages" },
            direction: { ja: "方向", en: "Flow" },
            columns: { ja: "列数", en: "Columns" },
            rows: { ja: "行数", en: "Rows" },
            spacing: { ja: "間隔", en: "Gap" },
            scale: { ja: "スケール", en: "Scale" },
            margin: { ja: "マージン", en: "Margin" }
        },
        tab: {
            grid: { ja: "グリッド", en: "Grid" },
            spotlight: { ja: "スポットライト", en: "Spotlight" },
            artboards: { ja: "コンタクトシート", en: "Contact Sheet" }
        },
        radio: {
            horizontal: { ja: "横", en: "Horizontal" },
            vertical: { ja: "縦", en: "Vertical" },
            random: { ja: "ランダム", en: "Random" },
            flowZ: { ja: "Z", en: "Z" },
            flowReverseN: { ja: "逆N", en: "Reverse N" },
            evenPageRight: { ja: "右", en: "Right" },
            evenPageLeft: { ja: "左", en: "Left" }
        },
        checkbox: {
            roundCorners: { ja: "角丸", en: "Round Corners" },
            splitSpreads: { ja: "見開きを左右に分割", en: "Split Spreads" },
            evenPlusSlot: { ja: "＋1スロット", en: "+1 Slot" },
            evenShift: { ja: "ずらし", en: "Shift" },
            rotate: { ja: "回転", en: "Rotate" },
            offsetX: { ja: "横方向の位置調整", en: "Offset X" },
            offsetY: { ja: "縦方向の位置調整", en: "Offset Y" },
            background: { ja: "背景色", en: "Background" },
            mask: { ja: "マスク", en: "Mask" },
            maskRound: { ja: "マスク角丸", en: "Round Mask Corners" }
        },
        dropdown: {
            cropArt: { ja: "アート", en: "Art" },
            cropCrop: { ja: "トリミング", en: "Crop" },
            cropTrim: { ja: "仕上がり", en: "Trim" },
            cropBleed: { ja: "裁ち落とし", en: "Bleed" }
        },
        button: {
            chooseFile: { ja: "ファイルを選択...", en: "Choose File..." },
            load: { ja: "読み込み", en: "Load" },
            reset: { ja: "リセット", en: "Reset" },
            cancel: { ja: "キャンセル", en: "Cancel" },
            ok: { ja: "OK", en: "OK" }
        },
        fallbackName: {
            noFile: { ja: "未指定", en: "Not selected" }
        },
        alert: {
            needDocument: { ja: "ドキュメントを開いてから実行してください。", en: "Open a document before running this script." },
            needFile: { ja: "先に［ファイルを選択...］で読み込みファイルを選んでください。", en: "Choose a source file first with [Choose File...]." },
            pickPdfAi: { ja: "PDFまたはAIファイルを選択してください。", en: "Select a PDF or AI file." },
            pageCountFailed: { ja: "ファイルのページ数を取得できませんでした。", en: "Could not read the page count of the file." }
        },
        tooltip: {
            cover: { ja: "ほかのスライドに対する表紙の大きさ", en: "Size of the cover relative to the other slides" },
            farScale: { ja: "いちばん奥のスライドの大きさ（手前のスライドに対する割合）", en: "Size of the farthest slide relative to the nearest" },
            scatter: {
                ja: "升目の中心からずらす量（升目の大きさに対する割合）。0 で升目にそろう",
                en: "How far slides move from their cell centers, relative to the cell; 0 keeps them on the grid"
            },
            dim: { ja: "表紙以外に重ねる黒の不透明度。0 で暗くしない", en: "Opacity of the black layer over the slides behind the cover; 0 turns dimming off" },
            artboardColumns: {
                ja: "1アートボードあたりの列数。入りきらない分はアートボードを足して並べます",
                en: "Columns per artboard. Artboards are added for the items that do not fit"
            },
            artboardRows: {
                ja: "1アートボードあたりの行数。入りきらない分はアートボードを足して並べます",
                en: "Rows per artboard. Artboards are added for the items that do not fit"
            },
            artboardMargin: { ja: "各アートボードの端からの余白", en: "Space kept from the edges of each artboard" },
            artboardFlow: {
                ja: "Z：左から右へ並べて次の行へ／逆N：上から下へ並べて次の列へ",
                en: "Z: left to right, then the next row / Reverse N: top to bottom, then the next column"
            },
            artboardScale: {
                ja: "升目に収まる大きさに対する倍率（スライダーは shift＋ドラッグで10%刻み）",
                en: "Multiplier on the size that fits each cell (Shift-drag the slider to snap to 10%)"
            },
            range: {
                ja: "読み込むアートボード（PDFはページ）の番号。例：1-20、1,3,5",
                en: "Artboard (or PDF page) numbers to load, e.g. 1-20 or 1,3,5"
            },
            count: {
                ja: "配置する個数。範囲より多いときは範囲を繰り返します",
                en: "Number of items to place; the range repeats when this is larger"
            },
            load: {
                ja: "範囲のアートボードを配置してプレビューします",
                en: "Place the artboards in the range and preview the layout"
            },
            crop: {
                ja: "PDFを配置するときの範囲（AIファイルでは選べません）",
                en: "Box used when placing a PDF (not available for AI files)"
            },
            roundCorners: {
                ja: "各アイテムの角を丸めます。プレビューされず、OKのときに適用します",
                en: "Rounds the corners of each item. Not shown in the preview; applied on OK"
            },
            maskRound: {
                ja: "マスクの角を丸めます。プレビューされず、OKのときに適用します",
                en: "Rounds the corners of the mask. Not shown in the preview; applied on OK"
            },
            splitSpreads: {
                ja: "横長のページを見開きとみなし、左右2つに切り分けて並べます",
                en: "Treats landscape pages as spreads and lays them out as two halves"
            },
            evenPage: {
                ja: "見開きを分割したとき、偶数ページを置く側です。PDF の綴じ方向から自動で設定します",
                en: "Which side the even pages go to when a spread is split. Detected from the PDF binding direction"
            },
            evenPlusSlot: {
                ja: "偶数列にスロットを1つ追加します。空きが出ることがあります",
                en: "Adds one extra slot to even columns. Empty spaces may appear"
            },
            evenShift: { ja: "偶数列だけを上下にずらします（＋で下へ）", en: "Moves even columns only (positive values move down)" },
            scale: {
                ja: "アートボードに収まるよう自動で合わせた大きさに対する倍率（スライダーは shift＋ドラッグで10%刻み）",
                en: "Multiplier on top of the size fitted to the artboard (Shift-drag the slider to snap to 10%)"
            },
            rotate: {
                ja: "配置したアイテム全体を回転し、アートボードの中央に合わせます",
                en: "Rotates the whole layout and centers it on the artboard"
            },
            offsetX: { ja: "全体を左右に動かします（＋で右へ）", en: "Moves the whole layout sideways (positive values move right)" },
            offsetY: { ja: "全体を上下に動かします（＋で下へ）", en: "Moves the whole layout up or down (positive values move down)" },
            backgroundHex: {
                ja: "背景色のHEX（例 #000000）。左の色見本をクリックするとカラーピッカーが開きます",
                en: "Background color as HEX (e.g. #000000). Click the swatch to open the color picker"
            },
            mask: {
                ja: "OKのとき、マージンの内側でクリッピングします（背景は含めません）",
                en: "On OK, clips the items inside the margin (the background is not clipped)"
            },
            fitView: {
                ja: "アクティブなアートボードが収まるよう表示倍率を合わせます。キャンセルすると元の表示に戻ります",
                en: "Zooms so the active artboard fits in the window. Cancel restores the original view"
            },
            reset: {
                ja: "ファイルと範囲以外の設定を初期値に戻します",
                en: "Restores the settings other than the file and range"
            },
            stepUp: {
                ja: "値を増やす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Increase (Shift-click to snap to 10s, Option-click by 0.1)"
            },
            stepDown: {
                ja: "値を減らす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Decrease (Shift-click to snap to 10s, Option-click by 0.1)"
            },
            stepUpInteger: { ja: "値を増やす（shift＋クリックで10の倍数へ）", en: "Increase (Shift-click to snap to 10s)" },
            stepDownInteger: { ja: "値を減らす（shift＋クリックで10の倍数へ）", en: "Decrease (Shift-click to snap to 10s)" }
        }
    };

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
     * ∧∨と入力欄を隙間なく並べて追加する。↑↓キーも∧∨と同じ処理で増減する
     * @param {Group} parentGroup - 追加先の行
     * @param {string} initialText - 初期値
     * @param {number} characters - 入力欄の文字数
     * @param {Object} stepOptions - addStepper() に渡す min / max / integer / onStep
     * @returns {EditText} 入力欄（∧∨は .stepperGroup で参照できる）
     */
    function addStepperEditText(parentGroup, initialText, characters, stepOptions) {
        var stepperInputGroup = parentGroup.add("group");
        stepperInputGroup.orientation = "row";
        stepperInputGroup.alignChildren = ["left", "center"];
        stepperInputGroup.spacing = 0;
        stepperInputGroup.margins = 0;

        var numberInput;
        var stepperGroup = addStepper(stepperInputGroup, function () { return numberInput; }, stepOptions);
        numberInput = stepperInputGroup.add("edittext", undefined, initialText);
        numberInput.characters = characters;
        numberInput.stepperGroup = stepperGroup;
        bindSteppedArrowKeys(numberInput, stepperGroup);
        return numberInput;
    }

    /**
     * 入力欄の有効／無効を、左の∧∨ごと切り替える
     * @param {EditText} numberInput - addStepperEditText() で作った入力欄
     * @param {boolean} isEnabled - 有効にするなら true
     * @returns {void}
     */
    function setStepperEditEnabled(numberInput, isEnabled) {
        numberInput.enabled = isEnabled;
        numberInput.stepperGroup.enabled = isEnabled;
        redrawSteppersIn(numberInput.stepperGroup); /* ∧∨は自作描画なので描き直す / redraw the custom-drawn buttons */
    }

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

    /**
     * pt の値を単位の値に換算する
     * @param {number} ptValue - pt の値
     * @param {{pointsPerUnit: number}} unit - getUnitInfo() の戻り値か UNITS[i]
     * @returns {number} 単位の値
     */
    function ptToUnit(ptValue, unit) {
        return ptValue / unit.pointsPerUnit;
    }

    /**
     * 小数第2位で丸める
     * @param {number} value - 数値
     * @returns {number} 丸めた値
     */
    function roundTo2(value) {
        return Math.round(value * 100) / 100;
    }

    // =========================================
    // ページ番号 / Page numbers
    // =========================================

    /**
     * 全角数字を半角にする
     * @param {string} text - 文字列
     * @returns {string} 半角数字にした文字列
     */
    function toHalfWidthDigits(text) {
        return String(text || "").replace(/[０-９]/g, function (ch) {
            return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0);
        });
    }

    /**
     * 文字列の最初の正の整数を返す（全角数字・前後の空白・単位などの後ろの文字は許す）
     * @param {string} text - 文字列
     * @returns {number} 正の整数。見つからなければ 0
     */
    function parsePositiveInt(text) {
        var digitMatch = toHalfWidthDigits(text).match(/(\d+)/);
        if (!digitMatch) return 0;
        var value = parseInt(digitMatch[1], 10);
        return (value > 0) ? value : 0;
    }

    /**
     * 範囲の文字列（例 "1-20"、"1,3,5"）をページ番号の配列にする。全角数字・読点・前後の括弧も受け付ける
     * @param {string} rangeText - 範囲の文字列
     * @returns {number[]} ページ番号の配列（書かれた順、重複はそのまま）
     */
    function parsePageNumbers(rangeText) {
        var pageNumbers = [];
        var normalized = toHalfWidthDigits(rangeText).replace(/\s+/g, "");
        normalized = normalized.replace(/^[\[\(\{【［]/, "").replace(/[\]\)\}】］]$/, "");
        var rangeParts = normalized.split(/[,、]/);

        for (var i = 0; i < rangeParts.length; i++) {
            var rangeEnds = rangeParts[i].split("-");
            var startPage = parseInt(rangeEnds[0], 10);
            if (isNaN(startPage)) continue;
            var endPage = (rangeEnds.length > 1) ? parseInt(rangeEnds[1], 10) : startPage;
            if (isNaN(endPage)) endPage = startPage;
            for (var j = Math.min(startPage, endPage); j <= Math.max(startPage, endPage); j++) {
                pageNumbers.push(j);
            }
        }
        return pageNumbers;
    }

    /**
     * 配置するページ番号の並びを作る。ファイルにないページは除き、総数に届くまで範囲を繰り返す
     * @param {string} rangeText - 範囲の文字列
     * @param {number} totalCount - 総数（0 なら範囲のまま）
     * @param {number} sourcePageCount - ファイルのページ数（0 なら除外しない）
     * @returns {number[]} ページ番号の配列（最低1つ）
     */
    function buildTargetPages(rangeText, totalCount, sourcePageCount) {
        var rangePages = parsePageNumbers(rangeText);
        var validPages = [];
        for (var i = 0; i < rangePages.length; i++) {
            if (rangePages[i] < 1) continue;
            if (sourcePageCount > 0 && rangePages[i] > sourcePageCount) continue;
            validPages.push(rangePages[i]);
        }
        if (validPages.length === 0) validPages = [1];
        if (!(totalCount > 0)) return validPages;

        var targetPages = [];
        for (var j = 0; j < totalCount; j++) targetPages.push(validPages[j % validPages.length]);
        return targetPages;
    }

    // =========================================
    // 読み込みファイル / Source file
    // =========================================

    /**
     * 拡張子が .pdf / .ai かどうか
     * @param {File} sourceFile - ファイル
     * @returns {boolean} PDF または AI なら true
     */
    function isPdfOrAiFile(sourceFile) {
        return /\.(?:pdf|ai)$/i.test(decodeURIComponent(sourceFile.name));
    }

    /**
     * 拡張子が .pdf かどうか（配置範囲を選べるのは PDF だけ）
     * @param {File} sourceFile - ファイル（null 可）
     * @returns {boolean} PDF なら true
     */
    function isPdfFile(sourceFile) {
        return !!sourceFile && /\.pdf$/i.test(decodeURIComponent(sourceFile.name));
    }

    /**
     * 綴じ方向を判定する。先頭の BINDING_SCAN_LINE_LIMIT 行に /Direction /R2L があれば右綴じとみなす
     * @param {File} sourceFile - ファイル
     * @returns {boolean} 右綴じ（偶数ページが右）なら true。読めないときは false
     */
    function isRightBoundFile(sourceFile) {
        if (!sourceFile.open("r")) return false;
        try {
            for (var i = 0; i < BINDING_SCAN_LINE_LIMIT && !sourceFile.eof; i++) {
                if (/\/Direction\s*\/R2L/.test(sourceFile.readln())) return true;
            }
        } catch (e) {
            return false; /* 読めないファイルは左綴じとみなす / treat unreadable files as left-bound */
        } finally {
            sourceFile.close();
        }
        return false;
    }

    /**
     * 選択の中から最初の配置画像を探す（グループの中もたどる）
     * @param {Object} pageItems - 選択やグループの pageItems
     * @returns {PlacedItem|null} 見つかった配置画像
     */
    function findFirstPlacedItem(pageItems) {
        /* 文字の選択中は selection が TextRange になり、配列ではない / a text selection is a TextRange, not an array */
        if (!pageItems || pageItems.typename === "TextRange") return null;
        for (var i = 0; i < pageItems.length; i++) {
            if (!pageItems[i]) continue;
            if (pageItems[i].typename === "PlacedItem") return pageItems[i];
            if (pageItems[i].typename === "GroupItem") {
                var nestedItem = findFirstPlacedItem(pageItems[i].pageItems);
                if (nestedItem) return nestedItem;
            }
        }
        return null;
    }

    /* 相互参照表（xref）をたどるときに1回で読む量（バイト）と、たどる区画の上限
       Bytes read per lookup while following the cross-reference table, and the section limit */
    var PDF_TAIL_READ_BYTES = 2048;
    var PDF_OBJECT_READ_BYTES = 4096;
    var PDF_LARGE_OBJECT_READ_BYTES = 262144;
    var PDF_XREF_SECTION_LIMIT = 32;

    /**
     * ファイルをバイナリで開いて読み、閉じて元のエンコーディングに戻す
     * @param {File} sourceFile - ファイル
     * @param {Function} readFile - 開いたファイルを読む関数。戻り値をそのまま返す
     * @returns {number} readFile の戻り値。開けないとき・読み取り中に例外が出たときは 0
     */
    function readBinaryFile(sourceFile, readFile) {
        var previousEncoding = sourceFile.encoding;
        sourceFile.encoding = "BINARY";
        if (!sourceFile.open("r")) {
            sourceFile.encoding = previousEncoding;
            return 0;
        }
        try {
            return readFile();
        } catch (e) {
            return 0; /* 壊れた表などは呼び出し側の予備の読み方に任せる / leave broken files to the caller's fallback */
        } finally {
            sourceFile.close();
            sourceFile.encoding = previousEncoding;
        }
    }

    /**
     * PDF / AI ファイルの総ページ数を返す。まず末尾の相互参照表から速く読み、読めなければ中身を先頭から探す
     * @param {File} sourceFile - ファイル
     * @returns {number} ページ数。読めなければ 0
     */
    function readPageCountFromFile(sourceFile) {
        var pageCount = readPageCountFromXref(sourceFile);
        if (!(pageCount > 0)) pageCount = readPageCountFromLinearized(sourceFile);
        return (pageCount > 0) ? pageCount : scanPageCountFromFile(sourceFile);
    }

    /**
     * 先頭の Linearized 辞書（Web 表示用に最適化した PDF）からページ数（/N）を読む。
     * 最適化のあとに追記保存されたファイルはページ数が変わっていることがあるので、/L（ファイルの長さ）が一致するときだけ使う
     * @param {File} sourceFile - ファイル
     * @returns {number} ページ数。読めなければ 0
     */
    function readPageCountFromLinearized(sourceFile) {
        return readBinaryFile(sourceFile, function () {
            var headText = sourceFile.read(PDF_OBJECT_READ_BYTES);
            var dictMatch = /\/Linearized[^>]*/.exec(headText);
            if (!dictMatch) return 0;
            var lengthMatch = /\/L\s+(\d+)/.exec(dictMatch[0]);
            var pagesMatch = /\/N\s+(\d+)/.exec(dictMatch[0]);
            if (!lengthMatch || !pagesMatch || parseInt(lengthMatch[1], 10) !== sourceFile.length) return 0;
            return parseInt(pagesMatch[1], 10);
        });
    }

    /**
     * 末尾の相互参照表（xref）から、カタログ → ページツリーの /Count をたどってページ数を読む。
     * 必要な箇所だけ読むので、大きなファイルでも速い。相互参照ストリーム（PDF 1.5 以降の圧縮形式）は読めない
     * @param {File} sourceFile - ファイル
     * @returns {number} ページ数。読めなければ 0
     */
    function readPageCountFromXref(sourceFile) {
        var subsections = []; /* 新しい区画から順の { start, count, entriesPos } / newest sections first */

        /**
         * 指定した位置から読む
         * @param {number} position - 先頭からの位置（バイト）
         * @param {number} byteCount - 読む量（バイト）
         * @returns {string} 読んだ文字列
         */
        function readBytesAt(position, byteCount) {
            sourceFile.seek(position, 0);
            return sourceFile.read(byteCount);
        }

        /**
         * 相互参照表の1区画を読み、小区画を subsections に足す
         * @param {number} position - 「xref」の位置
         * @returns {{root: number, prev: number}|null} trailer の /Root と /Prev（無ければ -1）。表でなければ null
         */
        function readXrefSection(position) {
            var headerText = readBytesAt(position, 16);
            if (!/^\s*xref/.test(headerText)) return null;
            var cursor = position + headerText.indexOf("xref") + 4;
            while (true) {
                var chunkText = readBytesAt(cursor, 64);
                if (/^\s*trailer/.test(chunkText)) {
                    var trailerText = readBytesAt(cursor, PDF_OBJECT_READ_BYTES);
                    var rootMatch = /\/Root\s+(\d+)\s+\d+\s+R/.exec(trailerText);
                    var prevMatch = /\/Prev\s+(\d+)/.exec(trailerText);
                    return { root: rootMatch ? parseInt(rootMatch[1], 10) : -1, prev: prevMatch ? parseInt(prevMatch[1], 10) : -1 };
                }
                var subsectionMatch = /^\s*(\d+)\s+(\d+)[ \t]*(?:\r\n|\r|\n)/.exec(chunkText);
                if (!subsectionMatch) return null;
                var entriesPos = cursor + subsectionMatch[0].length;
                var entryCount = parseInt(subsectionMatch[2], 10);
                subsections.push({ start: parseInt(subsectionMatch[1], 10), count: entryCount, entriesPos: entriesPos });
                cursor = entriesPos + entryCount * 20; /* 1項目は20バイト固定 / each entry is 20 bytes */
            }
        }

        /**
         * オブジェクト番号から、オブジェクトの本文を読む（endobj まで）
         * @param {number} objectNumber - オブジェクト番号
         * @returns {string|null} 本文。見つからなければ null
         */
        function readObjectText(objectNumber) {
            for (var i = 0; i < subsections.length; i++) {
                var subsection = subsections[i];
                if (objectNumber < subsection.start || objectNumber >= subsection.start + subsection.count) continue;
                var entryMatch = /^(\d{10}) (\d{5}) ([nf])/.exec(readBytesAt(subsection.entriesPos + (objectNumber - subsection.start) * 20, 20));
                if (!entryMatch || entryMatch[3] !== "n") return null;
                var objectOffset = parseInt(entryMatch[1], 10);
                var objectText = readBytesAt(objectOffset, PDF_OBJECT_READ_BYTES);
                /* 子の一覧（/Kids）が長いと収まらないので、endobj が無ければ大きく読み直す / reread larger when /Kids overflows */
                if (objectText.indexOf("endobj") < 0) objectText = readBytesAt(objectOffset, PDF_LARGE_OBJECT_READ_BYTES);
                if (!new RegExp("^\\s*" + objectNumber + "\\s+\\d+\\s+obj").test(objectText)) return null;
                var endIndex = objectText.indexOf("endobj");
                return (endIndex >= 0) ? objectText.substring(0, endIndex) : null;
            }
            return null;
        }

        return readBinaryFile(sourceFile, function () {
            var tailText = readBytesAt(Math.max(0, sourceFile.length - PDF_TAIL_READ_BYTES), PDF_TAIL_READ_BYTES);
            var startxrefMatch = /startxref\s+(\d+)/.exec(tailText.substring(Math.max(0, tailText.lastIndexOf("startxref"))));
            if (!startxrefMatch) return 0;

            /* 追記保存された区画は /Prev で前へたどる / follow /Prev through incremental updates */
            var xrefPos = parseInt(startxrefMatch[1], 10);
            var rootNumber = -1;
            var visitedPositions = {};
            for (var i = 0; i < PDF_XREF_SECTION_LIMIT && xrefPos >= 0 && !visitedPositions[xrefPos]; i++) {
                visitedPositions[xrefPos] = true;
                var trailerInfo = readXrefSection(xrefPos);
                if (!trailerInfo) return 0;
                if (rootNumber < 0) rootNumber = trailerInfo.root;
                xrefPos = trailerInfo.prev;
            }
            if (rootNumber < 0) return 0;

            var catalogText = readObjectText(rootNumber);
            var pagesMatch = catalogText ? /\/Pages\s+(\d+)\s+\d+\s+R/.exec(catalogText) : null;
            if (!pagesMatch) return 0;
            var pagesText = readObjectText(parseInt(pagesMatch[1], 10));
            var countMatch = pagesText ? /\/Count\s+(\d+)/.exec(pagesText) : null;
            return countMatch ? parseInt(countMatch[1], 10) : 0;
        });
    }

    /**
     * PDF / AI ファイルの中身を先頭から読んで総ページ数を推定する（相互参照表から読めなかったときの予備。大きなファイルでは遅い）
     * @param {File} sourceFile - ファイル
     * @returns {number} ページ数。読めなければ 0
     */
    function scanPageCountFromFile(sourceFile) {
        var countPattern = /<<\/Count\s(\d+)/;
        var linearizedPattern = /<<\/Linearized\s.+\/N\s(\d+)\/T\s.+>>/;
        var pagePatterns = [/<<\/Type\/Page\/Parent/, /\/Type\s\/Page\s/, /\/StructParents\s\d+.*\/Type\/Page>>/];
        var pagesTreePattern = /\/Type\/Pages/;
        var pagesCountPattern = /\/Count\s(\d+)/;

        var pageCount = 0;
        var countedPages = 0;
        if (!sourceFile.open("r")) return 0;
        try {
            while (!sourceFile.eof) {
                var line = sourceFile.readln();
                if (countPattern.test(line) || linearizedPattern.test(line)) {
                    pageCount = Number(RegExp.$1);
                    break;
                }
                for (var i = 0; i < pagePatterns.length; i++) {
                    if (pagePatterns[i].test(line)) { countedPages++; break; }
                }
                if (pagesTreePattern.test(line)) {
                    line = sourceFile.readln();
                    if (pagesCountPattern.test(line)) countedPages = Math.max(countedPages, Number(RegExp.$1));
                }
            }
        } catch (e) {
            return 0; /* 読めないファイルはページ数不明として扱う / treat unreadable files as unknown */
        } finally {
            sourceFile.close();
        }
        if (countedPages > 0) pageCount = countedPages;
        return (pageCount > 0) ? pageCount : 0;
    }

    /**
     * キャッシュのキーにするファイルの識別子を返す。#targetengine でキャッシュが Illustrator の終了まで残るので、
     * 更新日時も含めて、ファイルを書き換えたら古い値を使わないようにする
     * @param {File} sourceFile - ファイル
     * @returns {string} パスと更新日時をつないだ文字列
     */
    function getSourceCacheKey(sourceFile) {
        return sourceFile.fsName + "|" + (sourceFile.modified ? sourceFile.modified.getTime() : "");
    }

    /**
     * ファイルをドキュメントとして開いてアートボード数を数える（中身から読めなかったときの予備。セッション中は覚えておく）。
     * すでに開いているファイルは閉じない。数え終えたら元のドキュメントを前面に戻す
     * @param {File} sourceFile - ファイル
     * @param {Document} returnDoc - 数え終えたら前面に戻すドキュメント
     * @returns {number} アートボード数。開けなければ 0
     */
    function countArtboardsByOpening(sourceFile, returnDoc) {
        if (!$.global.SlideCollage_artboardCountCache) $.global.SlideCollage_artboardCountCache = {};
        var countCache = $.global.SlideCollage_artboardCountCache;
        var cacheKey = getSourceCacheKey(sourceFile);
        if (countCache[cacheKey] > 0) return countCache[cacheKey];

        var artboardCount = 0;
        var openedDoc = null;
        /* 開いているかはパスでなく枚数の増減で判定する（日本語パスの比較は外れる） / detect by the document count, not the path */
        var documentCountBefore = app.documents.length;
        try {
            openedDoc = app.open(sourceFile);
            artboardCount = openedDoc.artboards.length;
        } catch (e) {
            /* 開けないファイルは 0 のまま / leave 0 when the file cannot be opened */
        } finally {
            /* 新しく開いたときだけ閉じる。すでに開いていたドキュメントは未保存の編集ごと残す / close only what this opened */
            if (openedDoc && app.documents.length > documentCountBefore) openedDoc.close(SaveOptions.DONOTSAVECHANGES);
            returnDoc.activate();
        }
        if (artboardCount > 0) countCache[cacheKey] = artboardCount;
        return artboardCount;
    }

    // =========================================
    // 配置 / Placement
    // =========================================

    /* plugin/PDFImport/CropTo の値（実測）。ドロップダウンの並び（アート／トリミング／仕上がり／裁ち落とし）と同じ
       Values of plugin/PDFImport/CropTo (measured), in the dropdown's order; 4 is the media box */
    var CROP_TO_VALUES = [0, 1, 2, 3];

    /* AI も PDF と同じ読み込み経路で配置されるので、ページ番号・配置範囲は PDFImport の設定で指定する
       AI files go through the PDF import pipeline too, so both use the PDFImport preferences */
    var PDF_PAGE_NUMBER_PREF = "plugin/PDFImport/PageNumber";
    var PDF_CROP_TO_PREF = "plugin/PDFImport/CropTo";

    /* プレビュー用グループの名前（前回の残りを見つけて消すための目印） / name marking the preview group */
    var PREVIEW_GROUP_NAME = "__SlideCollage_preview__";

    /**
     * ファイルの指定ページを配置する。ページ番号の設定は配置後に1へ戻す
     * @param {Document} doc - 配置先のドキュメント
     * @param {File} sourceFile - 配置するファイル
     * @param {number} pageNumber - ページ（アートボード）番号
     * @param {number} cropToValue - 配置範囲（CROP_TO_VALUES の値）
     * @returns {PlacedItem|null} 配置した画像。失敗したら null
     */
    function placeSourcePage(doc, sourceFile, pageNumber, cropToValue) {
        var placedItem = null;
        app.preferences.setIntegerPreference(PDF_CROP_TO_PREF, cropToValue);
        app.preferences.setIntegerPreference(PDF_PAGE_NUMBER_PREF, pageNumber);
        try {
            placedItem = doc.placedItems.add();
            placedItem.file = sourceFile;
        } catch (e) {
            /* 配置できないページは飛ばす / skip pages that cannot be placed */
            if (placedItem) placedItem.remove();
            placedItem = null;
        } finally {
            app.preferences.setIntegerPreference(PDF_PAGE_NUMBER_PREF, 1);
        }
        return placedItem;
    }

    /**
     * ページを配置したときの大きさを測る（一時的に配置して消す。セッション中は覚えておく）
     * @param {Document} doc - ドキュメント
     * @param {File} sourceFile - ファイル
     * @param {number} pageNumber - ページ番号
     * @param {number} cropToValue - 配置範囲
     * @returns {{width: number, height: number}|null} 大きさ（pt）。測れなければ null
     */
    function measureSourcePage(doc, sourceFile, pageNumber, cropToValue) {
        if (!$.global.SlideCollage_pageSizeCache) $.global.SlideCollage_pageSizeCache = {};
        var sizeCache = $.global.SlideCollage_pageSizeCache;
        var cacheKey = getSourceCacheKey(sourceFile) + "|" + cropToValue + "|" + pageNumber;
        if (sizeCache[cacheKey]) return sizeCache[cacheKey];

        var tempItem = placeSourcePage(doc, sourceFile, pageNumber, cropToValue);
        if (!tempItem) return null;
        var pageSize = { width: tempItem.width, height: tempItem.height };
        tempItem.remove();
        if (!(pageSize.width > 0 && pageSize.height > 0)) return null;
        sizeCache[cacheKey] = pageSize;
        return pageSize;
    }

    /**
     * 前回のプレビューが残っていたら消す（途中で止まったときの後始末）
     * @param {Document} doc - ドキュメント
     * @returns {void}
     */
    function removeLeftoverPreviewGroups(doc) {
        for (var i = doc.groupItems.length - 1; i >= 0; i--) {
            if (doc.groupItems[i].name === PREVIEW_GROUP_NAME) doc.groupItems[i].remove();
        }
    }

    // =========================================
    // グリッド計算 / Grid math
    // =========================================

    /* モード / Layout modes */
    var MODE_GRID = 0;
    var MODE_SPOTLIGHT = 1;
    var MODE_ARTBOARDS = 2;

    /* 方向 / Flow modes */
    var FLOW_HORIZONTAL = 0;
    var FLOW_VERTICAL = 1;
    var FLOW_RANDOM = 2;

    /* コンタクトシートの方向 / Flow modes for Contact Sheet */
    var ARTBOARD_FLOW_Z = 0;         /* 左から右へ並べて次の行へ / left to right, then down */
    var ARTBOARD_FLOW_REVERSE_N = 1; /* 上から下へ並べて次の列へ / top to bottom, then right */

    /**
     * ［＋1スロット］のときの列ごとのスロット数を返す（余りを左の列から配り、偶数列に1つ足す。合計が個数を超えた分は空きになる）
     * @param {number} itemCount - アイテム数
     * @param {number} columnCount - 列数
     * @returns {number[]|null} 列ごとのスロット数。1列なら null（通常の配置）
     */
    function getEvenPlusSlotCounts(itemCount, columnCount) {
        if (columnCount < 2) return null;
        var baseCount = Math.floor(itemCount / columnCount);
        var remainder = itemCount - baseCount * columnCount;
        var slotCounts = [];
        for (var i = 0; i < columnCount; i++) {
            /* 0始まりの奇数番目が、見た目の偶数列（2, 4, 6…） / 0-based odd indexes are the visible even columns */
            slotCounts.push(baseCount + (i < remainder ? 1 : 0) + (i % 2 === 1 ? 1 : 0));
        }
        return slotCounts;
    }

    /**
     * 並び順の番号から、グリッドの列・行を求める
     * @param {number} index - 並び順の番号
     * @param {number} itemCount - アイテム数
     * @param {number} columnCount - 列数
     * @param {number} flowMode - FLOW_HORIZONTAL は行優先、それ以外は列優先
     * @param {number[]|null} slotCounts - ［＋1スロット］の列ごとのスロット数（方向より優先）
     * @returns {{col: number, row: number}} 列と行（0始まり）
     */
    function getGridCell(index, itemCount, columnCount, flowMode, slotCounts) {
        if (slotCounts) {
            var columnStart = 0;
            for (var i = 0; i < slotCounts.length; i++) {
                if (index < columnStart + slotCounts[i]) return { col: i, row: index - columnStart };
                columnStart += slotCounts[i];
            }
            return { col: slotCounts.length - 1, row: 0 };
        }
        if (flowMode === FLOW_HORIZONTAL) {
            return { col: index % columnCount, row: Math.floor(index / columnCount) };
        }
        var rowCount = Math.ceil(itemCount / columnCount);
        return { col: Math.floor(index / rowCount), row: index % rowCount };
    }

    /**
     * グリッド全体がアートボードの内側に収まる倍率（%）を求める
     * @param {Object} fitParams - itemWidth / itemHeight（1つ分の大きさ）/ itemCount / columnCount / gapPt /
     *     innerWidth / innerHeight（マージンを除いた大きさ）/ slotCounts / evenShiftPt / rotateDeg
     * @returns {number} 倍率（整数の%）。求められなければ 100
     */
    function calcAutoFitPercent(fitParams) {
        if (!(fitParams.itemWidth > 0 && fitParams.itemHeight > 0)) return 100;
        var rowCount = Math.ceil(fitParams.itemCount / fitParams.columnCount);
        if (fitParams.slotCounts) rowCount = Math.max.apply(null, fitParams.slotCounts);

        var gridWidth = fitParams.columnCount * fitParams.itemWidth + (fitParams.columnCount - 1) * fitParams.gapPt;
        var gridHeight = rowCount * fitParams.itemHeight + (rowCount - 1) * fitParams.gapPt + Math.abs(fitParams.evenShiftPt);

        /* 回転するときは、グリッド全体を回した外接サイズで見積もる / use the bounding box of the rotated grid */
        if (fitParams.rotateDeg !== 0) {
            var radians = Math.abs(fitParams.rotateDeg) * Math.PI / 180;
            var sinValue = Math.sin(radians);
            var cosValue = Math.cos(radians);
            var rotatedWidth = gridWidth * cosValue + gridHeight * sinValue;
            gridHeight = gridWidth * sinValue + gridHeight * cosValue;
            gridWidth = rotatedWidth;
        }
        if (!(gridWidth > 0 && gridHeight > 0)) return 100;

        var fitPercent = Math.round(Math.min(fitParams.innerWidth / gridWidth, fitParams.innerHeight / gridHeight) * 100);
        return (fitPercent > 0) ? fitPercent : 100;
    }

    /**
     * コンタクトシートで、アートボードの中での並び順の番号から列・行を求める
     * @param {number} slotIndex - アートボードの中での並び順の番号
     * @param {number} columnCount - 1アートボードあたりの列数
     * @param {number} rowCount - 1アートボードあたりの行数
     * @param {number} artboardFlowMode - ARTBOARD_FLOW_Z は行優先、ARTBOARD_FLOW_REVERSE_N は列優先
     * @returns {{col: number, row: number}} 列と行（0始まり）
     */
    function getArtboardGridCell(slotIndex, columnCount, rowCount, artboardFlowMode) {
        if (artboardFlowMode === ARTBOARD_FLOW_REVERSE_N) {
            return { col: Math.floor(slotIndex / rowCount), row: slotIndex % rowCount };
        }
        return { col: slotIndex % columnCount, row: Math.floor(slotIndex / columnCount) };
    }

    /**
     * コンタクトシートで、アイテムを置く枠を求める。マージンの内側を升目に分け、縦横比を保って升目の中央に置く
     * @param {number[]} artboardRect - アートボードの [left, top, right, bottom]
     * @param {Object} cellParams - marginPt / columnCount / rowCount / gridCell（{ col, row }）/
     *     itemSize（{ width, height }、配置したままの大きさ）/ scalePercent（升目に収まる大きさに対する倍率）
     * @returns {{left: number, top: number, width: number, height: number}} 枠
     */
    function calcArtboardCellFrame(artboardRect, cellParams) {
        var innerRect = insetArtboardRect(artboardRect, cellParams.marginPt);
        var cellWidth = innerRect.width / cellParams.columnCount;
        var cellHeight = innerRect.height / cellParams.rowCount;
        var itemSize = cellParams.itemSize;
        var fitRatio = Math.min(cellWidth / itemSize.width, cellHeight / itemSize.height) * cellParams.scalePercent / 100;
        return makeCenteredFrame(
            innerRect.left + (cellParams.gridCell.col + 0.5) * cellWidth,
            innerRect.top - (cellParams.gridCell.row + 0.5) * cellHeight,
            itemSize.width * fitRatio, itemSize.height * fitRatio
        );
    }

    /**
     * コンタクトシートで足すアートボードの位置を求める。元のアートボードから右へ並べ、1段に slotsPerRow 個で折り返して下の段へ
     * @param {number[]} baseRect - 元のアートボードの [left, top, right, bottom]
     * @param {number} slotIndex - 位置の番号（0 が元のアートボード）
     * @param {number} slotsPerRow - 1段に並べる数
     * @returns {number[]} [left, top, right, bottom]（大きさは元のアートボードと同じ）
     */
    function calcArtboardSlotRect(baseRect, slotIndex, slotsPerRow) {
        var width = baseRect[2] - baseRect[0];
        var height = baseRect[1] - baseRect[3];
        var left = baseRect[0] + (slotIndex % slotsPerRow) * (width + ADDED_ARTBOARD_GAP_PT);
        var top = baseRect[1] - Math.floor(slotIndex / slotsPerRow) * (height + ADDED_ARTBOARD_GAP_PT);
        return [left, top, left + width, top - height];
    }

    /**
     * 配列をその場でシャッフルする（Fisher–Yates）
     * @param {Array} values - 並べ替える配列
     * @param {Function} nextRandom - 0 以上 1 未満の数を返す関数
     * @returns {Array} 並べ替えた同じ配列
     */
    function shuffleInPlace(values, nextRandom) {
        for (var i = values.length - 1; i > 0; i--) {
            var swapIndex = Math.floor(nextRandom() * (i + 1));
            var swapValue = values[i];
            values[i] = values[swapIndex];
            values[swapIndex] = swapValue;
        }
        return values;
    }

    /**
     * 0〜count-1 の番号をシャッフルした配列を返す
     * @param {number} count - 個数
     * @returns {number[]} シャッフルした番号
     */
    function shuffledIndexes(count) {
        var indexes = [];
        for (var i = 0; i < count; i++) indexes.push(i);
        return shuffleInPlace(indexes, Math.random);
    }

    /**
     * 種から同じ並びの乱数を返す関数を作る（Park–Miller。プレビューを並べ直しても配置が変わらないようにする）
     * @param {number} seed - 種（1〜2147483646）
     * @returns {Function} 呼ぶたびに 0 以上 1 未満の数を返す関数
     */
    function createSeededRandom(seed) {
        var state = Math.floor(seed) % 2147483647;
        if (state <= 0) state += 2147483646;
        return function () {
            state = state * 16807 % 2147483647;
            return (state - 1) / 2147483646;
        };
    }

    /**
     * 新しい乱数の種を返す
     * @returns {number} 1〜2147483646 の整数
     */
    function newRandomSeed() {
        return Math.floor(Math.random() * 2147483646) + 1;
    }

    /**
     * スポットライトモードの配置を求める。1つ目（表紙）を中央に置き、ほかは範囲を升目に分けてランダムに散らす。
     * 奥のものほど小さく、背面に重ねる
     * @param {Object} spotlightParams - itemSizes（[{ width, height }]、配置したままの大きさ）/
     *     layoutArea（{ left, top, width, height }、並べる範囲）/ scalePercent（スケール）/
     *     coverScalePercent（ほかのスライドに対する表紙の倍率）/ farScalePercent（いちばん奥の大きさ）/
     *     scatterPercent（升目の中心からずらす最大量）/ seed（乱数の種）
     * @returns {{frames: Object[], stackOrder: number[]}} アイテムごとの枠（{ left, top, width, height }）と、背面→前面の重ね順
     */
    function calcSpotlightLayout(spotlightParams) {
        var itemSizes = spotlightParams.itemSizes;
        var layoutArea = spotlightParams.layoutArea;
        var itemCount = itemSizes.length;
        var nextRandom = createSeededRandom(spotlightParams.seed);
        var coverSize = itemSizes[0];

        /* 升目の縦横比がアイテムに近くなるよう行数を決める / choose rows so cells match the item shape */
        var shapeRatio = (layoutArea.width / layoutArea.height) / (coverSize.width / coverSize.height);
        var rowCount = Math.max(1, Math.round(Math.sqrt(itemCount / shapeRatio)));
        var columnCount = Math.max(1, Math.ceil(itemCount / rowCount));
        var cellWidth = layoutArea.width / columnCount;
        var cellHeight = layoutArea.height / rowCount;
        var fitRatio = Math.min(cellWidth / coverSize.width, cellHeight / coverSize.height) * SPOTLIGHT_ITEM_FILL * spotlightParams.scalePercent / 100;

        /* 範囲の中心にいちばん近い升目は表紙のぶん空け、残りを混ぜる / keep the center cell for the cover, shuffle the rest */
        var centerX = layoutArea.left + layoutArea.width / 2;
        var centerY = layoutArea.top - layoutArea.height / 2;
        var cellCenters = [];
        var centerCellIndex = 0;
        var nearestDistance = Infinity;
        for (var row = 0; row < rowCount; row++) {
            for (var col = 0; col < columnCount; col++) {
                var cell = { x: layoutArea.left + (col + 0.5) * cellWidth, y: layoutArea.top - (row + 0.5) * cellHeight };
                var distance = Math.pow(cell.x - centerX, 2) + Math.pow(cell.y - centerY, 2);
                if (distance < nearestDistance) {
                    nearestDistance = distance;
                    centerCellIndex = cellCenters.length;
                }
                cellCenters.push(cell);
            }
        }
        cellCenters.splice(centerCellIndex, 1);
        shuffleInPlace(cellCenters, nextRandom);

        var coverRatio = fitRatio * spotlightParams.coverScalePercent / 100;
        var farRatio = spotlightParams.farScalePercent / 100;
        var scatterRatio = spotlightParams.scatterPercent / 100;
        var frames = [makeCenteredFrame(centerX, centerY, coverSize.width * coverRatio, coverSize.height * coverRatio)];
        var depths = [];
        for (var j = 1; j < itemCount; j++) {
            var targetCell = cellCenters[(j - 1) % cellCenters.length];
            var depth = nextRandom(); /* 0 が奥、1 が手前 / 0 is far, 1 is near */
            var depthRatio = fitRatio * (farRatio + (1 - farRatio) * depth);
            var frameCenterX = targetCell.x + (nextRandom() * 2 - 1) * scatterRatio * cellWidth;
            var frameCenterY = targetCell.y + (nextRandom() * 2 - 1) * scatterRatio * cellHeight;
            frames.push(makeCenteredFrame(frameCenterX, frameCenterY, itemSizes[j].width * depthRatio, itemSizes[j].height * depthRatio));
            depths.push(String(10000 + Math.round(depth * 9999)) + "|" + (10000 + j)); /* 比較関数なしで並べられる文字列キー / string key for a plain sort() */
        }

        /* 奥（小さい）ものから重ね、表紙を最前面に / stack far to near, cover on top */
        depths.sort();
        var stackOrder = [];
        for (var k = 0; k < depths.length; k++) stackOrder.push(parseInt(depths[k].split("|")[1], 10) - 10000);
        stackOrder.push(0);
        return { frames: frames, stackOrder: stackOrder };
    }

    /**
     * 中心と大きさから枠を作る
     * @param {number} centerX - 中心の X（pt）
     * @param {number} centerY - 中心の Y（pt）
     * @param {number} width - 幅（pt）
     * @param {number} height - 高さ（pt）
     * @returns {{left: number, top: number, width: number, height: number}} 枠
     */
    function makeCenteredFrame(centerX, centerY, width, height) {
        return { left: centerX - width / 2, top: centerY + height / 2, width: width, height: height };
    }

    // =========================================
    // アートボードと図形 / Artboard and shapes
    // =========================================

    /**
     * アクティブなアートボードの矩形を返す
     * @param {Document} doc - ドキュメント
     * @returns {number[]} [left, top, right, bottom]
     */
    function getActiveArtboardRect(doc) {
        return doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
    }

    /**
     * アクティブなアートボードから、マージンを除いた内側の矩形を返す
     * @param {Document} doc - ドキュメント
     * @param {number} marginPt - マージン（pt）
     * @returns {{left: number, top: number, width: number, height: number}} 内側の矩形（幅・高さは最低1）
     */
    function getInnerArtboardRect(doc, marginPt) {
        return insetArtboardRect(getActiveArtboardRect(doc), marginPt);
    }

    /**
     * アートボードの矩形から、マージンを除いた内側の矩形を返す
     * @param {number[]} artboardRect - [left, top, right, bottom]
     * @param {number} marginPt - マージン（pt）
     * @returns {{left: number, top: number, width: number, height: number}} 内側の矩形（幅・高さは最低1）
     */
    function insetArtboardRect(artboardRect, marginPt) {
        return {
            left: artboardRect[0] + marginPt,
            top: artboardRect[1] - marginPt,
            width: Math.max(1, Math.abs(artboardRect[2] - artboardRect[0]) - marginPt * 2),
            height: Math.max(1, Math.abs(artboardRect[1] - artboardRect[3]) - marginPt * 2)
        };
    }

    /* 矩形の重なりを見るときの許容値（pt）。突き合わせた辺の浮動小数の誤差を重なりとみなさない
       Tolerance for overlap checks so float error on touching edges does not count */
    var RECT_OVERLAP_TOLERANCE = 0.001;

    /**
     * 矩形がドキュメントのどれかのアートボードと重なるかを返す
     * @param {Document} doc - ドキュメント
     * @param {number[]} rect - [left, top, right, bottom]
     * @returns {boolean} 重なるなら true
     */
    function overlapsAnyArtboard(doc, rect) {
        for (var i = 0; i < doc.artboards.length; i++) {
            var artboardRect = doc.artboards[i].artboardRect;
            if (rect[0] < artboardRect[2] - RECT_OVERLAP_TOLERANCE && artboardRect[0] < rect[2] - RECT_OVERLAP_TOLERANCE &&
                rect[3] < artboardRect[1] - RECT_OVERLAP_TOLERANCE && artboardRect[3] < rect[1] - RECT_OVERLAP_TOLERANCE) return true;
        }
        return false;
    }

    /**
     * 線なし・塗りありの長方形を作業レイヤーに描く
     * @param {Document} doc - ドキュメント
     * @param {number[]} bounds - [left, top, right, bottom]
     * @param {RGBColor} fillColor - 塗り
     * @returns {PathItem} 長方形
     */
    function drawFilledRect(doc, bounds, fillColor) {
        var filledRect = doc.activeLayer.pathItems.rectangle(bounds[1], bounds[0], bounds[2] - bounds[0], bounds[1] - bounds[3]);
        filledRect.stroked = false;
        filledRect.filled = true;
        filledRect.fillColor = fillColor;
        return filledRect;
    }

    /**
     * アートボードと同じ大きさの背景を最背面に描く
     * @param {Document} doc - ドキュメント
     * @param {RGBColor} fillColor - 塗り
     * @returns {PathItem} 背景の長方形
     */
    function drawArtboardBackground(doc, fillColor) {
        var backgroundRect = drawFilledRect(doc, getActiveArtboardRect(doc), fillColor);
        backgroundRect.zOrder(ZOrderMethod.SENDTOBACK);
        return backgroundRect;
    }

    /**
     * 背面のものを暗くする、半透明の黒い長方形を描く
     * @param {Document} doc - ドキュメント
     * @param {number[]} bounds - 覆う範囲 [left, top, right, bottom]
     * @param {number} opacity - 不透明度（%）
     * @returns {PathItem} 長方形
     */
    function drawDimRect(doc, bounds, opacity) {
        var dimRect = drawFilledRect(doc, bounds, makeRGBColor(0, 0, 0));
        dimRect.opacity = opacity;
        return dimRect;
    }

    /**
     * 2つの範囲を合わせた範囲を返す
     * @param {number[]} boundsA - [left, top, right, bottom]
     * @param {number[]} boundsB - [left, top, right, bottom]
     * @returns {number[]} 合わせた範囲
     */
    function mergeBounds(boundsA, boundsB) {
        return [
            Math.min(boundsA[0], boundsB[0]), Math.max(boundsA[1], boundsB[1]),
            Math.max(boundsA[2], boundsB[2]), Math.min(boundsA[3], boundsB[3])
        ];
    }

    /**
     * 矩形のマスクでアイテムをクリップグループにまとめる
     * @param {Document} doc - ドキュメント
     * @param {PageItem[]} itemsToClip - クリップするアイテム
     * @param {{left: number, top: number, width: number, height: number}} clipRect - マスクの矩形
     * @returns {GroupItem} クリップグループ
     */
    function clipItemsToRect(doc, itemsToClip, clipRect) {
        var maskPath = doc.activeLayer.pathItems.rectangle(clipRect.top, clipRect.left, clipRect.width, clipRect.height);
        maskPath.stroked = false;
        maskPath.filled = false;

        var clipGroup = doc.groupItems.add();
        /* 見た目の重なり順を保つよう、背面から順に末尾へ入れる / keep the stacking order */
        for (var i = itemsToClip.length - 1; i >= 0; i--) itemsToClip[i].moveToEnd(clipGroup);
        maskPath.moveToBeginning(clipGroup); /* マスクは最前面 / the mask goes on top */
        clipGroup.clipped = true;
        return clipGroup;
    }

    /**
     * アイテムを同じ大きさの矩形でクリップグループにする（角丸をクリップグループにかけるため）
     * @param {Document} doc - ドキュメント
     * @param {PageItem} item - アイテム
     * @returns {GroupItem} クリップグループ
     */
    function wrapWithClipGroup(doc, item) {
        var bounds = item.geometricBounds; /* [left, top, right, bottom] */
        return clipItemsToRect(doc, [item], {
            left: bounds[0],
            top: bounds[1],
            width: Math.max(1, Math.abs(bounds[2] - bounds[0])),
            height: Math.max(1, Math.abs(bounds[1] - bounds[3]))
        });
    }

    /**
     * 大きさが見開き（横長）かどうか
     * @param {number} width - 幅
     * @param {number} height - 高さ
     * @returns {boolean} 見開きなら true
     */
    function isSpreadSize(width, height) {
        return width > height * SPREAD_ASPECT_RATIO;
    }

    /**
     * 見開きの配置画像を左右の半ページ2つに分ける。複製した画像をそれぞれ半分の矩形でクリップする
     * @param {Document} doc - ドキュメント
     * @param {PlacedItem} spreadItem - 見開きの配置画像
     * @param {boolean} evenPageOnRight - 偶数ページが右なら true（右半分を先に並べる）
     * @returns {GroupItem[]} 並べる順の半ページ（クリップグループ）2つ
     */
    function splitSpreadItem(doc, spreadItem, evenPageOnRight) {
        var bounds = spreadItem.geometricBounds; /* [left, top, right, bottom] */
        var halfWidth = Math.abs(bounds[2] - bounds[0]) / 2;
        var height = Math.abs(bounds[1] - bounds[3]);
        var rightItem = spreadItem.duplicate();
        var leftHalf = clipItemsToRect(doc, [spreadItem], { left: bounds[0], top: bounds[1], width: halfWidth, height: height });
        var rightHalf = clipItemsToRect(doc, [rightItem], { left: bounds[0] + halfWidth, top: bounds[1], width: halfWidth, height: height });
        return evenPageOnRight ? [rightHalf, leftHalf] : [leftHalf, rightHalf];
    }

    /**
     * 角丸のライブエフェクトをかける
     * @param {PageItem} item - アイテム
     * @param {number} radiusPt - 半径（pt）
     * @returns {void}
     */
    function applyRoundCorners(item, radiusPt) {
        item.applyEffect('<LiveEffect name="Adobe Round Corners"><Dict data="R radius ' + radiusPt + ' "/></LiveEffect>');
    }

    /**
     * 見えている範囲の境界を返す。クリップグループの width・geometricBounds はマスクの外に隠れた部分も含むので、
     * クリップグループはマスク（pageItems[0]）の範囲、通常のグループは中身の見えている範囲を合わせた範囲にする
     * A clip group's width and geometricBounds include the masked-out content, so measure its mask (pageItems[0])
     * @param {PageItem} item - アイテム
     * @returns {number[]} [left, top, right, bottom]
     */
    function getVisibleBounds(item) {
        if (item.typename !== "GroupItem") return item.geometricBounds;
        if (item.clipped) return item.pageItems[0].geometricBounds;
        var unionBounds = null;
        for (var i = 0; i < item.pageItems.length; i++) {
            var childBounds = getVisibleBounds(item.pageItems[i]);
            if (!unionBounds) {
                unionBounds = childBounds.slice(0);
                continue;
            }
            unionBounds[0] = Math.min(unionBounds[0], childBounds[0]);
            unionBounds[1] = Math.max(unionBounds[1], childBounds[1]);
            unionBounds[2] = Math.max(unionBounds[2], childBounds[2]);
            unionBounds[3] = Math.min(unionBounds[3], childBounds[3]);
        }
        return unionBounds || item.geometricBounds;
    }

    /**
     * アイテムの見えている範囲が、指定した枠にぴったり収まるよう拡大縮小して移動する
     * @param {PageItem} item - アイテム
     * @param {number} frameLeft - 枠の左端（pt）
     * @param {number} frameTop - 枠の上端（pt）
     * @param {number} frameWidth - 枠の幅（pt）
     * @param {number} frameHeight - 枠の高さ（pt）
     * @returns {void}
     */
    function fitItemToFrame(item, frameLeft, frameTop, frameWidth, frameHeight) {
        var currentBounds = getVisibleBounds(item);
        item.resize(frameWidth / (currentBounds[2] - currentBounds[0]) * 100, frameHeight / (currentBounds[1] - currentBounds[3]) * 100);
        var resizedBounds = getVisibleBounds(item);
        item.translate(frameLeft - resizedBounds[0], frameTop - resizedBounds[1]);
    }

    /**
     * アイテムの中心をアクティブなアートボードの中心に合わせる
     * @param {Document} doc - ドキュメント
     * @param {PageItem} item - アイテム
     * @returns {void}
     */
    function moveCenterToArtboardCenter(doc, item) {
        var artboardRect = getActiveArtboardRect(doc);
        var itemBounds = getVisibleBounds(item);
        var dx = (artboardRect[0] + artboardRect[2]) / 2 - (itemBounds[0] + itemBounds[2]) / 2;
        var dy = (artboardRect[1] + artboardRect[3]) / 2 - (itemBounds[1] + itemBounds[3]) / 2;
        item.translate(dx, dy);
    }

    // =========================================
    // 色 / Color
    // =========================================

    /**
     * RGB の値から RGBColor を作る
     * @param {number} red - 0〜255
     * @param {number} green - 0〜255
     * @param {number} blue - 0〜255
     * @returns {RGBColor} 色
     */
    function makeRGBColor(red, green, blue) {
        var rgbColor = new RGBColor();
        rgbColor.red = red;
        rgbColor.green = green;
        rgbColor.blue = blue;
        return rgbColor;
    }

    /**
     * HEX（#RRGGBB、# は省略可）を RGBColor にする
     * @param {string} hexText - HEX
     * @returns {RGBColor|null} 色。形式が違えば null
     */
    function parseHexColor(hexText) {
        var hexMatch = String(hexText || "").replace(/^\s+|\s+$/g, "").match(/^#?([0-9a-fA-F]{2})([0-9a-fA-F]{2})([0-9a-fA-F]{2})$/);
        if (!hexMatch) return null;
        return makeRGBColor(parseInt(hexMatch[1], 16), parseInt(hexMatch[2], 16), parseInt(hexMatch[3], 16));
    }

    /**
     * カラーピッカーが返した色を RGBColor にする（CMYK・グレーは RGB に変換）
     * @param {Color} pickedColor - 色
     * @returns {RGBColor|null} 色。変換できない種類なら null
     */
    function toRGBColor(pickedColor) {
        if (pickedColor.typename === "RGBColor") return pickedColor;
        var rgbValues;
        if (pickedColor.typename === "CMYKColor") {
            rgbValues = app.convertSampleColor(ImageColorSpace.CMYK,
                [pickedColor.cyan, pickedColor.magenta, pickedColor.yellow, pickedColor.black],
                ImageColorSpace.RGB, ColorConvertPurpose.defaultpurpose);
        } else if (pickedColor.typename === "GrayColor") {
            rgbValues = app.convertSampleColor(ImageColorSpace.GrayScale, [pickedColor.gray],
                ImageColorSpace.RGB, ColorConvertPurpose.defaultpurpose);
        } else {
            return null;
        }
        return makeRGBColor(rgbValues[0], rgbValues[1], rgbValues[2]);
    }

    /**
     * RGBColor を #RRGGBB にする
     * @param {RGBColor} rgbColor - 色
     * @returns {string} HEX
     */
    function toHexColor(rgbColor) {
        var channels = [rgbColor.red, rgbColor.green, rgbColor.blue];
        var hexText = "#";
        for (var i = 0; i < channels.length; i++) {
            var channelHex = Math.round(channels[i]).toString(16);
            hexText += (channelHex.length === 1 ? "0" : "") + channelHex;
        }
        return hexText;
    }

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

    // =========================================
    // ダイアログの部品 / Dialog parts
    // =========================================

    /**
     * パネルを追加して、余白と並びをそろえる
     * @param {Group} parent - 追加先
     * @param {string} title - パネル名
     * @returns {Panel} パネル
     */
    function addPanel(parent, title) {
        var newPanel = parent.add("panel", undefined, title);
        setupPanel(newPanel);
        /* ボタンや入力欄は広げない / keep buttons and fields at their natural width */
        newPanel.alignChildren = ["left", "top"];
        return newPanel;
    }

    /**
     * モードのタブを追加する（中身はパネルと同じく左寄せ）
     * @param {TabbedPanel} tabbedPanel - 追加先
     * @param {string} title - タブ名
     * @returns {Tab} タブ
     */
    function addModeTab(tabbedPanel, title) {
        var newTab = tabbedPanel.add("tab", undefined, title);
        setupTab(newTab, PANEL_SPACING);
        newTab.alignChildren = ["left", "top"];
        return newTab;
    }

    /**
     * 横並びの行を追加する
     * @param {Group|Panel} parent - 追加先
     * @returns {Group} 行
     */
    function addRow(parent) {
        var rowGroup = parent.add("group");
        rowGroup.orientation = "row";
        rowGroup.alignChildren = ["left", "center"];
        return rowGroup;
    }

    /**
     * 余りの幅を吸うスペーサーを追加する（右端のスライダーの位置をそろえる）
     * @param {Group} rowGroup - 行
     * @returns {void}
     */
    function addRowSpacer(rowGroup) {
        var spacer = rowGroup.add("group");
        spacer.alignment = ["fill", "fill"];
        spacer.minimumSize.width = 0;
    }

    /**
     * 「項目名またはチェックボックス・∧∨・入力欄・単位・（スライダー）」の数値行を追加する。
     * 入力・∧∨・↑↓キー・スライダーの値を連動させ、値が変わったら onValueChange を呼ぶ
     * @param {Group|Panel} parent - 追加先
     * @param {Object} rowOptions - label（コロン込みの項目名）または checkboxLabel / tooltip /
     *     characters / min / max / integer / unit / fallback（数値でないときの値）/
     *     slider（{ min, max, shiftStep }。shiftStep を渡すと、shift を押しながらのドラッグでその刻みに吸着する）
     * @returns {Object} 数値行（group / leadControl / checkbox / input / slider と getValue / setValue / isChecked / setChecked / onValueChange）
     */
    function addNumberRow(parent, rowOptions) {
        var numberRow = { onValueChange: null, checkbox: null, slider: null };
        var lastNotifiedState = null;
        numberRow.group = addRow(parent);

        var leadControl;
        if (rowOptions.checkboxLabel) {
            numberRow.checkbox = numberRow.group.add("checkbox", undefined, rowOptions.checkboxLabel);
            leadControl = numberRow.checkbox;
        } else {
            leadControl = numberRow.group.add("statictext", undefined, rowOptions.label);
        }
        numberRow.leadControl = leadControl;
        if (rowOptions.tooltip) leadControl.helpTip = rowOptions.tooltip;

        numberRow.input = addStepperEditText(numberRow.group, "", rowOptions.characters, {
            min: rowOptions.min, max: rowOptions.max, integer: rowOptions.integer,
            onStep: function () { writeValue(numberRow.getValue()); notifyChange(); }
        });
        var unitLabel = numberRow.group.add("statictext", undefined, rowOptions.unit || "");
        if (rowOptions.slider) {
            unitLabel.preferredSize.width = UNIT_LABEL_WIDTH;
            numberRow.group.alignment = ["fill", "center"]; /* 行を広げてスライダーを右端にそろえる / stretch the row so sliders line up at the right */
            addRowSpacer(numberRow.group);
            numberRow.slider = numberRow.group.add("slider", undefined, rowOptions.slider.min, rowOptions.slider.min, rowOptions.slider.max);
            numberRow.slider.preferredSize.width = SLIDER_WIDTH;
        }

        /**
         * 値を下限・上限に収め、整数または小数第2位に丸める
         * @param {number} value - 数値
         * @returns {number} そろえた値
         */
        function normalizeValue(value) {
            if (isNaN(value)) value = rowOptions.fallback || 0;
            if (rowOptions.min !== undefined) value = Math.max(rowOptions.min, value);
            if (rowOptions.max !== undefined) value = Math.min(rowOptions.max, value);
            return rowOptions.integer ? Math.round(value) : roundTo2(value);
        }

        /**
         * 入力欄とスライダーに値を書き込む
         * @param {number} value - 数値
         * @returns {void}
         */
        function writeValue(value) {
            value = normalizeValue(value);
            numberRow.input.text = String(value);
            if (numberRow.slider) numberRow.slider.value = value;
        }

        /**
         * 今の値とチェックの状態を1つの文字列にする
         * @returns {string} 状態
         */
        function getRowState() {
            return numberRow.isChecked() + "|" + numberRow.getValue();
        }

        /**
         * 値かチェックの状態が前回から変わっていれば onValueChange を呼ぶ（同じ値での再描画を避ける）
         * @returns {void}
         */
        function notifyChange() {
            var currentState = getRowState();
            if (currentState === lastNotifiedState) return;
            lastNotifiedState = currentState;
            if (numberRow.onValueChange) numberRow.onValueChange();
        }

        numberRow.getValue = function () {
            return normalizeValue(parseFloat(numberRow.input.text));
        };
        numberRow.isChecked = function () {
            return numberRow.checkbox ? numberRow.checkbox.value : true;
        };
        /* 外から値を入れるときは呼び出し側がプレビューを更新するので、今の状態を通知済みとして控える
           Callers refresh the preview themselves, so record the state as already notified */
        numberRow.setValue = function (value) {
            writeValue(value);
            lastNotifiedState = getRowState();
        };
        numberRow.setChecked = function (isChecked) {
            numberRow.checkbox.value = isChecked;
            updateEnabledState();
            lastNotifiedState = getRowState();
        };

        /**
         * チェックに合わせて入力欄とスライダーの有効／無効を切り替える
         * @returns {void}
         */
        function updateEnabledState() {
            var isEnabled = numberRow.isChecked();
            setStepperEditEnabled(numberRow.input, isEnabled);
            if (numberRow.slider) numberRow.slider.enabled = isEnabled;
        }

        /* 入力中はテキストを書き換えず、スライダーとプレビューだけ追従させる / follow while typing without rewriting the text */
        numberRow.input.onChanging = function () {
            var typedValue = parseFloat(numberRow.input.text);
            if (isNaN(typedValue)) return;
            if (numberRow.slider) numberRow.slider.value = normalizeValue(typedValue);
            notifyChange();
        };
        numberRow.input.onChange = function () {
            writeValue(numberRow.getValue());
            notifyChange();
        };
        if (numberRow.slider) {
            numberRow.slider.onChanging = numberRow.slider.onChange = function () {
                var sliderValue = numberRow.slider.value;
                /* shift を押しながらなら shiftStep 刻みに吸着させる / snap to shiftStep while Shift is held */
                var shiftStep = rowOptions.slider.shiftStep;
                if (shiftStep && ScriptUI.environment.keyboardState.shiftKey) sliderValue = Math.round(sliderValue / shiftStep) * shiftStep;
                writeValue(sliderValue);
                notifyChange();
            };
        }
        if (numberRow.checkbox) {
            numberRow.checkbox.onClick = function () {
                updateEnabledState();
                notifyChange();
            };
        }
        return numberRow;
    }

    /**
     * 数値行の頭（項目名・チェックボックス）の幅を、実際の描画幅でいちばん広いものにそろえる。
     * 固定幅だと「スケール：」のように長い項目名の末尾（コロン）が切れるため、実測してそろえる
     * @param {Object[]} numberRows - addNumberRow() の戻り値の配列
     * @returns {void}
     */
    function alignNumberRowLeads(numberRows) {
        var maxLeadWidth = 0;
        for (var i = 0; i < numberRows.length; i++) {
            /* 作成時に文字列から決まる自然な幅 / natural width set from the text on creation */
            maxLeadWidth = Math.max(maxLeadWidth, numberRows[i].leadControl.preferredSize.width || 0);
        }
        if (!(maxLeadWidth > 0)) return; /* 測れないときは自動の幅のまま / keep automatic widths if unmeasured */
        for (var j = 0; j < numberRows.length; j++) numberRows[j].leadControl.preferredSize.width = maxLeadWidth;
    }

    /**
     * 「チェックボックス・スライダー」の位置調整の行を追加する（数値は出さない）
     * @param {Panel} parent - 追加先
     * @param {string} checkboxLabel - チェックボックスの文言
     * @param {string} tooltip - ヒント
     * @param {number} range - スライダーの範囲（±、定規の単位）
     * @returns {Object} 位置調整の行（checkbox / slider と setChecked / onValueChange）
     */
    function addOffsetRow(parent, checkboxLabel, tooltip, range) {
        var offsetRow = { onValueChange: null };
        var rowGroup = addRow(parent);
        offsetRow.checkbox = rowGroup.add("checkbox", undefined, checkboxLabel);
        offsetRow.checkbox.preferredSize.width = OFFSET_LABEL_WIDTH;
        offsetRow.checkbox.helpTip = tooltip;
        rowGroup.alignment = ["fill", "center"]; /* 行を広げてスライダーを右端にそろえる / stretch the row so sliders line up at the right */
        addRowSpacer(rowGroup);
        offsetRow.slider = rowGroup.add("slider", undefined, 0, -range, range);
        offsetRow.slider.preferredSize.width = SLIDER_WIDTH;

        /**
         * 値が変わったことを知らせる
         * @returns {void}
         */
        function notifyChange() {
            if (offsetRow.onValueChange) offsetRow.onValueChange();
        }

        offsetRow.setChecked = function (isChecked) {
            offsetRow.checkbox.value = isChecked;
            offsetRow.slider.enabled = isChecked;
        };
        offsetRow.checkbox.onClick = function () {
            offsetRow.slider.enabled = offsetRow.checkbox.value;
            notifyChange();
        };
        offsetRow.slider.onChanging = offsetRow.slider.onChange = notifyChange;
        return offsetRow;
    }

    /**
     * 進み具合の文言とバー（0〜100）を追加する。別のパレットにするとモーダルのダイアログの背面に隠れることがあるので、ダイアログの中に置く。
     * 隠しても場所は残るので、読み込み中だけ見せてもレイアウトは動かない
     * @param {Window} dialog - 描き直しに使うダイアログ
     * @param {Panel} parent - 追加先
     * @returns {{window: Window, bar: Progressbar, text: StaticText}} 進み具合の表示一式（初めは隠す）
     */
    function addProgressControls(dialog, parent) {
        /* 空文字で作ると高さが取られないので、1文字分の空白で1行の高さを確保する / a space reserves one line of height */
        var progressText = parent.add("statictext", undefined, " ");
        progressText.alignment = ["fill", "center"]; /* 幅はパネルに合わせ、カラムを広げない / follow the panel width */
        var progressBar = parent.add("progressbar", undefined, 0, 100);
        progressBar.alignment = ["fill", "center"];
        progressText.visible = progressBar.visible = false;
        return { window: dialog, bar: progressBar, text: progressText };
    }

    /**
     * 進み具合のバーと文言を書き換えて、すぐ描き直す（処理の途中では update() しないと表示が変わらない）
     * @param {Object} progress - addProgressControls() の戻り値
     * @param {number} percent - バーの値（0〜100）
     * @param {string} message - 文言
     * @returns {void}
     */
    function setProgress(progress, percent, message) {
        progress.bar.value = Math.min(100, Math.max(0, percent));
        progress.text.text = message;
        progress.window.update();
    }

    // 画面にフィット（再利用パーツ、_templates/FitViewToItems.jsx） / Fit view to items (reusable)

    var FitViewToItems = (function () {

        // =========================================
        // ユーザー設定 / User Settings
        // =========================================

        /* ウィンドウに対して対象が占める割合の既定値（%）と範囲。呼び出し側で上書きできる
           Default share of the window the items fill, in percent, and its range; callers can override the default */
        var DEFAULT_FIT_PERCENT = 65;
        var FIT_PERCENT_RANGE = [10, 100];

        /* Illustratorが受け付ける表示倍率の範囲（3.125%〜6400%） / Zoom range Illustrator accepts */
        var VIEW_ZOOM_RANGE = [0.03125, 64];

        // =========================================
        // ローカライズ / Localization
        // =========================================
        var LABELS = {
            checkbox: {
                fitView: { ja: "画面にフィット", en: "Fit to Window" }
            },
            tooltip: {
                fitView: {
                    ja: "作成するオブジェクトが収まるよう表示倍率を合わせます。",
                    en: "Refits the view to the objects being created."
                },
                fitViewPercent: {
                    ja: "ウィンドウに対するオブジェクトの大きさ（100%でいっぱい）",
                    en: "Size of the objects relative to the window; 100% fills it"
                }
            }
        };

        /**
         * UI言語を返す
         * @returns {string} "ja" または "en"
         */
        function getCurrentLang() {
            return ($.locale.indexOf("ja") === 0) ? "ja" : "en";
        }

        /**
         * LABELS の組から指定言語の文言を返す
         * @param {object} labelSet - { ja: string, en: string } の組
         * @param {string} uiLang - "ja" または "en"
         * @returns {string} 文言（無ければ英語）
         */
        function getLabel(labelSet, uiLang) {
            return (labelSet[uiLang] != null) ? labelSet[uiLang] : labelSet.en;
        }

        // =========================================
        // メイン処理 / Main
        // =========================================

        /**
         * 数値を範囲に収める。数値として読めないときは既定値を返す
         * @param {string|number} value - 入力値
         * @param {number[]} range - [下限, 上限]
         * @param {number} fallbackValue - 読めないときの既定値
         * @returns {number} 範囲内の数値
         */
        function clampNumber(value, range, fallbackValue) {
            var numberValue = Number(value);
            if (isNaN(numberValue) || (typeof value === "string" && !/\S/.test(value))) numberValue = fallbackValue;
            return Math.min(range[1], Math.max(range[0], numberValue));
        }

        /**
         * 「□画面にフィット［65］%」の行を追加する（ラベルとツールチップは内蔵）
         * @param {Group|Panel|Window} parentContainer - 追加先のコンテナ
         * @param {object} [rowOptions] - value: チェックの初期値（既定 false）／percent: 割合の初期値／lang: 表示言語／
         *     stepper: true で入力欄の左に∧∨を付け、↑↓キーでも増減（StepperButtons 部品の addStepper / bindSteppedArrowKeys /
         *     redrawSteppersIn を使う。部品が無ければ∧∨は付けない。増減したら percentInput.onChange を呼ぶ）
         * @returns {{row: Group, checkbox: Checkbox, percentInput: EditText, getFillRatio: function, updateEnabled: function}} 作成したコントロール一式
         */
        function addControls(parentContainer, rowOptions) {
            if (!rowOptions) rowOptions = {};
            var uiLang = rowOptions.lang || getCurrentLang();

            var fitViewRow = parentContainer.add("group");
            fitViewRow.orientation = "row";
            fitViewRow.alignChildren = ["left", "center"];
            fitViewRow.spacing = 6;

            var fitViewCheck = fitViewRow.add("checkbox", undefined, getLabel(LABELS.checkbox.fitView, uiLang));
            fitViewCheck.helpTip = getLabel(LABELS.tooltip.fitView, uiLang);
            /* 明示的に true を渡したときだけONで始める / only an explicit true starts it checked */
            fitViewCheck.value = (rowOptions.value === true);

            var fitPercent = (rowOptions.percent > 0) ? rowOptions.percent : DEFAULT_FIT_PERCENT;
            var percentInput;
            var percentParent = fitViewRow;
            var stepperGroup = null;
            /* StepperButtons の部品が無いスクリプトでは∧∨なしで作る / without the StepperButtons part, build the row without a stepper */
            if (rowOptions.stepper === true && typeof addStepper === "function") {
                /* ∧∨と入力欄は隙間0で突き合わせる / Butt the stepper against the field */
                percentParent = fitViewRow.add("group");
                percentParent.orientation = "row";
                percentParent.alignChildren = ["left", "center"];
                percentParent.spacing = 0;
                percentParent.margins = 0;
                stepperGroup = addStepper(percentParent, function () { return percentInput; }, {
                    integer: true,
                    min: FIT_PERCENT_RANGE[0],
                    max: FIT_PERCENT_RANGE[1],
                    /* text の代入ではイベントが来ないので、増減後に onChange を呼ぶ / assigning text fires no event */
                    onStep: function () { if (percentInput.onChange) percentInput.onChange(); }
                });
            }
            percentInput = percentParent.add("edittext", undefined, String(fitPercent));
            percentInput.characters = 3;
            percentInput.helpTip = getLabel(LABELS.tooltip.fitViewPercent, uiLang);
            if (stepperGroup) bindSteppedArrowKeys(percentInput, stepperGroup); /* ↑↓キーも∧∨と同じ処理で増減 / arrow keys share the stepper's logic */
            var percentUnitLabel = fitViewRow.add("statictext", undefined, "%");

            var controls = {
                row: fitViewRow,
                checkbox: fitViewCheck,
                percentInput: percentInput,

                /**
                 * 入力欄の割合を 0〜1 の比率で返す
                 * @returns {number} ウィンドウに対して占める割合（1でいっぱい）
                 */
                getFillRatio: function () {
                    return clampNumber(percentInput.text, FIT_PERCENT_RANGE, fitPercent) / 100;
                },

                /**
                 * 割合の入力欄をチェックの状態に合わせて有効・無効にする
                 * @returns {void}
                 */
                updateEnabled: function () {
                    percentInput.enabled = fitViewCheck.value;
                    percentUnitLabel.enabled = fitViewCheck.value;
                    if (!stepperGroup) return;
                    stepperGroup.enabled = fitViewCheck.value;
                    /* ∧∨は自作描画なので、表示中なら描き直してディム表示を切り替える / redraw the custom-drawn stepper once shown */
                    if (fitViewRow.window.visible) redrawSteppersIn(stepperGroup);
                }
            };
            controls.updateEnabled();
            return controls;
        }

        /**
         * 複数アイテムを囲む外接範囲を求める（効果を含まない geometricBounds）
         * @param {PageItem[]} targetItems - 対象アイテム
         * @returns {number[]|null} [left, top, right, bottom]（求められない場合は null）
         */
        function getItemsBounds(targetItems) {
            var unionBounds = null;
            for (var i = 0; i < targetItems.length; i++) {
                var itemBounds = targetItems[i].geometricBounds;
                if (unionBounds === null) {
                    unionBounds = [itemBounds[0], itemBounds[1], itemBounds[2], itemBounds[3]];
                    continue;
                }
                if (itemBounds[0] < unionBounds[0]) unionBounds[0] = itemBounds[0];
                if (itemBounds[1] > unionBounds[1]) unionBounds[1] = itemBounds[1];
                if (itemBounds[2] > unionBounds[2]) unionBounds[2] = itemBounds[2];
                if (itemBounds[3] < unionBounds[3]) unionBounds[3] = itemBounds[3];
            }
            return unionBounds;
        }

        /**
         * 対象が指定の割合でウィンドウに収まるよう、中心を合わせて表示倍率を変える
         * 拡大・縮小のどちらも行う（KeepInView と違い、常に同じ大きさに見せる）
         * @param {PageItem[]} targetItems - 対象アイテム
         * @param {object} [fitOptions] - doc: 対象ドキュメント（省略時は最前面）／fillRatio: 占める割合（1でいっぱい）
         * @returns {boolean} 表示を動かしたら true
         */
        function fit(targetItems, fitOptions) {
            if (!targetItems || targetItems.length === 0) return false;
            if (!fitOptions) fitOptions = {};

            var targetDoc = fitOptions.doc || app.activeDocument;
            var bounds = getItemsBounds(targetItems);
            if (bounds === null) return false;

            var itemWidth = bounds[2] - bounds[0];
            var itemHeight = bounds[1] - bounds[3];
            var activeView = targetDoc.activeView;
            activeView.centerPoint = [(bounds[0] + bounds[2]) / 2, (bounds[1] + bounds[3]) / 2];
            if (itemWidth <= 0 || itemHeight <= 0) return true;

            /* 中心をそろえたあとの表示範囲を基準に倍率を求める / Scale from the view bounds after the center has moved */
            var fillRatio = (fitOptions.fillRatio > 0) ? fitOptions.fillRatio : DEFAULT_FIT_PERCENT / 100;
            var viewBounds = activeView.bounds;
            var scale = Math.min(
                (viewBounds[2] - viewBounds[0]) / itemWidth,
                (viewBounds[1] - viewBounds[3]) / itemHeight
            ) * fillRatio;
            activeView.zoom = clampNumber(activeView.zoom * scale, VIEW_ZOOM_RANGE, 1);
            return true;
        }

        /**
         * 現在の表示位置と倍率を控える（キャンセル時に restoreView で戻す）
         * @param {Document} [targetDoc] - 対象ドキュメント（省略時は最前面）
         * @returns {{centerPoint: number[], zoom: number}} 控えた表示状態
         */
        function captureView(targetDoc) {
            var activeView = (targetDoc || app.activeDocument).activeView;
            return { centerPoint: activeView.centerPoint, zoom: activeView.zoom };
        }

        /**
         * captureView で控えた表示位置と倍率に戻す
         * @param {{centerPoint: number[], zoom: number}} viewState - 控えた表示状態
         * @param {Document} [targetDoc] - 対象ドキュメント（省略時は最前面）
         * @returns {void}
         */
        function restoreView(viewState, targetDoc) {
            if (!viewState) return;
            var activeView = (targetDoc || app.activeDocument).activeView;
            activeView.centerPoint = viewState.centerPoint;
            activeView.zoom = viewState.zoom;
        }

        return {
            addControls: addControls,
            fit: fit,
            captureView: captureView,
            restoreView: restoreView,
            getItemsBounds: getItemsBounds
        };

    })();

    // 画面にフィット（再利用パーツ）ここまで / End of the reusable fit view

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

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * ［読み込みファイル］と［アートボードの読み込み］のパネルを追加する
     * @param {Group} parent - 追加先のカラム
     * @param {Object} dialogControls - コントロールを書き込む先
     * @returns {void}
     */
    function addSourcePanels(parent, dialogControls) {
        /* 読み込みファイル / Source file */
        var sourcePanel = addPanel(parent, getLabel("panel.source"));
        dialogControls.btnChooseFile = sourcePanel.add("button", undefined, getLabel("button.chooseFile"));
        dialogControls.sourceNameText = sourcePanel.add("statictext", undefined, getLabel("fallbackName.noFile"));
        dialogControls.sourceNameText.characters = 20;

        /* アートボードの読み込み（範囲・総数・読み込み） / Load artboards */
        var artboardsPanel = addPanel(parent, getLabel("panel.artboards"));
        var rangeRowGroup = addRow(artboardsPanel);
        rangeRowGroup.add("statictext", undefined, labelText("fieldLabel.range")).helpTip = getLabel("tooltip.range");
        dialogControls.rangeInput = rangeRowGroup.add("edittext", undefined, "");
        dialogControls.rangeInput.characters = 10;
        dialogControls.rangeInput.helpTip = getLabel("tooltip.range");

        var countRowGroup = addRow(artboardsPanel);
        countRowGroup.add("statictext", undefined, labelText("fieldLabel.count")).helpTip = getLabel("tooltip.count");
        /* onStep は main 側で入れる（手で増減したら範囲との連動を切る） / onStep is set in main */
        dialogControls.countStepOptions = { integer: true, min: 1 };
        dialogControls.countInput = addStepperEditText(countRowGroup, "", 4, dialogControls.countStepOptions);
        dialogControls.countInput.helpTip = getLabel("tooltip.count");

        dialogControls.btnLoad = artboardsPanel.add("button", undefined, getLabel("button.load"));
        dialogControls.btnLoad.helpTip = getLabel("tooltip.load");
        dialogControls.loadProgress = addProgressControls(dialogControls.dialog, artboardsPanel);
    }

    /**
     * ［アイテム］パネル（配置範囲・角丸・見開きの分割）を追加する
     * @param {Group} parent - 追加先のカラム
     * @param {Object} dialogControls - コントロールを書き込む先
     * @param {Object} rulerUnit - getUnitInfo() の戻り値
     * @returns {void}
     */
    function addItemPanel(parent, dialogControls, rulerUnit) {
        /* アイテム / Items */
        var itemPanel = addPanel(parent, getLabel("panel.item"));
        var cropRowGroup = addRow(itemPanel);
        cropRowGroup.add("statictext", undefined, labelText("fieldLabel.crop")).helpTip = getLabel("tooltip.crop");
        dialogControls.cropDropdown = cropRowGroup.add("dropdownlist", undefined, [
            getLabel("dropdown.cropArt"), getLabel("dropdown.cropCrop"), getLabel("dropdown.cropTrim"), getLabel("dropdown.cropBleed")
        ]);
        dialogControls.cropDropdown.minimumSize.width = 120; /* 項目名と並べてもカラムを広げない幅 / narrow enough beside the label */
        dialogControls.cropDropdown.helpTip = getLabel("tooltip.crop");
        dialogControls.roundRow = addNumberRow(itemPanel, {
            checkboxLabel: labelText("checkbox.roundCorners"), tooltip: getLabel("tooltip.roundCorners"),
            characters: 3, min: 0, unit: rulerUnit.label
        });

        dialogControls.splitSpreadsCheckbox = itemPanel.add("checkbox", undefined, getLabel("checkbox.splitSpreads"));
        dialogControls.splitSpreadsCheckbox.helpTip = getLabel("tooltip.splitSpreads");
        dialogControls.evenPageGroup = addRow(itemPanel);
        dialogControls.evenPageGroup.add("statictext", undefined, labelText("fieldLabel.evenPage")).helpTip = getLabel("tooltip.evenPage");
        dialogControls.evenPageRightRadio = dialogControls.evenPageGroup.add("radiobutton", undefined, getLabel("radio.evenPageRight"));
        dialogControls.evenPageLeftRadio = dialogControls.evenPageGroup.add("radiobutton", undefined, getLabel("radio.evenPageLeft"));
        dialogControls.evenPageRightRadio.helpTip = dialogControls.evenPageLeftRadio.helpTip = getLabel("tooltip.evenPage");
        dialogControls.evenPageRightRadio.value = true;
    }

    /**
     * モードのタブ（グリッド・スポットライト・コンタクトシート）と、それぞれの設定を追加する
     * @param {Group} parent - 追加先のカラム
     * @param {Object} dialogControls - コントロールを書き込む先
     * @param {Object} rulerUnit - getUnitInfo() の戻り値
     * @returns {void}
     */
    function addModeTabs(parent, dialogControls, rulerUnit) {
        /* モード。タブの並びは MODE_GRID / MODE_SPOTLIGHT / MODE_ARTBOARDS の順 / Mode tabs, in MODE_* order */
        dialogControls.modeTabs = parent.add("tabbedpanel");
        dialogControls.modeTabs.alignChildren = "fill";
        var gridPanel = dialogControls.gridPanel = addModeTab(dialogControls.modeTabs, getLabel("tab.grid"));
        dialogControls.spotlightPanel = addModeTab(dialogControls.modeTabs, getLabel("tab.spotlight"));
        var artboardsPanel = dialogControls.artboardsPanel = addModeTab(dialogControls.modeTabs, getLabel("tab.artboards"));

        /* スポットライト / Spotlight */
        dialogControls.coverScaleRow = addNumberRow(dialogControls.spotlightPanel, {
            label: labelText("fieldLabel.cover"), tooltip: getLabel("tooltip.cover"),
            characters: 4, min: 50, max: 300, integer: true, fallback: 190, unit: "%", slider: { min: 50, max: 300 }
        });
        dialogControls.farScaleRow = addNumberRow(dialogControls.spotlightPanel, {
            label: labelText("fieldLabel.farScale"), tooltip: getLabel("tooltip.farScale"),
            characters: 4, min: 20, max: 100, integer: true, fallback: 50, unit: "%", slider: { min: 20, max: 100 }
        });
        dialogControls.scatterRow = addNumberRow(dialogControls.spotlightPanel, {
            label: labelText("fieldLabel.scatter"), tooltip: getLabel("tooltip.scatter"),
            characters: 4, min: 0, max: 100, integer: true, fallback: 70, unit: "%", slider: { min: 0, max: 100 }
        });
        dialogControls.dimRow = addNumberRow(dialogControls.spotlightPanel, {
            label: labelText("fieldLabel.dim"), tooltip: getLabel("tooltip.dim"),
            characters: 4, min: 0, max: 100, integer: true, fallback: 80, unit: "%", slider: { min: 0, max: 100 }
        });

        /* グリッド / Grid */
        var directionRowGroup = addRow(gridPanel);
        directionRowGroup.add("statictext", undefined, labelText("fieldLabel.direction"));
        dialogControls.flowRadios = [
            directionRowGroup.add("radiobutton", undefined, getLabel("radio.horizontal")), /* FLOW_HORIZONTAL */
            directionRowGroup.add("radiobutton", undefined, getLabel("radio.vertical")),   /* FLOW_VERTICAL */
            directionRowGroup.add("radiobutton", undefined, getLabel("radio.random"))      /* FLOW_RANDOM */
        ];
        dialogControls.columnsRow = addNumberRow(gridPanel, {
            label: labelText("fieldLabel.columns"), characters: 4,
            min: 1, max: MAX_COLUMNS, integer: true, fallback: 1, unit: "", slider: { min: 1, max: MAX_COLUMNS }
        });
        dialogControls.spacingRow = addNumberRow(gridPanel, {
            label: labelText("fieldLabel.spacing"), characters: 4,
            min: 0, max: 100, unit: rulerUnit.label, slider: { min: 0, max: 100 }
        });

        /* 偶数列 / Even columns */
        var evenColumnsPanel = dialogControls.evenColumnsPanel = addPanel(gridPanel, getLabel("panel.evenColumns"));
        evenColumnsPanel.alignment = "fill"; /* タブの中身は左寄せなので、パネルだけ幅いっぱいに / stretch within the left-aligned tab */
        dialogControls.evenPlusCheckbox = evenColumnsPanel.add("checkbox", undefined, getLabel("checkbox.evenPlusSlot"));
        dialogControls.evenPlusCheckbox.helpTip = getLabel("tooltip.evenPlusSlot");
        dialogControls.evenShiftRow = addNumberRow(evenColumnsPanel, {
            checkboxLabel: labelText("checkbox.evenShift"), tooltip: getLabel("tooltip.evenShift"),
            characters: 4, min: -200, max: 200, unit: rulerUnit.label, slider: { min: -200, max: 200 }
        });

        /* コンタクトシート / Per artboard */
        dialogControls.artboardColumnsRow = addNumberRow(artboardsPanel, {
            label: labelText("fieldLabel.columns"), tooltip: getLabel("tooltip.artboardColumns"), characters: 4,
            min: 1, max: MAX_ARTBOARD_CELLS, integer: true, fallback: 1, unit: "", slider: { min: 1, max: MAX_ARTBOARD_CELLS }
        });
        dialogControls.artboardRowsRow = addNumberRow(artboardsPanel, {
            label: labelText("fieldLabel.rows"), tooltip: getLabel("tooltip.artboardRows"), characters: 4,
            min: 1, max: MAX_ARTBOARD_CELLS, integer: true, fallback: 1, unit: "", slider: { min: 1, max: MAX_ARTBOARD_CELLS }
        });
        dialogControls.artboardMarginRow = addNumberRow(artboardsPanel, {
            label: labelText("fieldLabel.margin"), tooltip: getLabel("tooltip.artboardMargin"), characters: 4,
            min: 0, max: 100, unit: rulerUnit.label, slider: { min: 0, max: 100 }
        });
        var artboardFlowRowGroup = addRow(artboardsPanel);
        artboardFlowRowGroup.add("statictext", undefined, labelText("fieldLabel.direction")).helpTip = getLabel("tooltip.artboardFlow");
        dialogControls.artboardFlowRadios = [
            artboardFlowRowGroup.add("radiobutton", undefined, getLabel("radio.flowZ")),       /* ARTBOARD_FLOW_Z */
            artboardFlowRowGroup.add("radiobutton", undefined, getLabel("radio.flowReverseN")) /* ARTBOARD_FLOW_REVERSE_N */
        ];
        for (var i = 0; i < dialogControls.artboardFlowRadios.length; i++) {
            dialogControls.artboardFlowRadios[i].helpTip = getLabel("tooltip.artboardFlow");
        }
        dialogControls.artboardScaleRow = addNumberRow(artboardsPanel, {
            label: labelText("fieldLabel.scale"), tooltip: getLabel("tooltip.artboardScale"),
            characters: 4, min: 10, max: 100, integer: true, fallback: 100, unit: "%", slider: { min: 10, max: 100, shiftStep: SCALE_SLIDER_SHIFT_STEP }
        });
    }

    /**
     * ［レイアウト］パネル（スケール・回転・位置調整）を追加する
     * @param {Group} parent - 追加先のカラム
     * @param {Object} dialogControls - コントロールを書き込む先
     * @param {Object} rulerUnit - getUnitInfo() の戻り値
     * @param {Document} doc - ドキュメント（位置調整の範囲をアートボードの大きさから決める）
     * @returns {void}
     */
    function addLayoutPanel(parent, dialogControls, rulerUnit, doc) {
        /* レイアウト / Layout */
        var layoutPanel = dialogControls.layoutPanel = addPanel(parent, getLabel("panel.layout"));
        dialogControls.scaleRow = addNumberRow(layoutPanel, {
            label: labelText("fieldLabel.scale"), tooltip: getLabel("tooltip.scale"),
            characters: 4, min: 10, max: 250, integer: true, fallback: 100, unit: "%", slider: { min: 10, max: 250, shiftStep: SCALE_SLIDER_SHIFT_STEP }
        });
        dialogControls.rotateRow = addNumberRow(layoutPanel, {
            checkboxLabel: labelText("checkbox.rotate"), tooltip: getLabel("tooltip.rotate"),
            characters: 4, min: -30, max: 30, integer: true, unit: "°", slider: { min: -30, max: 30 }
        });
        /* 位置調整のスライダーは、アートボードの幅・高さ（定規の単位）まで動かせる / offset range follows the artboard size */
        var artboardRect = getInnerArtboardRect(doc, 0);
        dialogControls.offsetXRow = addOffsetRow(layoutPanel, labelText("checkbox.offsetX"), getLabel("tooltip.offsetX"), ptToUnit(artboardRect.width, rulerUnit));
        dialogControls.offsetYRow = addOffsetRow(layoutPanel, labelText("checkbox.offsetY"), getLabel("tooltip.offsetY"), ptToUnit(artboardRect.height, rulerUnit));
    }

    /**
     * ［アートボード背景とマスク］パネルを追加する
     * @param {Group} parent - 追加先のカラム
     * @param {Object} dialogControls - コントロールを書き込む先
     * @param {Object} rulerUnit - getUnitInfo() の戻り値
     * @returns {void}
     */
    function addArtboardMaskPanel(parent, dialogControls, rulerUnit) {
        /* アートボード背景とマスク / Artboard background & mask */
        var artboardMaskPanel = dialogControls.artboardMaskPanel = addPanel(parent, getLabel("panel.artboardMask"));
        var backgroundRowGroup = addRow(artboardMaskPanel);
        dialogControls.backgroundCheckbox = backgroundRowGroup.add("checkbox", undefined, labelText("checkbox.background"));
        dialogControls.backgroundSwatch = backgroundRowGroup.add("panel");
        dialogControls.backgroundSwatch.preferredSize = [SWATCH_SIZE, SWATCH_SIZE];
        dialogControls.backgroundSwatch.helpTip = getLabel("tooltip.backgroundHex");
        dialogControls.backgroundHexInput = backgroundRowGroup.add("edittext", undefined, "");
        dialogControls.backgroundHexInput.characters = 7;
        dialogControls.backgroundHexInput.helpTip = getLabel("tooltip.backgroundHex");

        /* マスク・マージン・マスク角丸はそれぞれ1行 / mask, margin and mask corners on separate rows */
        dialogControls.maskCheckbox = artboardMaskPanel.add("checkbox", undefined, getLabel("checkbox.mask"));
        dialogControls.maskCheckbox.helpTip = getLabel("tooltip.mask");
        dialogControls.marginRow = addNumberRow(artboardMaskPanel, {
            label: labelText("fieldLabel.margin"), characters: 5, min: 0, unit: rulerUnit.label
        });
        dialogControls.maskRoundRow = addNumberRow(artboardMaskPanel, {
            checkboxLabel: labelText("checkbox.maskRound"), tooltip: getLabel("tooltip.maskRound"),
            characters: 3, min: 0, unit: rulerUnit.label
        });
    }

    /**
     * 下のボタン行（リセット・画面にフィット・キャンセル・OK）を追加する
     * @param {Object} dialogControls - コントロールを書き込む先
     * @returns {void}
     */
    function addDialogButtons(dialogControls) {
        /* ボタン行（左：リセット・画面にフィット／右：キャンセル・OK） / Button row */
        var buttonRow = addButtonRow(dialogControls.dialog);
        dialogControls.btnReset = buttonRow.leftGroup.add("button", undefined, getLabel("button.reset"));
        dialogControls.btnReset.helpTip = getLabel("tooltip.reset");
        dialogControls.fitViewControls = FitViewToItems.addControls(buttonRow.leftGroup, { lang: uiLang });
        /* 部品の既定の説明は「作成するオブジェクト」向けなので、アートボードに合わせる説明に差し替える / describe the artboard fit */
        dialogControls.fitViewControls.checkbox.helpTip = getLabel("tooltip.fitView");
        dialogControls.btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        dialogControls.btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);
    }

    /**
     * ダイアログを作る（イベントの配線は main 側）
     * @param {Document} doc - ドキュメント
     * @param {Object} rulerUnit - getUnitInfo() の戻り値
     * @returns {Object} ダイアログとコントロール一式
     */
    function buildDialog(doc, rulerUnit) {
        var dialogControls = {};
        dialogControls.dialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(dialogControls.dialog);

        var columnsGroup = dialogControls.dialog.add("group");
        columnsGroup.orientation = "row";
        columnsGroup.alignChildren = ["fill", "fill"];
        columnsGroup.spacing = COLUMN_SPACING;
        var leftColumn = columnsGroup.add("group");
        leftColumn.orientation = "column";
        leftColumn.alignChildren = "fill";
        var rightColumn = columnsGroup.add("group");
        rightColumn.orientation = "column";
        rightColumn.alignChildren = "fill";

        addSourcePanels(leftColumn, dialogControls);
        addItemPanel(leftColumn, dialogControls, rulerUnit);
        addModeTabs(rightColumn, dialogControls, rulerUnit);
        addLayoutPanel(rightColumn, dialogControls, rulerUnit, doc);
        addArtboardMaskPanel(rightColumn, dialogControls, rulerUnit);
        /* スライダーのある行は、頭の幅をそろえて入力欄の位置を合わせる / align the leads of the slider rows */
        alignNumberRowLeads([dialogControls.coverScaleRow, dialogControls.farScaleRow, dialogControls.scatterRow, dialogControls.dimRow, dialogControls.columnsRow, dialogControls.spacingRow, dialogControls.evenShiftRow, dialogControls.artboardColumnsRow, dialogControls.artboardRowsRow, dialogControls.artboardMarginRow, dialogControls.artboardScaleRow, dialogControls.scaleRow, dialogControls.rotateRow]);
        addDialogButtons(dialogControls);
        return dialogControls;
    }

    /**
     * ダイアログで設定し、選んだファイルのアートボードをグリッドに並べる
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel("alert.needDocument"));
            return;
        }
        var doc = app.activeDocument;
        var rulerUnit = getUnitInfo("rulerType");

        var sourceFile = null;          /* 読み込みファイル / source file */
        var sourcePageCount = 0;        /* ファイルのページ数（中身から読めたとき） / page count read from the file */
        var isCountLinkedToRange = true; /* 総数を範囲に合わせるか（手入力したら切る） / whether Total follows the range */
        var isApplyingSettings = false;  /* 設定をまとめて反映している最中か / true while applySettings() runs */
        /* 選んでいるモード。閉じたあとはタブの selection が読めないので控えておく / the tab selection is unreadable after closing */
        var currentLayoutMode = MODE_GRID;
        /* 読み込み中の進み具合の表示（読み込み中だけ入る） / progress controls, set only while loading */
        var loadProgress = null;
        /* コンタクトシートで1枚目に使うアートボード（実行時にアクティブなもの） / the artboard Contact Sheet starts on */
        var baseArtboardIndex = doc.artboards.getActiveArtboardIndex();

        /* 読み込んだプレビューの状態。items は並べる前の順で、baseWidths / baseHeights は配置したままの大きさ
           Loaded preview state; items keep their load order, base sizes are as placed */
        var previewState = {
            items: [], baseWidths: [], baseHeights: [],
            group: null, background: null, rotation: 0, randomOrder: null, roundRadiusPt: 0,
            dimRect: null, spotlightSeed: 0, addedArtboards: [],
            cropIndex: -1, splitSpreads: false, evenPageOnRight: true
        };

        var dialogControls = buildDialog(doc, rulerUnit);
        var initialViewState = FitViewToItems.captureView(doc); /* キャンセルで戻す表示 / view restored on Cancel */

        // -----------------------------------------
        // UI の値 / UI values
        // -----------------------------------------

        /**
         * 選んでいるタブからモードを読み取る
         * @returns {number|null} MODE_GRID / MODE_SPOTLIGHT / MODE_ARTBOARDS。選択が読めなければ null
         */
        function readModeTab() {
            var selectedTab = dialogControls.modeTabs.selection;
            if (!selectedTab) return null;
            /* Tab に index は無いので、タブ名で比べる / Tab has no index, compare by tab title */
            if (selectedTab.text === dialogControls.spotlightPanel.text) return MODE_SPOTLIGHT;
            if (selectedTab.text === dialogControls.artboardsPanel.text) return MODE_ARTBOARDS;
            return MODE_GRID;
        }

        /**
         * モードのタブを返す
         * @param {number} layoutMode - MODE_GRID / MODE_SPOTLIGHT / MODE_ARTBOARDS
         * @returns {Tab} タブ
         */
        function getModeTab(layoutMode) {
            if (layoutMode === MODE_SPOTLIGHT) return dialogControls.spotlightPanel;
            if (layoutMode === MODE_ARTBOARDS) return dialogControls.artboardsPanel;
            return dialogControls.gridPanel;
        }

        /**
         * 選んでいる方向を返す
         * @returns {number} FLOW_HORIZONTAL / FLOW_VERTICAL / FLOW_RANDOM
         */
        function getFlowMode() {
            for (var i = 0; i < dialogControls.flowRadios.length; i++) {
                if (dialogControls.flowRadios[i].value) return i;
            }
            return FLOW_VERTICAL;
        }

        /**
         * コンタクトシートで選んでいる方向を返す
         * @returns {number} ARTBOARD_FLOW_Z / ARTBOARD_FLOW_REVERSE_N
         */
        function getArtboardFlowMode() {
            return dialogControls.artboardFlowRadios[ARTBOARD_FLOW_REVERSE_N].value ? ARTBOARD_FLOW_REVERSE_N : ARTBOARD_FLOW_Z;
        }

        /**
         * 選んでいる配置範囲の CropTo の値を返す
         * @returns {number} CROP_TO_VALUES の値
         */
        function getCropToValue() {
            return CROP_TO_VALUES[dialogControls.cropDropdown.selection ? dialogControls.cropDropdown.selection.index : DEFAULT_SETTINGS.cropIndex];
        }

        /**
         * 回転角を返す（回転がオフなら 0）
         * @returns {number} 角度（°）
         */
        function getRotateDeg() {
            return dialogControls.rotateRow.isChecked() ? dialogControls.rotateRow.getValue() : 0;
        }

        /**
         * 偶数列のずらし量を pt で返す（ずらしがオフなら 0）
         * @returns {number} ずらし量（pt）
         */
        function getEvenShiftPt() {
            return dialogControls.evenShiftRow.isChecked() ? unitToPt(dialogControls.evenShiftRow.getValue(), rulerUnit) : 0;
        }

        /**
         * 読み込んだアイテムの、配置したままの大きさを返す
         * @param {number} itemIndex - アイテムの番号
         * @returns {{width: number, height: number}} 大きさ（pt）
         */
        function getBaseItemSize(itemIndex) {
            return { width: previewState.baseWidths[itemIndex], height: previewState.baseHeights[itemIndex] };
        }

        /**
         * マージンを pt で返す
         * @returns {number} マージン（pt）
         */
        function getMarginPt() {
            return unitToPt(dialogControls.marginRow.getValue(), rulerUnit);
        }

        /**
         * ファイルのページ数を返す（中身から読めなければ、開いてアートボードを数える）
         * @returns {number} ページ数。分からなければ 0
         */
        function getSourcePageCount() {
            if (sourcePageCount > 0) return sourcePageCount;
            if (!sourceFile) return 0;
            return countArtboardsByOpening(sourceFile, doc);
        }

        /**
         * 範囲・総数・ファイルのページ数から、配置するページ番号の並びを返す
         * @returns {number[]} ページ番号の配列
         */
        function getTargetPages() {
            return buildTargetPages(dialogControls.rangeInput.text, parsePositiveInt(dialogControls.countInput.text), getSourcePageCount());
        }

        /**
         * グリッドの1つ分の大きさ（pt、拡大縮小前）を返す。読み込み済みならその1つ目、未読み込みなら一時的に配置して測る
         * @returns {{width: number, height: number}|null} 大きさ。測れなければ null
         */
        function getReferenceItemSize() {
            if (previewState.items.length > 0) return getBaseItemSize(0);
            if (!sourceFile) return null;
            var pageSize = measureSourcePage(doc, sourceFile, getTargetPages()[0], getCropToValue());
            if (pageSize && dialogControls.splitSpreadsCheckbox.value && isSpreadSize(pageSize.width, pageSize.height)) {
                return { width: pageSize.width / 2, height: pageSize.height };
            }
            return pageSize;
        }

        /**
         * 今の設定でアートボードに収まる倍率（%）を返す（スケールの値は含まない）
         * @param {number} itemCount - 並べる数
         * @param {{width: number, height: number}} itemSize - 1つ分の大きさ（pt）
         * @param {number} [evenShiftPtOverride] - ずらし量（pt）をこの値として見積もる（省略時は UI の値）
         * @returns {number} 倍率（%）
         */
        function calcFitPercentForUI(itemCount, itemSize, evenShiftPtOverride) {
            var columnCount = dialogControls.columnsRow.getValue();
            var innerRect = getInnerArtboardRect(doc, getMarginPt());
            return calcAutoFitPercent({
                itemWidth: itemSize.width, itemHeight: itemSize.height,
                itemCount: itemCount, columnCount: columnCount,
                gapPt: unitToPt(dialogControls.spacingRow.getValue(), rulerUnit),
                innerWidth: innerRect.width, innerHeight: innerRect.height,
                slotCounts: dialogControls.evenPlusCheckbox.value ? getEvenPlusSlotCounts(itemCount, columnCount) : null,
                evenShiftPt: (evenShiftPtOverride !== undefined) ? evenShiftPtOverride : getEvenShiftPt(),
                rotateDeg: getRotateDeg()
            });
        }

        // -----------------------------------------
        // 読み込みファイル / Source file
        // -----------------------------------------

        /**
         * 読み込みファイルを設定し、ファイル名・配置範囲・綴じ方向・範囲・総数を更新する
         * @param {File} newSourceFile - ファイル
         * @returns {void}
         */
        function setSourceFile(newSourceFile) {
            sourceFile = newSourceFile;
            dialogControls.sourceNameText.text = decodeURIComponent(sourceFile.name);
            dialogControls.sourceNameText.helpTip = decodeURIComponent(sourceFile.fsName);
            dialogControls.cropDropdown.enabled = isPdfFile(sourceFile);
            /* 綴じ方向から偶数ページの位置を設定する / set the even-page side from the binding direction */
            dialogControls.evenPageRightRadio.value = isRightBoundFile(sourceFile);
            dialogControls.evenPageLeftRadio.value = !dialogControls.evenPageRightRadio.value;

            sourcePageCount = readPageCountFromFile(sourceFile);
            if (sourcePageCount > 0) {
                dialogControls.rangeInput.text = "1-" + sourcePageCount;
                isCountLinkedToRange = true;
                syncCountToRange();
            } else {
                alert(getLabel("alert.pageCountFailed"));
                dialogControls.rangeInput.text = "";
                dialogControls.countInput.text = "";
            }
        }

        /**
         * 総数を範囲のページ数に合わせる（総数を手入力したあとは合わせない）
         * @returns {void}
         */
        function syncCountToRange() {
            if (!isCountLinkedToRange) return;
            var pageCount = parsePageNumbers(dialogControls.rangeInput.text).length;
            dialogControls.countInput.text = (pageCount > 0) ? String(pageCount) : "";
        }

        /**
         * 選択している配置画像が PDF / AI なら、それを読み込みファイルにする
         * @returns {void}
         */
        function useSelectedPlacedFile() {
            var placedItem = findFirstPlacedItem(doc.selection);
            if (!placedItem) return;
            var linkedFile;
            try {
                linkedFile = placedItem.file;
            } catch (e) {
                return; /* リンク切れの画像は file の読み取りで例外になる / a missing link throws on .file */
            }
            if (linkedFile && isPdfOrAiFile(linkedFile)) setSourceFile(linkedFile);
        }

        // -----------------------------------------
        // プレビュー / Preview
        // -----------------------------------------

        /**
         * プレビューのアイテムと背景を消して、状態を空に戻す
         * @returns {void}
         */
        function clearPreview() {
            if (previewState.group) previewState.group.remove(); /* 中のアイテムもまとめて消える / removes its children too */
            if (previewState.background) previewState.background.remove();
            removeAddedArtboards();
            previewState.items = [];
            previewState.baseWidths = [];
            previewState.baseHeights = [];
            previewState.group = null;
            previewState.background = null;
            previewState.rotation = 0;
            previewState.randomOrder = null;
            previewState.roundRadiusPt = 0;
            previewState.dimRect = null;
            previewState.spotlightSeed = 0;
        }

        /**
         * 読み込みファイルの対象ページを配置してプレビューを作り直す
         * @returns {boolean} 読み込めたら true
         */
        function loadPreview() {
            if (!sourceFile) {
                alert(getLabel("alert.needFile"));
                return false;
            }
            clearPreview();
            removeLeftoverPreviewGroups(doc);

            var targetPages = getTargetPages();
            if (!dialogControls.countInput.text) dialogControls.countInput.text = String(targetPages.length);
            var cropToValue = getCropToValue();
            previewState.cropIndex = dialogControls.cropDropdown.selection.index;
            previewState.splitSpreads = dialogControls.splitSpreadsCheckbox.value;
            previewState.evenPageOnRight = dialogControls.evenPageRightRadio.value;

            showLoadProgress(true);
            try {
                placeTargetPages(targetPages, cropToValue);
                updateBackgroundPreview(true); /* 直後の applyLayout で再描画する / applyLayout redraws right after */
                applyLayout(false);
                fitViewToArtboard();
            } finally {
                showLoadProgress(false);
            }
            return true;
        }

        /**
         * 対象のページを配置してプレビューのグループに入れ、配置したままの大きさを控える（見開きは分割する）
         * @param {number[]} targetPages - ページ番号の並び
         * @param {number} cropToValue - 配置範囲
         * @returns {void}
         */
        function placeTargetPages(targetPages, cropToValue) {
            /* 回転・後始末をまとめて扱えるよう、1つのグループに入れる / keep everything in one group for rotation and cleanup */
            previewState.group = doc.groupItems.add();
            previewState.group.name = PREVIEW_GROUP_NAME;
            for (var i = 0; i < targetPages.length; i++) {
                setProgress(loadProgress, i / targetPages.length * PROGRESS_PLACE_END, getLabel("progress.placing", [i + 1, targetPages.length]));
                var placedItem = placeSourcePage(doc, sourceFile, targetPages[i], cropToValue);
                if (!placedItem) continue;
                var placedPieces = [placedItem];
                if (previewState.splitSpreads && isSpreadSize(placedItem.width, placedItem.height)) {
                    placedPieces = splitSpreadItem(doc, placedItem, previewState.evenPageOnRight);
                }
                for (var j = 0; j < placedPieces.length; j++) {
                    placedPieces[j].moveToEnd(previewState.group);
                    previewState.items.push(placedPieces[j]);
                    var pieceBounds = getVisibleBounds(placedPieces[j]);
                    previewState.baseWidths.push(pieceBounds[2] - pieceBounds[0]);
                    previewState.baseHeights.push(pieceBounds[1] - pieceBounds[3]);
                }
            }
        }

        /* 読み込みの進み具合の割り振り（%）。配置まで・並べ終えるまで、残りは再描画。時間のほとんどは配置（1ページ約0.3秒）
           Progress shares: placing, arranging, then redraw; placing takes nearly all the time */
        var PROGRESS_PLACE_END = 90;
        var PROGRESS_ARRANGE_END = 95;

        /**
         * 進み具合の表示を見せる・隠す（どちらも空の状態から）。見せているあいだだけ loadProgress に入れる
         * @param {boolean} isVisible - 見せるなら true
         * @returns {void}
         */
        function showLoadProgress(isVisible) {
            var progressControls = dialogControls.loadProgress;
            progressControls.bar.value = 0;
            progressControls.text.text = "";
            progressControls.text.visible = progressControls.bar.visible = isVisible;
            loadProgress = isVisible ? progressControls : null;
        }

        /**
         * 読み込み中なら、並べ終えた数を進み具合に出す
         * @param {number} doneCount - 並べ終えた数
         * @param {number} itemCount - 並べる数
         * @returns {void}
         */
        function reportArrangeProgress(doneCount, itemCount) {
            if (!loadProgress) return;
            setProgress(loadProgress, PROGRESS_PLACE_END + (PROGRESS_ARRANGE_END - PROGRESS_PLACE_END) * doneCount / itemCount,
                getLabel("progress.arranging", [doneCount, itemCount]));
        }

        /**
         * 読み込み中なら、進み具合の文言だけを書き換える（バーは今の値のまま）
         * @param {string} labelPath - LABELS のパス
         * @param {number} [percent] - バーの値（省略時は今の値）
         * @returns {void}
         */
        function reportProgressMessage(labelPath, percent) {
            if (!loadProgress) return;
            setProgress(loadProgress, (percent !== undefined) ? percent : loadProgress.bar.value, getLabel(labelPath));
        }

        /**
         * ランダムのときの並び順を返す（読み込み直すか方向を選び直すまで同じ順を保つ）
         * @param {number} flowMode - 方向
         * @returns {number[]|null} 並び順。ランダムでなければ null
         */
        function getPlacementOrder(flowMode) {
            if (flowMode !== FLOW_RANDOM) {
                previewState.randomOrder = null;
                return null;
            }
            if (!previewState.randomOrder || previewState.randomOrder.length !== previewState.items.length) {
                previewState.randomOrder = shuffledIndexes(previewState.items.length);
            }
            return previewState.randomOrder;
        }

        /**
         * 今の設定でプレビューのアイテムを並べ直す（大きさ・位置・角丸・回転・位置調整。スポットライトモードは重ね順と暗くする黒も。
         * コンタクトシートはアートボードを足し引きして並べ、回転・位置調整はしない）
         * @param {boolean} withRoundCorners - 角丸もかけるなら true（OK のとき。プレビューではかけない）
         * @returns {void}
         */
        function applyLayout(withRoundCorners) {
            if (previewState.items.length === 0) return;

            var isSpotlightMode = (currentLayoutMode === MODE_SPOTLIGHT);
            var isArtboardsMode = (currentLayoutMode === MODE_ARTBOARDS);
            var rotateDeg = getRotateDeg();
            var offsetXPt = dialogControls.offsetXRow.checkbox.value ? unitToPt(dialogControls.offsetXRow.slider.value, rulerUnit) : 0;
            var offsetYPt = dialogControls.offsetYRow.checkbox.value ? unitToPt(dialogControls.offsetYRow.slider.value, rulerUnit) : 0; /* ＋で下へ / positive moves down */

            /* 暗くする黒は回転の外接範囲に合わせて作り直すので、先に消す / the dimming rectangle is rebuilt after rotation */
            if (previewState.dimRect) {
                previewState.dimRect.remove();
                previewState.dimRect = null;
            }
            /* 前回の回転を戻してから並べる / undo the previous rotation before laying out */
            if (previewState.rotation !== 0) {
                previewState.group.rotate(-previewState.rotation);
                previewState.rotation = 0;
            }

            /* コンタクトシートでなければ、足したアートボードを消す / other modes use only the active artboard */
            var hasArtboardsChanged = isArtboardsMode ? layoutArtboardItems() : syncAddedArtboards(1);
            if (isArtboardsMode) {
                if (withRoundCorners) applyItemRoundCorners();
                reportProgressMessage("progress.redrawing", PROGRESS_ARRANGE_END);
                app.redraw();
                if (hasArtboardsChanged) fitViewToArtboard();
                return;
            }

            /* 回転するときは回したあとで中央に合わせてから位置調整するので、ここでは足さない
               When rotating, the offset is applied after centering, not here */
            var layoutArea = getInnerArtboardRect(doc, getMarginPt());
            if (rotateDeg === 0) {
                layoutArea.left += offsetXPt;
                layoutArea.top -= offsetYPt;
            }
            var stackOrder = isSpotlightMode ? layoutSpotlightItems(layoutArea) : layoutGridItems(layoutArea);

            if (withRoundCorners) applyItemRoundCorners();
            /* 角丸でクリップグループに包むと重なり順が変わるので、そのあとで重ねる / stack after wrapping for round corners */
            if (stackOrder) {
                for (var i = 0; i < stackOrder.length; i++) previewState.items[stackOrder[i]].zOrder(ZOrderMethod.BRINGTOFRONT);
            }

            if (rotateDeg !== 0) {
                previewState.group.rotate(rotateDeg);
                previewState.rotation = rotateDeg;
                moveCenterToArtboardCenter(doc, previewState.group);
                if (offsetXPt !== 0 || offsetYPt !== 0) previewState.group.translate(offsetXPt, -offsetYPt);
            }
            if (isSpotlightMode && previewState.items.length > 1 && dialogControls.dimRow.getValue() > 0) addDimRectBehindCover();
            reportProgressMessage("progress.redrawing", PROGRESS_ARRANGE_END);
            app.redraw();
            if (hasArtboardsChanged) fitViewToArtboard();
        }

        /**
         * グリッドモードで並べる
         * @param {{left: number, top: number, width: number, height: number}} layoutArea - 並べる範囲（位置調整込み）
         * @returns {null} 重ね順は変えない
         */
        function layoutGridItems(layoutArea) {
            var itemCount = previewState.items.length;
            var columnCount = dialogControls.columnsRow.getValue();
            var gapPt = unitToPt(dialogControls.spacingRow.getValue(), rulerUnit);
            var evenShiftPt = getEvenShiftPt();
            var flowMode = getFlowMode();
            var placementOrder = getPlacementOrder(flowMode);
            var slotCounts = dialogControls.evenPlusCheckbox.value ? getEvenPlusSlotCounts(itemCount, columnCount) : null;
            var finalPercent = calcFitPercentForUI(itemCount, getBaseItemSize(0)) * dialogControls.scaleRow.getValue() / 100;

            for (var i = 0; i < itemCount; i++) {
                var itemIndex = placementOrder ? placementOrder[i] : i;
                /* 元の大きさから毎回計算し、拡大縮小が積み重ならないようにする / size from the base each time */
                var cellWidth = previewState.baseWidths[itemIndex] * finalPercent / 100;
                var cellHeight = previewState.baseHeights[itemIndex] * finalPercent / 100;
                var gridCell = getGridCell(i, itemCount, columnCount, flowMode, slotCounts);
                var cellTop = layoutArea.top - gridCell.row * (cellHeight + gapPt);
                if (gridCell.col % 2 === 1) cellTop -= evenShiftPt; /* 偶数列だけずらす / offset even columns */
                fitItemToFrame(previewState.items[itemIndex], layoutArea.left + gridCell.col * (cellWidth + gapPt), cellTop, cellWidth, cellHeight);
                reportArrangeProgress(i + 1, itemCount);
            }
            return null;
        }

        /**
         * スポットライトモードで並べる（1つ目を表紙として中央に、ほかは散らす）
         * @param {{left: number, top: number, width: number, height: number}} layoutArea - 並べる範囲（位置調整込み）
         * @returns {number[]} 背面→前面の重ね順
         */
        function layoutSpotlightItems(layoutArea) {
            if (!previewState.spotlightSeed) previewState.spotlightSeed = newRandomSeed();
            var itemSizes = [];
            for (var i = 0; i < previewState.items.length; i++) itemSizes.push(getBaseItemSize(i));
            var spotlightLayout = calcSpotlightLayout({
                itemSizes: itemSizes, layoutArea: layoutArea,
                scalePercent: dialogControls.scaleRow.getValue(), coverScalePercent: dialogControls.coverScaleRow.getValue(),
                farScalePercent: dialogControls.farScaleRow.getValue(), scatterPercent: dialogControls.scatterRow.getValue(),
                seed: previewState.spotlightSeed
            });
            for (var j = 0; j < previewState.items.length; j++) {
                var frame = spotlightLayout.frames[j];
                fitItemToFrame(previewState.items[j], frame.left, frame.top, frame.width, frame.height);
                reportArrangeProgress(j + 1, previewState.items.length);
            }
            return spotlightLayout.stackOrder;
        }

        /**
         * コンタクトシートで並べる。1アートボードあたり列数×行数ずつ、入りきらない分は足したアートボードへ
         * @returns {boolean} アートボードを足し引きしたら true
         */
        function layoutArtboardItems() {
            var itemCount = previewState.items.length;
            var columnCount = dialogControls.artboardColumnsRow.getValue();
            var rowCount = dialogControls.artboardRowsRow.getValue();
            var slotsPerArtboard = columnCount * rowCount;
            var hasArtboardsChanged = syncAddedArtboards(Math.ceil(itemCount / slotsPerArtboard));
            var artboardRects = getUsedArtboardRects();
            var marginPt = unitToPt(dialogControls.artboardMarginRow.getValue(), rulerUnit);
            var scalePercent = dialogControls.artboardScaleRow.getValue();
            var artboardFlowMode = getArtboardFlowMode();

            for (var i = 0; i < itemCount; i++) {
                var frame = calcArtboardCellFrame(artboardRects[Math.floor(i / slotsPerArtboard)], {
                    marginPt: marginPt, columnCount: columnCount, rowCount: rowCount,
                    gridCell: getArtboardGridCell(i % slotsPerArtboard, columnCount, rowCount, artboardFlowMode),
                    itemSize: getBaseItemSize(i), scalePercent: scalePercent
                });
                fitItemToFrame(previewState.items[i], frame.left, frame.top, frame.width, frame.height);
                reportArrangeProgress(i + 1, itemCount);
            }
            return hasArtboardsChanged;
        }

        /**
         * 並べるのに使うアートボードの数に合わせて、アートボードを足し引きする。数が変わったら足したものを作り直す。
         * 足すアートボードは元のアートボードと同じ大きさで、右へ並べてほぼ正方形になるよう折り返し、既存のアートボードと重なる位置は飛ばす
         * @param {number} artboardCount - 使うアートボードの数（元のアートボードを含む）
         * @returns {boolean} 足し引きしたら true
         */
        function syncAddedArtboards(artboardCount) {
            var addedArtboards = previewState.addedArtboards;
            var neededCount = Math.max(0, artboardCount - 1);
            if (addedArtboards.length === neededCount) return false;
            removeAddedArtboards();
            if (neededCount === 0) return true;
            reportProgressMessage("progress.addingArtboards");

            /* 足すとアクティブなアートボードが変わることがあり、アートボード基準の座標は原点ごと動くので、ドキュメント基準で扱う
               Adding may change the active artboard, which moves the artboard-based origin; work in document coordinates */
            var savedCoordinateSystem = app.coordinateSystem;
            app.coordinateSystem = CoordinateSystem.DOCUMENTCOORDINATESYSTEM;
            try {
                var baseRect = doc.artboards[baseArtboardIndex].artboardRect;
                var slotsPerRow = Math.ceil(Math.sqrt(artboardCount));
                for (var slotIndex = 1; addedArtboards.length < neededCount; slotIndex++) {
                    var slotRect = calcArtboardSlotRect(baseRect, slotIndex, slotsPerRow);
                    if (overlapsAnyArtboard(doc, slotRect)) continue;
                    addedArtboards.push(doc.artboards.add(slotRect));
                }
            } finally {
                app.coordinateSystem = savedCoordinateSystem;
                doc.artboards.setActiveArtboardIndex(baseArtboardIndex);
            }
            return true;
        }

        /**
         * 足したアートボードをすべて消す（あとから足したものから順に）
         * @returns {void}
         */
        function removeAddedArtboards() {
            while (previewState.addedArtboards.length > 0) previewState.addedArtboards.pop().remove();
        }

        /**
         * 並べるのに使うアートボードの矩形を、元のアートボード・足した順に返す
         * @returns {number[][]} [left, top, right, bottom] の配列
         */
        function getUsedArtboardRects() {
            var artboardRects = [doc.artboards[baseArtboardIndex].artboardRect];
            for (var i = 0; i < previewState.addedArtboards.length; i++) artboardRects.push(previewState.addedArtboards[i].artboardRect);
            return artboardRects;
        }

        /**
         * 表紙のすぐ背面に、ほかのアイテムを暗くする黒を敷く（アートボードと並べたアイテム全体を覆う）
         * @returns {void}
         */
        function addDimRectBehindCover() {
            var coverBounds = mergeBounds(getActiveArtboardRect(doc), getVisibleBounds(previewState.group));
            previewState.dimRect = drawDimRect(doc, coverBounds, dialogControls.dimRow.getValue());
            /* 黒をグループの最前面に入れてから、表紙をその上へ送る / put the black on top of the group, then bring the cover above it */
            previewState.dimRect.move(previewState.group, ElementPlacement.PLACEATBEGINNING);
            previewState.items[0].zOrder(ZOrderMethod.BRINGTOFRONT);
        }

        /**
         * アイテムに角丸をかける。配置画像は同じ大きさのクリップグループに入れ、角丸はクリップグループにかける
         * @returns {void}
         */
        function applyItemRoundCorners() {
            if (!dialogControls.roundRow.isChecked()) return;
            var radiusPt = unitToPt(dialogControls.roundRow.getValue(), rulerUnit);
            if (!(radiusPt > 0)) return;

            for (var i = 0; i < previewState.items.length; i++) {
                if (previewState.items[i].typename === "GroupItem") continue; /* 包み済み・見開きの半ページ / already a clip group */
                var clipGroup = wrapWithClipGroup(doc, previewState.items[i]);
                clipGroup.moveToEnd(previewState.group);
                previewState.items[i] = clipGroup; /* 番号を保ち、元の大きさ・並び順と対応させる / keep the index */
            }
            if (previewState.roundRadiusPt === radiusPt) return;
            for (var j = 0; j < previewState.items.length; j++) applyRoundCorners(previewState.items[j], radiusPt);
            previewState.roundRadiusPt = radiusPt;
        }

        /**
         * 読み込み済みならプレビューを並べ直す
         * @returns {void}
         */
        function refreshPreview() {
            if (previewState.items.length > 0) applyLayout(false);
        }

        /**
         * 配置範囲や見開きの分割など、配置し直しが要る設定が変わっていたら読み込み直し、それ以外は並べ直す
         * @returns {void}
         */
        function reloadOrRefreshPreview() {
            if (isApplyingSettings || previewState.items.length === 0) return;
            if (previewNeedsReload()) loadPreview();
            else applyLayout(false);
        }

        /**
         * 読み込んだときから、配置し直しが要る設定（配置範囲・見開きの分割・偶数ページの側）が変わったかを返す
         * @returns {boolean} 読み込み直しが要るなら true
         */
        function previewNeedsReload() {
            return previewState.cropIndex !== dialogControls.cropDropdown.selection.index ||
                previewState.splitSpreads !== dialogControls.splitSpreadsCheckbox.value ||
                (previewState.splitSpreads && previewState.evenPageOnRight !== dialogControls.evenPageRightRadio.value);
        }

        /**
         * ［画面にフィット］がオンなら、アクティブなアートボード（コンタクトシートで足したときはそれも含めて）が収まるよう表示を合わせる。
         * 並べたアイテムはアートボードに合わせて配置され、半ページのクリップグループは隠れた部分も境界に含むため、アートボードを基準にする
         * @returns {void}
         */
        function fitViewToArtboard() {
            if (!dialogControls.fitViewControls.checkbox.value) return;
            /* fit() は geometricBounds だけを読むので、アートボードの矩形を渡す / fit() only reads geometricBounds */
            var artboardRects = getUsedArtboardRects();
            var fitTargets = [];
            for (var i = 0; i < artboardRects.length; i++) fitTargets.push({ geometricBounds: artboardRects[i] });
            FitViewToItems.fit(fitTargets, { doc: doc, fillRatio: dialogControls.fitViewControls.getFillRatio() });
            app.redraw();
        }

        /**
         * 背景色の色見本を塗り直し、背景の有効／無効を切り替える
         * @returns {void}
         */
        function updateBackgroundControls() {
            var isEnabled = dialogControls.backgroundCheckbox.value;
            dialogControls.backgroundSwatch.enabled = isEnabled;
            dialogControls.backgroundHexInput.enabled = isEnabled;
            var swatchColor = getBackgroundColor();
            var swatchGraphics = dialogControls.backgroundSwatch.graphics;
            swatchGraphics.backgroundColor = swatchGraphics.newBrush(swatchGraphics.BrushType.SOLID_COLOR,
                [swatchColor.red / 255, swatchColor.green / 255, swatchColor.blue / 255, 1]);
        }

        /**
         * 背景色を返す（HEX が正しくなければ黒）
         * @returns {RGBColor} 背景色
         */
        function getBackgroundColor() {
            return parseHexColor(dialogControls.backgroundHexInput.text) || makeRGBColor(0, 0, 0);
        }

        /**
         * プレビューの背景だけを作る・塗り直す・消す（並べ直さない）
         * @param {boolean} [skipRedraw] - 再描画しない（すぐあとで並べ直して再描画するとき）
         * @returns {void}
         */
        function updateBackgroundPreview(skipRedraw) {
            if (previewState.items.length === 0) return;
            /* コンタクトシートでは背景を敷かない / no background in Contact Sheet */
            if (!dialogControls.backgroundCheckbox.value || currentLayoutMode === MODE_ARTBOARDS) {
                if (previewState.background) previewState.background.remove();
                previewState.background = null;
            } else if (!previewState.background) {
                previewState.background = drawArtboardBackground(doc, getBackgroundColor());
            } else {
                previewState.background.fillColor = getBackgroundColor();
            }
            placeBackgroundBehind(previewState.group);
            if (!skipRedraw) app.redraw();
        }

        /**
         * 背景を、指定したアイテムのすぐ背面に置く（最背面送りだけでは、あとから作るグループとの前後が保証されない）
         * @param {PageItem} frontItem - 背景より前に見せるアイテム
         * @returns {void}
         */
        function placeBackgroundBehind(frontItem) {
            if (previewState.background && frontItem) previewState.background.move(frontItem, ElementPlacement.PLACEAFTER);
        }

        /**
         * カラーピッカーで背景色を選ぶ
         * @returns {void}
         */
        function pickBackgroundColor() {
            /* 選んだ色は戻り値で返り、型はドキュメントのカラーモードに従う（渡した色は書き換わらない）
               The picked color is returned in the document's color model; the argument is left unchanged */
            var pickedColor = toRGBColor(app.showColorPicker(getBackgroundColor()));
            if (!pickedColor) return;
            dialogControls.backgroundHexInput.text = toHexColor(pickedColor);
            updateBackgroundControls();
            updateBackgroundPreview();
        }

        /**
         * マスクに合わせて、マージンとマスク角丸の有効／無効を切り替える
         * @returns {void}
         */
        function updateMaskControls() {
            var isMaskEnabled = dialogControls.maskCheckbox.value;
            dialogControls.marginRow.group.enabled = isMaskEnabled;
            dialogControls.maskRoundRow.group.enabled = isMaskEnabled;
            redrawSteppersIn(dialogControls.marginRow.group);
            redrawSteppersIn(dialogControls.maskRoundRow.group);
        }

        /**
         * スポットライトの初期値にする（回転・背景・マスク角丸なし、マスクはアートボードぴったり）
         * @returns {void}
         */
        function applySpotlightValues() {
            dialogControls.rotateRow.setChecked(false);
            dialogControls.marginRow.setValue(0);
            dialogControls.maskRoundRow.setChecked(false);
            dialogControls.backgroundCheckbox.value = false;
            updateBackgroundControls();
        }

        /**
         * グリッドに戻したとき、スポットライトで書き換えた値をダイアログを開いたときの値（DEFAULT_SETTINGS）に戻す
         * @returns {void}
         */
        function applyGridModeValues() {
            dialogControls.rotateRow.setChecked(DEFAULT_SETTINGS.rotateEnabled);
            dialogControls.marginRow.setValue(roundTo2(ptToUnit(DEFAULT_SETTINGS.marginPt, rulerUnit)));
            dialogControls.maskRoundRow.setChecked(DEFAULT_SETTINGS.maskRoundEnabled);
            dialogControls.backgroundCheckbox.value = DEFAULT_SETTINGS.backgroundEnabled;
            updateBackgroundControls();
        }

        /**
         * 表に出たモードのタブの ▲▼ を描き直す（隠れていたあいだは onDraw が呼ばれない）。
         * コンタクトシートでは［レイアウト］［アートボード背景とマスク］を使わないので無効にする
         * @returns {void}
         */
        function updateModeControls() {
            redrawSteppersIn(getModeTab(currentLayoutMode));
            var usesSingleArtboard = (currentLayoutMode !== MODE_ARTBOARDS);
            dialogControls.layoutPanel.enabled = usesSingleArtboard;
            dialogControls.artboardMaskPanel.enabled = usesSingleArtboard;
            redrawSteppersIn(dialogControls.layoutPanel);
            redrawSteppersIn(dialogControls.artboardMaskPanel);
        }

        /**
         * 見開きの分割に合わせて、偶数ページの位置の有効／無効を切り替える
         * @returns {void}
         */
        function updateEvenPageControls() {
            dialogControls.evenPageGroup.enabled = dialogControls.splitSpreadsCheckbox.value;
        }

        // -----------------------------------------
        // 設定の反映・リセット / Settings and reset
        // -----------------------------------------

        /**
         * 設定の値をダイアログに書き込む
         * @param {Object} settings - DEFAULT_SETTINGS と同じ形
         * @returns {void}
         */
        function applySettings(settings) {
            /* selection の代入で onChange が走るので、反映し終えるまで読み込み直しを止める / assigning selection fires onChange */
            isApplyingSettings = true;
            currentLayoutMode = settings.layoutMode;
            dialogControls.modeTabs.selection = getModeTab(settings.layoutMode);
            updateModeControls();
            dialogControls.coverScaleRow.setValue(settings.coverScale);
            dialogControls.farScaleRow.setValue(settings.farScale);
            dialogControls.scatterRow.setValue(settings.scatter);
            dialogControls.dimRow.setValue(settings.dimOpacity);
            dialogControls.cropDropdown.selection = settings.cropIndex;
            dialogControls.roundRow.setChecked(settings.roundEnabled);
            dialogControls.roundRow.setValue(settings.roundRadius);
            dialogControls.splitSpreadsCheckbox.value = settings.splitSpreads;
            updateEvenPageControls();

            dialogControls.flowRadios[settings.flowMode].value = true;
            dialogControls.columnsRow.setValue(settings.columns);
            dialogControls.spacingRow.setValue(roundTo2(ptToUnit(settings.spacingPt, rulerUnit)));
            dialogControls.evenPlusCheckbox.value = settings.evenPlusSlot;
            dialogControls.evenShiftRow.setChecked(settings.evenShiftEnabled);
            dialogControls.evenShiftRow.setValue(settings.evenShift);

            dialogControls.artboardColumnsRow.setValue(settings.artboardColumns);
            dialogControls.artboardRowsRow.setValue(settings.artboardRows);
            dialogControls.artboardMarginRow.setValue(roundTo2(ptToUnit(settings.artboardMarginPt, rulerUnit)));
            dialogControls.artboardFlowRadios[settings.artboardFlowMode].value = true;
            dialogControls.artboardScaleRow.setValue(settings.artboardScale);

            dialogControls.scaleRow.setValue(settings.scale);
            dialogControls.rotateRow.setChecked(settings.rotateEnabled);
            dialogControls.rotateRow.setValue(settings.rotate);
            dialogControls.offsetXRow.setChecked(false);
            dialogControls.offsetXRow.slider.value = 0;
            dialogControls.offsetYRow.setChecked(false);
            dialogControls.offsetYRow.slider.value = 0;

            dialogControls.backgroundCheckbox.value = settings.backgroundEnabled;
            dialogControls.backgroundHexInput.text = settings.backgroundHex;
            updateBackgroundControls();
            dialogControls.maskCheckbox.value = settings.maskEnabled;
            dialogControls.marginRow.setValue(roundTo2(ptToUnit(settings.marginPt, rulerUnit)));
            dialogControls.maskRoundRow.setChecked(settings.maskRoundEnabled);
            dialogControls.maskRoundRow.setValue(settings.maskRoundRadius);
            updateMaskControls();
            isApplyingSettings = false;
        }

        /**
         * 左右の余白がそろうよう、横方向の位置調整をオンにして値を入れる（回転なしのグリッドを前提に計算）
         * @returns {void}
         */
        function centerGridHorizontally() {
            if (currentLayoutMode !== MODE_GRID) return; /* スポットライトモードは中央に置くので不要 / spotlight mode is already centered */
            var itemSize = getReferenceItemSize();
            if (!itemSize) return;
            var itemCount = (previewState.items.length > 0) ? previewState.items.length : getTargetPages().length;
            var columnCount = dialogControls.columnsRow.getValue();
            var itemWidth = itemSize.width * calcFitPercentForUI(itemCount, itemSize) * dialogControls.scaleRow.getValue() / 10000;
            var gridWidth = columnCount * itemWidth + (columnCount - 1) * unitToPt(dialogControls.spacingRow.getValue(), rulerUnit);
            var offsetValue = ptToUnit((getInnerArtboardRect(doc, getMarginPt()).width - gridWidth) / 2, rulerUnit);
            if (!isFinite(offsetValue)) return;
            dialogControls.offsetXRow.setChecked(true);
            dialogControls.offsetXRow.slider.value = offsetValue;
        }

        /**
         * ファイルと範囲以外の設定をリセットの値に戻し、プレビューに反映する
         * @returns {void}
         */
        function resetSettings() {
            var resetSettingsValues = {};
            for (var settingKey in DEFAULT_SETTINGS) resetSettingsValues[settingKey] = DEFAULT_SETTINGS[settingKey];
            for (var overrideKey in RESET_OVERRIDES) resetSettingsValues[overrideKey] = RESET_OVERRIDES[overrideKey];
            resetSettingsValues.layoutMode = currentLayoutMode; /* モードは戻さない / keep the mode */
            applySettings(resetSettingsValues);
            /* スポットライトのままなら、スポットライトの初期値を入れ直す / in Spotlight, reapply the spotlight values */
            if (currentLayoutMode === MODE_SPOTLIGHT) {
                applySpotlightValues();
                updateBackgroundPreview(true);
            }
            /* 中央寄せは読み込み直したあとのアイテムで測る / measure the centering on the reloaded items */
            if (previewState.items.length > 0 && previewNeedsReload()) loadPreview();
            centerGridHorizontally();
            refreshPreview();
        }

        /**
         * 偶数列のずらし量を自動で入れる（1つ分の高さと間隔の和の半分で、半マスずれる）。
         * ずらすと全体が縮んで1つ分の高さも変わるので、ずらし量と倍率が落ち着くまで数回計算し直す
         * @returns {void}
         */
        function setDefaultEvenShift() {
            var itemSize = getReferenceItemSize();
            if (!itemSize) return;
            var itemCount = (previewState.items.length > 0) ? previewState.items.length : getTargetPages().length;
            var gapPt = unitToPt(dialogControls.spacingRow.getValue(), rulerUnit);
            var evenShiftPt = 0;
            for (var i = 0; i < 5; i++) {
                var itemHeight = itemSize.height * calcFitPercentForUI(itemCount, itemSize, evenShiftPt) * dialogControls.scaleRow.getValue() / 10000;
                evenShiftPt = (itemHeight + gapPt) / 2;
            }
            dialogControls.evenShiftRow.setValue(ptToUnit(evenShiftPt, rulerUnit));
        }

        // -----------------------------------------
        // 確定 / Finalize
        // -----------------------------------------

        /**
         * プレビューを確定する。角丸をかけて並べ直し、マスクがオンならマージンの内側でクリップする（コンタクトシートではクリップしない）
         * @returns {void}
         */
        function finalizePreview() {
            if (previewState.items.length === 0) {
                clearPreview(); /* 1つも配置できなかったときは空のグループを残さない / leave no empty group */
                return;
            }
            applyLayout(true);
            previewState.group.name = "";
            if (!dialogControls.maskCheckbox.value || currentLayoutMode === MODE_ARTBOARDS) {
                placeBackgroundBehind(previewState.group);
                return;
            }
            var maskGroup = clipItemsToRect(doc, [previewState.group], getInnerArtboardRect(doc, getMarginPt()));
            var maskRadiusPt = unitToPt(dialogControls.maskRoundRow.getValue(), rulerUnit);
            if (dialogControls.maskRoundRow.isChecked() && maskRadiusPt > 0) applyRoundCorners(maskGroup, maskRadiusPt);
            placeBackgroundBehind(maskGroup);
        }

        // -----------------------------------------
        // イベント / Events
        // -----------------------------------------

        dialogControls.btnChooseFile.onClick = function () {
            var chosenFile = File.openDialog(getLabel("dialog.chooseFile"), "PDF/AI:*.pdf;*.ai");
            if (!chosenFile) return;
            if (!isPdfOrAiFile(chosenFile)) {
                alert(getLabel("alert.pickPdfAi"));
                return;
            }
            setSourceFile(chosenFile);
        };
        dialogControls.rangeInput.onChanging = syncCountToRange;
        dialogControls.countInput.onChanging = dialogControls.countStepOptions.onStep = function () {
            isCountLinkedToRange = false;
        };
        dialogControls.btnLoad.onClick = loadPreview;

        dialogControls.cropDropdown.onChange = reloadOrRefreshPreview;
        dialogControls.splitSpreadsCheckbox.onClick = function () {
            updateEvenPageControls();
            reloadOrRefreshPreview();
        };
        dialogControls.evenPageRightRadio.onClick = dialogControls.evenPageLeftRadio.onClick = reloadOrRefreshPreview;

        var layoutRows = [dialogControls.coverScaleRow, dialogControls.farScaleRow, dialogControls.scatterRow, dialogControls.dimRow, dialogControls.columnsRow, dialogControls.spacingRow, dialogControls.evenShiftRow, dialogControls.scaleRow, dialogControls.rotateRow, dialogControls.marginRow, dialogControls.offsetXRow, dialogControls.offsetYRow, dialogControls.artboardColumnsRow, dialogControls.artboardRowsRow, dialogControls.artboardMarginRow, dialogControls.artboardScaleRow];
        for (var i = 0; i < layoutRows.length; i++) layoutRows[i].onValueChange = refreshPreview;

        /* ずらしをオンにしたら、ずらし量を自動で入れてから並べ直す / auto-fill the offset when Shift is turned on */
        var toggleEvenShiftControls = dialogControls.evenShiftRow.checkbox.onClick;
        dialogControls.evenShiftRow.checkbox.onClick = function () {
            toggleEvenShiftControls();
            if (!dialogControls.evenShiftRow.isChecked()) return;
            setDefaultEvenShift();
            refreshPreview();
        };
        /* 角丸・マスク角丸は OK のときだけかけるので、プレビューは更新しない / round corners apply only on OK */

        for (var j = 0; j < dialogControls.flowRadios.length; j++) {
            dialogControls.flowRadios[j].onClick = function () {
                previewState.randomOrder = null; /* ランダムを選び直したら並びも引き直す / reshuffle on every click */
                refreshPreview();
            };
        }
        for (var k = 0; k < dialogControls.artboardFlowRadios.length; k++) dialogControls.artboardFlowRadios[k].onClick = refreshPreview;
        dialogControls.evenPlusCheckbox.onClick = refreshPreview;
        dialogControls.modeTabs.onChange = function () {
            if (isApplyingSettings) return; /* applySettings() の selection 代入でも呼ばれる / also fired by applySettings() */
            /* 閉じるときにも呼ばれ、selection が読めないことがある。グリッドと取り違えないよう無視する
               Also fires on close with an unreadable selection; ignore it rather than mistaking it for Grid */
            var newLayoutMode = readModeTab();
            if (newLayoutMode === null || newLayoutMode === currentLayoutMode) return;
            currentLayoutMode = newLayoutMode;
            previewState.spotlightSeed = 0; /* スポットライトを選び直したら配置も引き直す / reshuffle on every switch */
            if (currentLayoutMode === MODE_SPOTLIGHT) applySpotlightValues();
            else if (currentLayoutMode === MODE_GRID) applyGridModeValues();
            updateBackgroundPreview(true); /* 直後の refreshPreview で再描画する / refreshPreview redraws right after */
            updateModeControls();
            refreshPreview();
        };

        dialogControls.backgroundCheckbox.onClick = function () {
            updateBackgroundControls();
            updateBackgroundPreview();
        };
        dialogControls.backgroundHexInput.onChange = function () {
            updateBackgroundControls();
            updateBackgroundPreview();
        };
        dialogControls.backgroundSwatch.addEventListener("mousedown", pickBackgroundColor);
        dialogControls.maskCheckbox.onClick = updateMaskControls;

        dialogControls.btnReset.onClick = resetSettings;
        dialogControls.fitViewControls.checkbox.onClick = function () {
            dialogControls.fitViewControls.updateEnabled();
            fitViewToArtboard();
        };
        dialogControls.fitViewControls.percentInput.onChange = fitViewToArtboard;
        dialogControls.btnOK.onClick = function () {
            /* 読み込んでいなければ、ここで配置してから確定する / load first when nothing has been loaded */
            if (previewState.items.length === 0 && !loadPreview()) return;
            dialogControls.dialog.close(1);
        };

        // -----------------------------------------
        // 初期化と表示 / Initialize and show
        // -----------------------------------------

        applySettings(DEFAULT_SETTINGS);
        dialogControls.cropDropdown.enabled = false;
        useSelectedPlacedFile();
        if (sourceFile) setDefaultEvenShift();

        addVersionFooter(dialogControls.dialog);
        prepareDialogWindow(dialogControls.dialog, SCRIPT_NAME);
        if (dialogControls.dialog.show() === 1) {
            finalizePreview();
        } else {
            clearPreview();
            FitViewToItems.restoreView(initialViewState, doc);
            app.redraw();
        }
        doc.selection = null; /* ダイアログを閉じたら選択を解除 / clear the selection after closing */
    }

    main();

})();
