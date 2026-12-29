#target illustrator
#targetengine "SwapObjectsByDraggingEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.SwapObjectsByDragging
Meta-Default-language=ja
Name=模式図のドラッグ＆ドロップでオブジェクトを入れ替え
Name[en]=Swap or reorder objects by dragging shapes in a schematic
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.13.4
Release-Date=2026-12-27
Tags=alignment,整列
X-com.swwwitch-Script-Name=SwapObjectsByDragging
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SwapObjectsByDragging.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SwapObjectsByDragging.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/nb8f874af2c0e
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/SwapObjectsByDragging.jsx
Description-BEGIN
[ja]
選択しているオブジェクトの形・位置関係・重なり順を、ダイアログボックスの中に模式図として描画します。図形を別の図形の上にドラッグ＆ドロップすると、実物のその2つだけを入れ替えます（並び順を変える動き、文字列だけ・見た目だけを入れ替える動きにも切り替えられます）。間隔か基準点（中心・左上など）を保って動かします（横・縦・格子状の並びに対応）。選択が2つだけのときは、ドラッグ＆ドロップしなくても、入れ替えた状態でダイアログボックスが開きます。
[en]
Draws the shapes, relative positions and stacking order of the selected objects as a schematic in a dialog. Drop a shape onto another to swap just those two actual objects, or switch to reordering the whole row, column or grid, or to swapping only the text or the appearance. Objects move keeping either the gaps or a reference point (center, top left, etc.). With just two objects selected, the dialog opens with them already swapped, so no dragging is needed.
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
    "Version": "1.13.4",
    "Name": "模式図のドラッグ＆ドロップでオブジェクトを入れ替え",
    "X-com.swwwitch-Script-Name": "SwapObjectsByDragging",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SwapObjectsByDragging.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SwapObjectsByDragging.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/nb8f874af2c0e",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/SwapObjectsByDragging.jsx"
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


    var DRAG_THRESHOLD = 3;        /* これより動かしたらドラッグとみなす（px） / movement that starts a drag */
    var DEFAULT_DROP_MODE = "swap"; /* ドロップしたときの動きの初期値（2回目からは前回の設定）："swap"＝2つだけ入れ替え、"reorder"＝並び順を変える、"text"＝文字列だけ入れ替え、"look"＝見た目だけ入れ替え、"clip"＝クリップグループの中身だけ入れ替え / drop behavior on the first run: "swap" exchanges just two, "reorder" changes the order, "text" exchanges only the text, "look" only the appearance, "clip" only the contents of clip groups */
    var DEFAULT_FITS_FRAME = false; /* ［大きさを合わせる］の初期値（2回目からは前回の設定） / initial state of Fit to the Other's Size */
    var DEFAULT_SWAPS_DEPTH = false; /* ［重なり順も入れ替え］の初期値（2回目からは前回の設定） / initial state of Swap Stacking Order Too */

    /* ドラッグしているオブジェクトを囲む、アートボード上の枠 / Frame drawn around the object being dragged */
    var TARGET_FRAME_RGB = [255, 0, 0];         /* RGB ドキュメントの線の色 / stroke color in RGB documents */
    var TARGET_FRAME_CMYK = [0, 100, 100, 0];   /* CMYK ドキュメントの線の色 / stroke color in CMYK documents */
    var TARGET_FRAME_STROKE_WIDTH = 10;         /* 線幅（pt） / stroke width (pt) */
    var TARGET_FRAME_OPACITY = 50;              /* 不透明度（%） / opacity (%) */
    /* ［自動グループ化］でまとめた行・列を囲む、アートボード上の枠（K60） / Frames around the rows or columns on the artboard (K60) */
    var LINE_FRAME_RGB = [102, 102, 102];       /* RGB ドキュメントの線の色 / stroke color in RGB documents */
    var LINE_FRAME_CMYK = [0, 0, 0, 60];        /* CMYK ドキュメントの線の色 / stroke color in CMYK documents */
    var LINE_FRAME_STROKE_WIDTH = 6;            /* 線幅（pt） / stroke width (pt) */
    var LINE_FRAME_OPACITY = 30;                /* 不透明度（%） / opacity (%) */

    var DEFAULT_HIDES_EDGES = true;             /* 実行中に選択の境界線を隠すかの初期値（［設定］で変更。2回目からは前回の設定） / whether selection edges are hidden on the first run; change it in Settings */
    var DEFAULT_HIDES_BOUNDING_BOX = true;      /* 実行中にバウンディングボックスを隠すかの初期値（［設定］で変更。2回目からは前回の設定） / whether the bounding box is hidden on the first run; change it in Settings */
    var DEFAULT_SHOWS_FRAME = true;             /* 枠を付けるかの初期値（［設定］で変更。2回目からは前回の設定） / whether the frame is shown on the first run; change it in Settings */
    var DEFAULT_FRAME_HOLD_SECONDS = 0.6;       /* ドロップしたあと、枠が消えるまでの時間の初期値（秒。［設定］で変更） / seconds the frame stays after a drop on the first run; change it in Settings */
    var FRAME_FADE_INTERVAL = 40;               /* 薄くする間隔（ミリ秒） / milliseconds between fade steps */
    var FRAME_HOLD_SECONDS_MAX = 10;            /* 枠が消えるまでの時間の上限（秒）。待っている間は操作できない / upper limit; the dialog does not respond while waiting */
    var TEXT_BACKUP_LAYER_NAME = "SwapObjectsByDragging Backup"; /* 元のテキストの控えを置く、非表示の一時レイヤーの名前 / hidden temporary layer that keeps the original text */
    var TARGET_FRAME_LAYER_NAME = "SwapObjectsByDragging Preview"; /* 枠を描く一時レイヤーの名前 / temporary layer name */

    // =========================================
    // レイアウト / Layout
    // =========================================

    var CANVAS_SIZE = [360, 270];  /* 描画域（px） / canvas size */
    var PIN_MARK_SIZE = [16, 15];  /* 固定したものに付ける鍵の札の大きさ [幅, 高さ]（px） / size of the lock badge on pinned shapes */
    var LINE_FRAME_OUTSET = 5;     /* 行・列の枠を、中の図形から離す距離（px） / gap between a row or column and its frame */
    var DROP_FRAME_OUTSET = 3;     /* ドロップ先の枠を、図形から離す距離（px） / gap between the drop frame and the shape */
    var RADIO_COLUMN_SPACING = 8;  /* 縦に並べたラジオボタンの間隔（px） / gap between stacked radio buttons */
    var ORDER_BUTTON_WIDTH = 120;  /* ［並び順］パネルのボタンの幅（px） / width of the buttons in the Order panel */
    var REFERENCE_PANEL_MIN_WIDTH = 240; /* ［位置の基準］パネルの最小幅（px） / minimum width of the position reference panel */
    var CHECKBOX_NOTE_INDENT = 14; /* チェックボックスの補足の字下げ（px）。文の先頭にそろえる / indent of the note under a checkbox label */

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
        dialog: {
            title: { ja: "ドラッグ＆ドロップで入れ替え", en: "Swap by Dragging" },
            settings: { ja: "設定", en: "Settings" }
        },
        text: {
            frameHold: { ja: "ドロップしてから消えるまで", en: "Remove After Drop" },
            seconds: { ja: "秒", en: "sec" },
            visibleBoundsNote: { ja: "（線幅・効果を含む）", en: "(Including Strokes and Effects)" }
        },
        panel: {
            lineMode: { ja: "自動グループ化", en: "Auto Group" },
            dropMode: { ja: "ドロップしたとき", en: "On Drop" },
            positionReference: { ja: "位置の基準", en: "Position Reference" },
            options: { ja: "オプション", en: "Options" },
            order: { ja: "並び順", en: "Order" },
            redFrame: { ja: "赤い枠", en: "Red Frame" },
            selectionDisplay: { ja: "選択の表示", en: "Selection Display" }
        },
        radio: {
            lineNone: { ja: "なし", en: "None" },
            lineRow: { ja: "行（横方向）", en: "Rows (Horizontal)" },
            lineColumn: { ja: "列（縦方向）", en: "Columns (Vertical)" },
            swapTwo: { ja: "2つを入れ替え", en: "Swap Two" },
            reorder: { ja: "並び順を変更", en: "Reorder" },
            swapText: { ja: "文字列のみ", en: "Swap Text Only" },
            swapLook: { ja: "見た目のみ", en: "Swap Appearance Only" },
            swapClip: { ja: "クリップグループの中身のみ", en: "Swap Clipped Contents Only" },
            keepGaps: { ja: "間隔を保つ", en: "Keep Gaps" },
            useAnchor: { ja: "基準点を保つ", en: "Keep Reference Point" }
        },
        checkbox: {
            showFrame: { ja: "動かすオブジェクトに赤い枠を付ける", en: "Show a Red Frame on the Dragged Object" },
            hideEdges: { ja: "実行中は選択の境界線を隠す", en: "Hide Selection Edges While Running" },
            hideBoundingBox: { ja: "実行中はバウンディングボックスを隠す", en: "Hide Bounding Box While Running" },
            useVisibleBounds: { ja: "見た目のサイズを使う", en: "Use Visible Size" },
            fitFrame: { ja: "大きさを合わせる", en: "Fit to the Other's Size" },
            swapDepth: { ja: "重なり順も入れ替え", en: "Swap Stacking Order Too" }
        },
        tooltip: {
            shift: { ja: "1番目を末尾に移し、ほかを1つずつ前に繰り上げます。格子状の並びでは、左から右へ、次の行へ、の順です。option＋クリックで逆向き（末尾を1番目に移し、ほかを1つずつ後ろへ）になります。3つ以上のときに使えます。", en: "Moves the first object to the end and the others one place forward. A grid is ordered left to right, then row by row. Option-click to cycle the other way. Available for three or more objects." },
            reverse: { ja: "今の並び順をまとめて逆にします。", en: "Reverses the whole current order." },
            transpose: { ja: "行と列を入れ替えます（1行目が1列目になります）。左上の位置と、左右・上下それぞれの間隔を保ちます。格子状の並びで、固定した図形がないときに使えます。", en: "Exchanges rows and columns (the first row becomes the first column). Keeps the top left position and the horizontal and vertical gaps. Available for a grid with no pinned shapes." },
            lineNone: { ja: "オブジェクトを1つずつ動かします。（N）", en: "Moves the objects one by one. (N)" },
            lineRow: { ja: "行ごとにまとめて、行単位で上下に入れ替えます。アートボード上のオブジェクトは、グループ化しません。格子状の並びのときに選べます。（R）", en: "Treats each row as one group and moves whole rows up and down. The objects on the artboard are not actually grouped. Available for a grid. (R)" },
            lineColumn: { ja: "列ごとにまとめて、列単位で左右に入れ替えます。アートボード上のオブジェクトは、グループ化しません。格子状の並びのときに選べます。（C）", en: "Treats each column as one group and moves whole columns left and right. The objects on the artboard are not actually grouped. Available for a grid. (C)" },
            reorder: { ja: "図形をドラッグ＆ドロップすると、並び順を入れ替えます。", en: "Drag and drop a shape to reorder the objects." },
            swapTwo: { ja: "別の図形の上にドロップすると、2つだけを入れ替えます。", en: "Drop a shape onto another to swap just the two." },
            swapText: { ja: "別の図形の上にドロップすると、位置と書式はそのままで、文字列だけを入れ替えます。テキスト（またはテキストの数が同じグループ）どうしで使えます。一部の文字だけ書式が異なるテキストは、先頭の文字の書式にそろいます。", en: "Drop a shape onto another to swap only their text; positions and formatting stay. Works between text objects, or groups with the same number of text objects. Mixed formatting is unified to that of the first character." },
            swapLook: { ja: "別の図形の上にドロップすると、位置と文字列はそのままで、見た目（塗り・線・効果・不透明度など）だけを入れ替えます。パスどうし、テキストどうしで使えます。テキストでは、フォントと文字サイズはそのままです。一部の文字だけ色が異なるテキストは、先頭の文字の色にそろいます。", en: "Drop a shape onto another to swap only their appearance (fill, stroke, effects, opacity, etc.). Works between paths, or between text objects. Text keeps its font and size; mixed colors are unified to that of the first character." },
            swapClip: { ja: "別の図形の上にドロップすると、マスクの形と位置はそのままで、クリップグループの中身だけを入れ替えます。中身は、相手のマスクに余白が出ないように、縦横比を保ったまま拡大・縮小します。クリップグループ（または、クリップグループの数が同じグループ）どうしで使えます。", en: "Drop a shape onto another to swap only the contents of their clip groups; the masks stay as they are. Contents are scaled proportionally so they still cover the other mask. Works between clip groups, or groups with the same number of clip groups." },
            fitFrame: { ja: "縦横比を保ったまま、入れ替える相手の大きさに収まるように拡大・縮小します。行・列の単位で動かすときと［転置］では、大きさは変わりません。線幅は、環境設定の［線幅と効果も拡大・縮小］に従います。", en: "Scales each object proportionally to fit within the size of the one it replaces. Sizes do not change when moving whole rows or columns, or with Transpose. Strokes follow the Scale Strokes & Effects preference." },
            swapDepth: { ja: "位置と一緒に、前面・背面の順番も入れ替えます。異なるレイヤーやグループにあるものどうしと、行・列の単位で動かすとき、［転置］では変わりません。", en: "Swaps the front-to-back order along with the positions. Nothing changes between different layers or groups, when moving whole rows or columns, or with Transpose." },
            canvas: { ja: "図形をドラッグ＆ドロップして入れ替えます。option＋クリックで、動かさないように固定（もう一度で解除）します。", en: "Drag and drop the shapes to swap them. Option-click a shape to pin it in place (again to release it)." },
            settings: { ja: "設定：赤い枠、選択の境界線、バウンディングボックスの表示を変えます。", en: "Settings: changes the red frame, the selection edges and the bounding box on the artboard." },
            hideEdges: { ja: "パスやアンカーポイントの表示を隠し、終了時に元に戻します。実行前から［境界線を隠す］にしている場合は、オフにしてください。", en: "Hides the paths and anchor points, and restores them at the end. Turn this off if Hide Edges is already on." },
            hideBoundingBox: { ja: "選択範囲を囲む枠とハンドルを隠し、終了時に元に戻します。実行前から隠している場合は、そのままにします。", en: "Hides the box and handles around the selection, and restores them at the end. Nothing changes if they are already hidden." },
            showFrame: { ja: "ドラッグしている間、アートボード上の対応するオブジェクトを赤い枠で囲みます。", en: "Marks the actual object on the artboard while you drag its shape." },
            frameHold: { ja: "0〜{max}秒。0にすると、ドロップしてすぐに消えます。消えるまでの間は、ダイアログボックスを操作できません。", en: "0 to {max} seconds. 0 removes the frame at once. The dialog does not respond until the frame is gone." },
            reset: { ja: "すべて最初の状態に戻します。設定は変わりません。1つだけ取り消すには ⌘Z、やり直すには ⇧⌘Z を押します（Z、shift＋Z でも同じ）。", en: "Puts everything back where it was. The settings stay as they are. To undo just the last step press Cmd+Z, or Cmd+Shift+Z to redo (Z and Shift+Z also work)." },
            keepGaps: { ja: "全体の両端の位置と、隣どうしの間隔を保って入れ替えます。格子状の並びでは選べません。", en: "Keeps the outer edges and the gaps between neighbors. Not available for a grid." },
            useAnchor: { ja: "それぞれの中心や左上などの位置を保って入れ替えます。大きさが異なると、間隔は変わります。", en: "Keeps each position measured at the center, top left, etc. Gaps change when sizes differ." },
            anchor: { ja: "保つ位置を選びます（中央の□は中心）。", en: "Choose which point to keep (the middle square is the center)." },
            useVisibleBounds: { ja: "オフのときは、線幅・効果を含まないパスのサイズで計算します。", en: "When off, path sizes without strokes and effects are used." }
        },
        button: {
            shift: { ja: "繰り上げ", en: "Cycle" },
            reverse: { ja: "逆順", en: "Reverse" },
            transpose: { ja: "転置", en: "Transpose" },
            reset: { ja: "リセット", en: "Reset" },
            ok: { ja: "OK", en: "OK" },
            cancel: { ja: "キャンセル", en: "Cancel" },
            close: { ja: "閉じる", en: "Close" }
        },
        alert: {
            noDocument: { ja: "ドキュメントを開いてください。", en: "Please open a document." },
            noSelection: { ja: "オブジェクトを選択してください。", en: "Please select objects." },
            nothingToDraw: { ja: "描画できるオブジェクトがありません。", en: "There is nothing to draw in the selection." },
            invalidSeconds: { ja: "消えるまでの時間は、0〜{max}の数値で入力してください。", en: "Enter a number from 0 to {max} for the time." }
        }
    };

    // =========================================
    // 選択の読み取り / Reading the selection
    // =========================================

    // 選択の収集と境界（再利用パーツ） / Selection items and bounds (reusable)

    /* 座標を同じと見なす許容値（pt） / Tolerance for treating coordinates as equal, in points */
    var SELECTION_ITEMS_TOLERANCE = 0.001;

    /**
     * 選択やコレクションを、オブジェクトの配列にそろえる
     * TextRange・PathItem は length を持つので、typename で1個か集まりかを見分ける
     * @param {*} source - doc.selection、配列、DOM のコレクション、または単独のオブジェクト
     * @returns {Array} オブジェクトの配列（空なら []）
     */
    function normalizeSelectionItems(source) {
        var items = [];
        if (!source) return items;
        var typeName = "";
        try { typeName = source.typename || ""; } catch (e) { /* 読めない種類 / unreadable kind */ }
        /* 単数形の typename は1個（PageItems などのコレクションは s で終わる）
           A singular typename is one object (collections such as PageItems end in s) */
        if (typeName && !/s$/.test(typeName)) return [source];
        if (typeof source.length !== "number") return items;
        for (var i = 0; i < source.length; i++) items.push(source[i]);
        return items;
    }

    /**
     * 文字カーソルの選択（TextRange）を、それを含むテキストフレームに読み替える
     * @param {TextRange} textRange - 文字の範囲
     * @returns {TextFrame|null} テキストフレーム（たどれなければ null）
     */
    function resolveTextRangeFrame(textRange) {
        var current = textRange;
        /* parent をたどる（深さは念のため制限） / Walk up the parents, with a safety limit */
        for (var depth = 0; depth < 10 && current; depth++) {
            try {
                if (current.typename === "TextFrame") return current;
                current = current.parent;
            } catch (e) {
                break;
            }
        }
        /* ストーリーの先頭フレームで代用する / Fall back to the first frame of the story */
        try {
            var storyFrames = textRange.story.textFrames;
            if (storyFrames.length > 0) return storyFrames[0];
        } catch (e2) { /* ストーリーを持たない / no story */ }
        return null;
    }

    /**
     * 選択から条件に合うオブジェクトを集める（グループ・レイヤーを再帰でたどり、重複は除く）
     * 条件に合ったオブジェクトの中へは進まない
     * @param {*} source - doc.selection、配列、コレクション、または単独のオブジェクト
     * @param {Object} [options] - 収集の設定
     * @param {function(PageItem): boolean} [options.accept] - 集める条件（既定はグループ・レイヤー以外すべて）
     * @param {boolean} [options.enterGroups] - グループの中をたどる（既定 true）
     * @param {boolean} [options.enterClipGroups] - クリップグループの中をたどる（既定は enterGroups と同じ）
     * @param {boolean} [options.enterCompoundPaths] - 複合パスの中のパスをたどる（既定 false）
     * @param {boolean} [options.textRangeToFrame] - 文字の選択をテキストフレームに読み替える（既定 true）
     * @param {boolean} [options.skipLocked] - ロックされたものを中ごと外す（既定 false）
     * @param {boolean} [options.skipHidden] - 非表示のものを中ごと外す（既定 false）
     * @param {boolean} [options.skipClipMasks] - クリッピングマスクを外す（既定 false）
     * @param {boolean} [options.skipGuides] - ガイドを外す（既定 false）
     * @param {boolean} [options.unique] - 同じ参照を1回だけにする（既定 true。数千件で遅ければ false）
     * @returns {Array} 集めたオブジェクト（前面→背面の順）
     */
    function collectSelectionItems(source, options) {
        var opts = options || {};
        var enterGroups = (opts.enterGroups !== false);
        var enterClipGroups = (opts.enterClipGroups === undefined) ? enterGroups : (opts.enterClipGroups === true);
        var accept = opts.accept || function (item) {
            return item.typename !== "GroupItem" && item.typename !== "Layer";
        };
        var collected = [];

        /**
         * 集めた配列に加える（unique のときは同じ参照を足さない）
         * @param {PageItem} item - 加えるオブジェクト
         * @returns {void}
         */
        function pushItem(item) {
            if (opts.unique !== false) {
                for (var k = 0; k < collected.length; k++) {
                    if (collected[k] === item) return;
                }
            }
            collected.push(item);
        }

        /**
         * 設定に従って外すオブジェクトか判定する
         * @param {PageItem} item - 判定するオブジェクト
         * @returns {boolean} 外すなら true
         */
        function isSkipped(item) {
            try {
                if (item.typename === "Layer") {
                    if (opts.skipLocked && item.locked) return true;
                    if (opts.skipHidden && !item.visible) return true;
                    return false;
                }
                if (opts.skipLocked && item.locked) return true;
                if (opts.skipHidden && item.hidden) return true;
                if (opts.skipGuides && item.guides === true) return true;
                if (opts.skipClipMasks && isClipMaskItem(item)) return true;
            } catch (e) {
                /* 読めないプロパティは「外さない」に倒す / Unreadable properties do not exclude */
            }
            return false;
        }

        /**
         * 1件をたどって集める
         * @param {PageItem} item - 対象のオブジェクト
         * @returns {void}
         */
        function visit(item) {
            if (!item) return;
            var typeName = "";
            try { typeName = item.typename; } catch (e) { return; }

            if (typeName === "TextRange" || typeName === "InsertionPoint") {
                if (opts.textRangeToFrame === false) {
                    if (accept(item)) pushItem(item);
                    return;
                }
                visit(resolveTextRangeFrame(item));
                return;
            }
            if (isSkipped(item)) return;
            if (accept(item)) {
                pushItem(item);
                return;
            }

            var children = null;
            if (typeName === "GroupItem") {
                var isClipped = false;
                try { isClipped = (item.clipped === true); } catch (e2) { }
                if (isClipped ? enterClipGroups : enterGroups) children = item.pageItems;
            } else if (typeName === "CompoundPathItem") {
                if (opts.enterCompoundPaths) children = item.pathItems;
            } else if (typeName === "Layer") {
                /* 重なり順はサブレイヤーとページアイテムで別々なので、ページアイテム→サブレイヤーの順にする
                   Page items and sublayers stack separately; visit page items first, then sublayers */
                walk(item.pageItems);
                walk(item.layers);
                return;
            }
            if (children) walk(children);
        }

        /**
         * 集まりの各要素をたどる
         * @param {*} list - 配列またはコレクション
         * @returns {void}
         */
        function walk(list) {
            var listItems = normalizeSelectionItems(list);
            for (var i = 0; i < listItems.length; i++) visit(listItems[i]);
        }

        walk(source);
        return collected;
    }

    /**
     * テキストフレームの種類を "point" / "area" / "path" で返す
     * @param {TextFrame} textFrame - テキストフレーム
     * @returns {string} 種類のキー（判定できなければ ""）
     */
    function getTextFrameKindKey(textFrame) {
        try {
            if (textFrame.kind === TextType.POINTTEXT) return "point";
            if (textFrame.kind === TextType.AREATEXT) return "area";
            if (textFrame.kind === TextType.PATHTEXT) return "path";
        } catch (e) { /* kind を読めない / kind is unreadable */ }
        return "";
    }

    /**
     * 選択からテキストフレームを集める（グループの中・文字カーソルの選択を含む）
     * @param {*} source - doc.selection など
     * @param {Object} [options] - collectSelectionItems と同じ設定に加えて次を受ける
     * @param {string[]} [options.kinds] - 集める種類（"point" / "area" / "path"。既定はすべて）
     * @returns {TextFrame[]} テキストフレーム（前面→背面の順）
     */
    function collectSelectionTextFrames(source, options) {
        var opts = {};
        var sourceOptions = options || {};
        for (var key in sourceOptions) {
            if (sourceOptions.hasOwnProperty(key)) opts[key] = sourceOptions[key];
        }
        var kindFilter = null;
        if (opts.kinds && opts.kinds.length) {
            kindFilter = {};
            for (var i = 0; i < opts.kinds.length; i++) kindFilter[opts.kinds[i]] = true;
        }
        opts.accept = function (item) {
            if (item.typename !== "TextFrame") return false;
            return !kindFilter || kindFilter[getTextFrameKindKey(item)] === true;
        };
        /* 種類で外したテキストは中をたどらない（accept が false でも子は無い） / Text frames have no children to walk */
        return collectSelectionItems(source, opts);
    }

    /**
     * 選択からパスを集める（グループの中を含む）
     * @param {*} source - doc.selection など
     * @param {Object} [options] - collectSelectionItems と同じ設定に加えて次を受ける
     * @param {string} [options.compoundPaths] - 複合パスの扱い。"children"（中のパス、既定）/ "whole"（複合パスごと）/ "skip"（外す）
     * @returns {Array} PathItem（"whole" のときは CompoundPathItem も）の配列
     */
    function collectSelectionPathItems(source, options) {
        var opts = {};
        var sourceOptions = options || {};
        for (var key in sourceOptions) {
            if (sourceOptions.hasOwnProperty(key)) opts[key] = sourceOptions[key];
        }
        var compoundMode = opts.compoundPaths || "children";
        opts.enterCompoundPaths = (compoundMode === "children");
        opts.accept = function (item) {
            if (item.typename === "PathItem") return true;
            return compoundMode === "whole" && item.typename === "CompoundPathItem";
        };
        return collectSelectionItems(source, opts);
    }

    /**
     * クリッピングマスク（クリップグループの型）か判定する
     * パスは clipping、複合パスは中の先頭パスの clipping、テキストは clipping が無いので「クリップグループの先頭」で見る
     * @param {PageItem} item - 判定するオブジェクト
     * @returns {boolean} マスクなら true
     */
    function isClipMaskItem(item) {
        try {
            if (item.typename === "PathItem") return item.clipping === true;
            if (item.typename === "CompoundPathItem") {
                return item.pathItems.length > 0 && item.pathItems[0].clipping === true;
            }
            if (item.typename === "TextFrame") {
                var parentGroup = item.parent;
                return parentGroup.typename === "GroupItem" && parentGroup.clipped === true &&
                    parentGroup.pageItems.length > 0 && parentGroup.pageItems[0] === item;
            }
        } catch (e) { /* 読めない種類はマスクではない / unreadable kinds are not masks */ }
        return false;
    }

    /**
     * クリップグループの型（マスク）を返す
     * フラグで探し、見つからなければ先頭（pageItems[0]）を返す（型は常に最前面。テキストの型はフラグを持たない）
     * @param {GroupItem} groupItem - 対象のグループ
     * @returns {PageItem|null} マスク（クリップグループでなければ null）
     */
    function getClipMaskItem(groupItem) {
        try {
            if (!groupItem || groupItem.typename !== "GroupItem" || groupItem.clipped !== true) return null;
            var groupChildren = groupItem.pageItems;
            if (groupChildren.length === 0) return null;
            for (var i = 0; i < groupChildren.length; i++) {
                var childType = groupChildren[i].typename;
                if ((childType === "PathItem" || childType === "CompoundPathItem") && isClipMaskItem(groupChildren[i])) {
                    return groupChildren[i];
                }
            }
            return groupChildren[0];
        } catch (e) {
            return null;
        }
    }

    /**
     * グループの中（入れ子を含む）にクリップグループがあるか判定する
     * @param {GroupItem} groupItem - 対象のグループ
     * @returns {boolean} あれば true
     */
    function hasClippedDescendant(groupItem) {
        try {
            var groupChildren = groupItem.pageItems;
            for (var i = 0; i < groupChildren.length; i++) {
                if (groupChildren[i].typename !== "GroupItem") continue;
                if (groupChildren[i].clipped === true || hasClippedDescendant(groupChildren[i])) return true;
            }
        } catch (e) { /* 中を読めない / cannot read the children */ }
        return false;
    }

    /**
     * 環境設定の［プレビュー境界を使用］を読む
     * @returns {boolean} オンなら true（読めなければ false）
     */
    function readUsePreviewBoundsPreference() {
        try {
            return app.preferences.getBooleanPreference("includeStrokeInBounds");
        } catch (e) {
            return false;
        }
    }

    /**
     * 見た目どおりの境界を返す。クリップグループはマスクの境界、
     * 中にクリップグループを含むグループは子の境界を合わせたもの（隠れた部分を含めない）
     * @param {PageItem} item - 対象のオブジェクト
     * @param {boolean} [usePreviewBounds] - true で visibleBounds、false で geometricBounds（省略時は環境設定に従う）
     * @returns {number[]|null} [左, 上, 右, 下] の新しい配列（測れなければ null）
     */
    function getClipAwareBounds(item, usePreviewBounds) {
        var usePreview = (usePreviewBounds === undefined || usePreviewBounds === null) ?
            readUsePreviewBoundsPreference() : (usePreviewBounds === true);
        try {
            var measuredItem = item;
            if (item.typename === "GroupItem") {
                var maskItem = getClipMaskItem(item);
                if (maskItem) {
                    measuredItem = maskItem;
                } else if (hasClippedDescendant(item)) {
                    /* グループ自体の効果（影など）の広がりは含まれなくなる
                       This leaves out the reach of effects applied to the group itself (drop shadows etc.) */
                    var childBounds = getClipAwareUnionBounds(filterMeasurableChildren(item.pageItems), usePreview);
                    if (childBounds) return childBounds;
                }
            }
            var bounds = usePreview ? measuredItem.visibleBounds : measuredItem.geometricBounds;
            return [bounds[0], bounds[1], bounds[2], bounds[3]];
        } catch (e) {
            return null;
        }
    }

    /**
     * 境界の計算に入れる子だけを残す（非表示とガイドを外す）
     * @param {*} childList - 子のコレクション
     * @returns {Array} 残した子
     */
    function filterMeasurableChildren(childList) {
        var childItems = normalizeSelectionItems(childList);
        var measurable = [];
        for (var i = 0; i < childItems.length; i++) {
            try {
                if (childItems[i].hidden === true || childItems[i].guides === true) continue;
            } catch (e) { /* 読めなければ残す / keep when unreadable */ }
            measurable.push(childItems[i]);
        }
        return measurable;
    }

    /**
     * 複数のオブジェクトを囲む外接範囲を返す（クリップグループはマスクで測る）
     * @param {*} items - オブジェクトの配列・コレクション・選択
     * @param {boolean} [usePreviewBounds] - true で visibleBounds、false で geometricBounds（省略時は環境設定に従う）
     * @returns {number[]|null} [左, 上, 右, 下]（測れるものが無ければ null）
     */
    function getClipAwareUnionBounds(items, usePreviewBounds) {
        var usePreview = (usePreviewBounds === undefined || usePreviewBounds === null) ?
            readUsePreviewBoundsPreference() : (usePreviewBounds === true);
        var itemList = normalizeSelectionItems(items);
        var unionBounds = null;
        for (var i = 0; i < itemList.length; i++) {
            var itemBounds = getClipAwareBounds(itemList[i], usePreview);
            if (!itemBounds) continue;
            if (!unionBounds) {
                unionBounds = itemBounds;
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
     * 2つの座標を許容値つきで比べる
     * @param {number} valueA - 座標A（pt）
     * @param {number} valueB - 座標B（pt）
     * @param {number} [tolerance] - 許容値（pt、既定は SELECTION_ITEMS_TOLERANCE）
     * @returns {boolean} 差が許容値以下なら true
     */
    function isNearlySameCoordinate(valueA, valueB, tolerance) {
        var limit = (typeof tolerance === "number") ? tolerance : SELECTION_ITEMS_TOLERANCE;
        return Math.abs(valueA - valueB) <= limit;
    }

    /**
     * 2つの境界を許容値つきで比べる
     * @param {number[]} boundsA - [左, 上, 右, 下]
     * @param {number[]} boundsB - [左, 上, 右, 下]
     * @param {number} [tolerance] - 許容値（pt、既定は SELECTION_ITEMS_TOLERANCE）
     * @returns {boolean} 4辺とも許容値以内なら true
     */
    function areBoundsNearlyEqual(boundsA, boundsB, tolerance) {
        if (!boundsA || !boundsB) return false;
        for (var i = 0; i < 4; i++) {
            if (!isNearlySameCoordinate(boundsA[i], boundsB[i], tolerance)) return false;
        }
        return true;
    }

    // 選択の収集と境界（再利用パーツ）ここまで / End of the reusable selection items and bounds

    /**
     * 模式図のまとまりに、入れ替えに使う項目を足す
     * まとまり（unit）：collectSchematicUnits() の項目に加えて { box: 計算に使う境界（測れなければ null。下向きが正）, geometricBox / visibleBox: 線幅・効果を含まない／含む境界, offsetX / offsetY: 実物を動かした量 }
     * @param {PageItem[]} selectedItems - 選択（前面→背面の順）
     * @returns {Object[]} まとまりの配列（背面→前面の順）
     */
    function createSwapUnits(selectedItems) {
        var units = collectSchematicUnits(selectedItems);
        for (var i = 0; i < units.length; i++) {
            var unit = units[i];
            unit.geometricBox = getUnitBox(unit.item, false);
            unit.visibleBox = getUnitBox(unit.item, true) || unit.geometricBox;
            unit.box = unit.geometricBox;
            unit.offsetX = 0;
            unit.offsetY = 0;
            unit.movedX = 0; /* 実物を動かした量の合計 / total distance the actual object has moved */
            unit.movedY = 0;
            unit.fitScale = 1; /* 元の大きさに対する倍率 / scale from the original size */
            unit.frame = getOffsetBox(unit.geometricBox, 0, 0); /* 収める枠（offset を足すと今の位置） / the area it is fitted into */
            unit.homeCenter = unit.geometricBox ? getBoxCenter(unit.geometricBox) : null;
            unit.isPinned = false;
        }
        return units;
    }

    // =========================================
    // 描画 / Drawing
    // =========================================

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

    // 設定の保存（再利用パーツ） / Settings store (reusable)

    var SETTINGS_STORE_FOLDER_NAME = "illustrator-scripts"; /* Folder.userData の下に作るフォルダー / folder created under Folder.userData */
    var SETTINGS_STORE_MAX_DEPTH = 32;                                /* 入れ子の上限（循環参照よけ）/ nesting limit (guards against cycles) */

    /**
     * 設定の保存先を作る。寿命は "session"（Illustrator の終了まで）か "persistent"（ファイルに保存）
     * @param {string} storeName - 保存名（ふつうは SCRIPT_NAME）。ファイル名と $.global のキーに使う
     * @param {string} lifetime - "session" または "persistent"
     * @param {Object} [storeOptions] - { legacy: function () → 旧形式の保存値のオブジェクト|null }
     * @returns {{load: Function, save: Function, clear: Function}} 読み込み・保存・消去の関数
     */
    function createSettingsStore(storeName, lifetime, storeOptions) {
        var isPersistent = (lifetime === "persistent");
        var legacyReader = (storeOptions && typeof storeOptions.legacy === "function") ? storeOptions.legacy : null;
        var safeStoreName = String(storeName).replace(/[\\\/:*?"<>|]/g, "_");
        var sessionKey = "__" + safeStoreName + "_Settings";
        var settingsFile = isPersistent
            ? new File(Folder.userData + "/" + SETTINGS_STORE_FOLDER_NAME + "/" + safeStoreName + ".json")
            : null;

        /**
         * 保存してある文字列を返す
         * @returns {string|null} 保存文字列。1度も保存していなければ null
         */
        function readStoredText() {
            if (!isPersistent) {
                return (typeof $.global[sessionKey] === "string") ? $.global[sessionKey] : null;
            }
            return settingsStoreReadTextFile(settingsFile);
        }

        /**
         * 文字列を保存する
         * @param {string} storedText - 保存する文字列
         * @returns {boolean} 保存できたら true
         */
        function writeStoredText(storedText) {
            if (!isPersistent) {
                $.global[sessionKey] = storedText;
                return true;
            }
            return settingsStoreWriteTextFile(settingsFile, storedText);
        }

        /**
         * 保存値を読み込み、既定値と突き合わせて返す（型の合わない値・知らない項目は捨てる）
         * @param {Object} defaultSettings - 既定値
         * @returns {Object} 設定（毎回新しいオブジェクト）
         */
        function load(defaultSettings) {
            var savedSettings = null;
            try {
                var storedText = readStoredText();
                if (storedText !== null) {
                    savedSettings = settingsStoreParse(storedText);
                } else if (legacyReader) {
                    savedSettings = legacyReader();
                }
            } catch (e) {
                $.writeln("SettingsStore.load(" + storeName + "): " + e);
                savedSettings = null;
            }
            return settingsStoreMerge(defaultSettings, savedSettings);
        }

        /**
         * 設定を保存する
         * @param {Object} settingValues - 保存する値
         * @returns {boolean} 保存できたら true
         */
        function save(settingValues) {
            try {
                return writeStoredText(settingsStoreSerialize(settingValues, "", 0));
            } catch (e) {
                $.writeln("SettingsStore.save(" + storeName + "): " + e);
                return false;
            }
        }

        /**
         * 保存を消す。旧形式を読み継ぐストアでは空の保存を書き、旧設定が戻らないようにする
         * @returns {boolean} 消せたら true
         */
        function clear() {
            if (legacyReader) return writeStoredText("{}");
            if (!isPersistent) {
                try { delete $.global[sessionKey]; } catch (e) { $.global[sessionKey] = undefined; }
                return true;
            }
            try {
                return settingsFile.exists ? settingsFile.remove() : true;
            } catch (e) {
                $.writeln("SettingsStore.clear(" + storeName + "): " + e);
                return false;
            }
        }

        return { load: load, save: save, clear: clear };
    }

    /**
     * 旧形式の設定ファイルを読む（key=value の行 / toSource / JSON を自動判別。eval は使わない）
     * @param {File|string} legacyFileOrPath - 旧ファイルかそのパス
     * @returns {Object|null} 読み込んだ値（key=value は値がすべて文字列）。無い・読めないときは null
     */
    function readSettingsLegacyFile(legacyFileOrPath) {
        try {
            var legacyFile = (legacyFileOrPath instanceof File) ? legacyFileOrPath : new File(legacyFileOrPath);
            var legacyText = settingsStoreReadTextFile(legacyFile);
            return (legacyText === null) ? null : settingsStoreParseLegacyText(legacyText);
        } catch (e) {
            $.writeln("readSettingsLegacyFile: " + e);
            return null;
        }
    }

    /**
     * app.preferences に文字列で保存していた旧設定を読む（形式は readSettingsLegacyFile と同じく自動判別）
     * @param {string} preferenceKey - 環境設定のキー
     * @returns {Object|null} 読み込んだ値。無い・読めないときは null
     */
    function readSettingsLegacyPreference(preferenceKey) {
        try {
            var legacyText = app.preferences.getStringPreference(preferenceKey);
            if (!legacyText) return null;
            return settingsStoreParseLegacyText(String(legacyText));
        } catch (e) {
            $.writeln("readSettingsLegacyPreference: " + e);
            return null;
        }
    }

    /**
     * テキストファイルを UTF-8 で読む
     * @param {File} textFile - 読むファイル
     * @returns {string|null} 中身。ファイルが無ければ null
     */
    function settingsStoreReadTextFile(textFile) {
        if (!textFile.exists) return null;
        textFile.encoding = "UTF-8";
        if (!textFile.open("r")) throw new Error("cannot open " + textFile.fsName);
        try {
            return textFile.read().replace(/^\uFEFF/, "");
        } finally {
            textFile.close();
        }
    }

    /**
     * テキストファイルを UTF-8 で書く（フォルダーが無ければ作る）
     * @param {File} textFile - 書くファイル
     * @param {string} fileText - 中身
     * @returns {boolean} 書けたら true
     */
    function settingsStoreWriteTextFile(textFile, fileText) {
        try {
            var parentFolder = textFile.parent;
            if (!parentFolder.exists && !parentFolder.create()) throw new Error("cannot create " + parentFolder.fsName);
            textFile.encoding = "UTF-8";
            textFile.lineFeed = "Unix";
            if (!textFile.open("w")) throw new Error("cannot open " + textFile.fsName);
            try {
                textFile.write(fileText);
            } finally {
                textFile.close();
            }
            return true;
        } catch (e) {
            $.writeln("SettingsStore write: " + e);
            return false;
        }
    }

    /**
     * 値が配列か
     * @param {*} checkedValue - 調べる値
     * @returns {boolean} 配列なら true
     */
    function settingsStoreIsArray(checkedValue) {
        return Object.prototype.toString.call(checkedValue) === "[object Array]";
    }

    /**
     * 値が素のオブジェクト（{ } で作ったもの）か
     * @param {*} checkedValue - 調べる値
     * @returns {boolean} 素のオブジェクトなら true
     */
    function settingsStoreIsPlainObject(checkedValue) {
        return checkedValue !== null && typeof checkedValue === "object"
            && Object.prototype.toString.call(checkedValue) === "[object Object]"
            && checkedValue.constructor === Object;
    }

    /**
     * 文字列を JSON の文字列リテラルにする（ASCII 以外は \uXXXX にして、文字コードの取り違えに強くする）
     * @param {string} sourceText - 文字列
     * @returns {string} 引用符つきの文字列
     */
    function settingsStoreQuote(sourceText) {
        var quotedText = "\"";
        for (var i = 0; i < sourceText.length; i++) {
            var charCode = sourceText.charCodeAt(i);
            var oneChar = sourceText.charAt(i);
            if (oneChar === "\"" || oneChar === "\\") quotedText += "\\" + oneChar;
            else if (oneChar === "\n") quotedText += "\\n";
            else if (oneChar === "\r") quotedText += "\\r";
            else if (oneChar === "\t") quotedText += "\\t";
            else if (charCode < 0x20 || charCode > 0x7E) quotedText += "\\u" + ("0000" + charCode.toString(16)).slice(-4);
            else quotedText += oneChar;
        }
        return quotedText + "\"";
    }

    /**
     * 値を JSON の文字列にする（オブジェクトは1項目1行、中身が値だけの配列は1行）。
     * undefined・関数・DOM オブジェクトは項目ごと省き、配列の中では null にする。有限でない数値は null
     * @param {*} sourceValue - 値
     * @param {string} indentText - 今の字下げ
     * @param {number} depth - 入れ子の深さ
     * @returns {string|undefined} JSON の文字列。書けない値は undefined
     */
    function settingsStoreSerialize(sourceValue, indentText, depth) {
        if (depth > SETTINGS_STORE_MAX_DEPTH) throw new Error("settings are nested too deeply");
        if (sourceValue === null) return "null";
        var valueType = typeof sourceValue;
        if (valueType === "boolean") return sourceValue ? "true" : "false";
        if (valueType === "number") return isFinite(sourceValue) ? String(sourceValue) : "null";
        if (valueType === "string") return settingsStoreQuote(sourceValue);
        var innerIndent = indentText + "  ";
        var itemTexts = [];
        var i;
        if (settingsStoreIsArray(sourceValue)) {
            var hasNested = false;
            for (i = 0; i < sourceValue.length; i++) {
                var itemText = settingsStoreSerialize(sourceValue[i], innerIndent, depth + 1);
                itemTexts.push(itemText === undefined ? "null" : itemText);
                if (sourceValue[i] !== null && typeof sourceValue[i] === "object") hasNested = true;
            }
            if (!itemTexts.length) return "[]";
            if (!hasNested) return "[" + itemTexts.join(", ") + "]";
            return "[\n" + innerIndent + itemTexts.join(",\n" + innerIndent) + "\n" + indentText + "]";
        }
        if (settingsStoreIsPlainObject(sourceValue)) {
            for (var key in sourceValue) {
                if (!sourceValue.hasOwnProperty(key)) continue;
                var memberText = settingsStoreSerialize(sourceValue[key], innerIndent, depth + 1);
                if (memberText !== undefined) itemTexts.push(settingsStoreQuote(key) + ": " + memberText);
            }
            if (!itemTexts.length) return "{}";
            return "{\n" + innerIndent + itemTexts.join(",\n" + innerIndent) + "\n" + indentText + "}";
        }
        return undefined; /* 関数・DOM オブジェクトなど / functions, DOM objects, etc. */
    }

    /**
     * JSON（と toSource の出力）を読む。eval は使わない。
     * キーの引用符なし・'…' の文字列・全体の ( ) ・末尾のカンマ・(void 0) も受け付ける
     * @param {string} sourceText - 読む文字列
     * @returns {*} 読み込んだ値
     */
    function settingsStoreParse(sourceText) {
        var readPos = 0;
        var textLength = sourceText.length;

        /**
         * 読み取り位置で失敗を知らせる
         * @param {string} reasonText - 理由
         * @returns {void}
         */
        function fail(reasonText) {
            throw new Error("settings parse error at " + readPos + ": " + reasonText);
        }

        /**
         * 空白を読み飛ばす
         * @returns {void}
         */
        function skipSpaces() {
            while (readPos < textLength && /\s/.test(sourceText.charAt(readPos))) readPos++;
        }

        /**
         * 識別子（英数字・_・$）を読む
         * @returns {string} 識別子。無ければ空文字
         */
        function readWord() {
            var startPos = readPos;
            while (readPos < textLength && /[\w$]/.test(sourceText.charAt(readPos))) readPos++;
            return sourceText.substring(startPos, readPos);
        }

        /**
         * 引用符で囲んだ文字列を読む（" と ' のどちらでも）
         * @returns {string} 文字列
         */
        function readString() {
            var quoteChar = sourceText.charAt(readPos++);
            var resultText = "";
            while (readPos < textLength) {
                var oneChar = sourceText.charAt(readPos++);
                if (oneChar === quoteChar) return resultText;
                if (oneChar !== "\\") { resultText += oneChar; continue; }
                var escapeChar = sourceText.charAt(readPos++);
                if (escapeChar === "n") resultText += "\n";
                else if (escapeChar === "r") resultText += "\r";
                else if (escapeChar === "t") resultText += "\t";
                else if (escapeChar === "b") resultText += "\b";
                else if (escapeChar === "f") resultText += "\f";
                else if (escapeChar === "v") resultText += "\v";
                else if (escapeChar === "0") resultText += "\0";
                else if (escapeChar === "u" || escapeChar === "x") {
                    var hexLength = (escapeChar === "u") ? 4 : 2;
                    var hexText = sourceText.substr(readPos, hexLength);
                    if (!new RegExp("^[0-9A-Fa-f]{" + hexLength + "}$").test(hexText)) fail("bad escape");
                    resultText += String.fromCharCode(parseInt(hexText, 16));
                    readPos += hexLength;
                } else resultText += escapeChar;
            }
            fail("unterminated string");
        }

        /**
         * 値を1つ読む
         * @param {number} depth - 入れ子の深さ
         * @returns {*} 値
         */
        function readValue(depth) {
            if (depth > SETTINGS_STORE_MAX_DEPTH) fail("nested too deeply");
            skipSpaces();
            var oneChar = sourceText.charAt(readPos);
            if (oneChar === "{") return readObject(depth);
            if (oneChar === "[") return readArray(depth);
            if (oneChar === "\"" || oneChar === "'") return readString();
            if (oneChar === "(") {
                readPos++;
                var innerValue = readValue(depth + 1);
                skipSpaces();
                if (sourceText.charAt(readPos) !== ")") fail("expected )");
                readPos++;
                return innerValue;
            }
            var numberMatch = /^-?(\d+\.?\d*|\.\d+)([eE][+\-]?\d+)?/.exec(sourceText.substring(readPos, readPos + 64));
            if (numberMatch) {
                readPos += numberMatch[0].length;
                return Number(numberMatch[0]);
            }
            var wordText = readWord();
            if (wordText === "true") return true;
            if (wordText === "false") return false;
            if (wordText === "null") return null;
            if (wordText === "NaN") return NaN;
            if (wordText === "Infinity") return Infinity;
            if (wordText === "void") { readValue(depth + 1); return undefined; } /* toSource の (void 0) */
            fail("unexpected " + (wordText || oneChar || "end of text"));
        }

        /**
         * 配列を読む
         * @param {number} depth - 入れ子の深さ
         * @returns {Array} 配列
         */
        function readArray(depth) {
            var resultArray = [];
            readPos++;
            skipSpaces();
            while (sourceText.charAt(readPos) !== "]") {
                resultArray.push(readValue(depth + 1));
                skipSpaces();
                if (sourceText.charAt(readPos) === ",") { readPos++; skipSpaces(); continue; }
                if (sourceText.charAt(readPos) !== "]") fail("expected , or ]");
            }
            readPos++;
            return resultArray;
        }

        /**
         * オブジェクトを読む（__proto__ のキーは捨てる）
         * @param {number} depth - 入れ子の深さ
         * @returns {Object} オブジェクト
         */
        function readObject(depth) {
            var resultObject = {};
            readPos++;
            skipSpaces();
            while (sourceText.charAt(readPos) !== "}") {
                var keyChar = sourceText.charAt(readPos);
                var memberKey = (keyChar === "\"" || keyChar === "'") ? readString() : readWord();
                if (memberKey === "") fail("expected a key");
                skipSpaces();
                if (sourceText.charAt(readPos) !== ":") fail("expected :");
                readPos++;
                var memberValue = readValue(depth + 1);
                if (memberKey !== "__proto__") resultObject[memberKey] = memberValue;
                skipSpaces();
                if (sourceText.charAt(readPos) === ",") { readPos++; skipSpaces(); continue; }
                if (sourceText.charAt(readPos) !== "}") fail("expected , or }");
            }
            readPos++;
            return resultObject;
        }

        var parsedValue = readValue(0);
        skipSpaces();
        if (readPos < textLength) fail("unexpected text after the value");
        return parsedValue;
    }

    /**
     * 旧形式の文字列を読む。{ [ ( で始まれば JSON / toSource、それ以外は key=value の行とみなす
     * @param {string} legacyText - 旧形式の文字列
     * @returns {Object|null} 読み込んだ値
     */
    function settingsStoreParseLegacyText(legacyText) {
        var trimmedText = legacyText.replace(/^\uFEFF/, "").replace(/^\s+|\s+$/g, "");
        if (trimmedText === "") return null;
        if (/^[\{\[\(]/.test(trimmedText)) return settingsStoreParse(trimmedText);
        var keyValues = {};
        var textLines = trimmedText.split(/\r\n|\r|\n/);
        for (var i = 0; i < textLines.length; i++) {
            var separatorIndex = textLines[i].indexOf("=");
            if (separatorIndex < 1) continue;
            var lineKey = textLines[i].substring(0, separatorIndex).replace(/^\s+|\s+$/g, "");
            if (lineKey !== "" && lineKey !== "__proto__") keyValues[lineKey] = textLines[i].substring(separatorIndex + 1);
        }
        return keyValues;
    }

    /**
     * 値を深くコピーする（素のデータだけ。関数・DOM オブジェクトは null）
     * @param {*} sourceValue - コピー元
     * @returns {*} コピー
     */
    function settingsStoreClone(sourceValue) {
        if (sourceValue === null || typeof sourceValue !== "object") {
            return (typeof sourceValue === "function" || sourceValue === undefined) ? null : sourceValue;
        }
        var i;
        if (settingsStoreIsArray(sourceValue)) {
            var arrayCopy = [];
            for (i = 0; i < sourceValue.length; i++) arrayCopy.push(settingsStoreClone(sourceValue[i]));
            return arrayCopy;
        }
        if (!settingsStoreIsPlainObject(sourceValue)) return null;
        var objectCopy = {};
        for (var key in sourceValue) {
            if (sourceValue.hasOwnProperty(key)) objectCopy[key] = settingsStoreClone(sourceValue[key]);
        }
        return objectCopy;
    }

    /**
     * 保存値を既定値と突き合わせる。型は既定値に合わせ、合わなければ既定値を使う。
     * 既定値が {} か null なら中身を問わず受け取り、配列は配列なら受け取る。既定値に無い項目は捨てる
     * @param {*} defaultValue - 既定値
     * @param {*} savedValue - 保存値
     * @returns {*} 突き合わせた値（新しいオブジェクト）
     */
    function settingsStoreMerge(defaultValue, savedValue) {
        if (defaultValue === null || defaultValue === undefined) {
            return (savedValue === undefined) ? null : settingsStoreClone(savedValue);
        }
        var defaultType = typeof defaultValue;
        var savedType = typeof savedValue;
        if (defaultType === "boolean") {
            if (savedType === "boolean") return savedValue;
            if (savedValue === 1 || savedValue === "1" || savedValue === "true") return true;
            if (savedValue === 0 || savedValue === "0" || savedValue === "false") return false;
            return defaultValue;
        }
        if (defaultType === "number") {
            if (savedType === "number" && isFinite(savedValue)) return savedValue;
            if (savedType === "string" && /\S/.test(savedValue)) {
                var parsedNumber = Number(savedValue);
                if (isFinite(parsedNumber)) return parsedNumber;
            }
            return defaultValue;
        }
        if (defaultType === "string") {
            if (savedType === "string") return savedValue;
            if (savedType === "number" && isFinite(savedValue)) return String(savedValue);
            if (savedType === "boolean") return String(savedValue);
            return defaultValue;
        }
        if (settingsStoreIsArray(defaultValue)) {
            return settingsStoreClone(settingsStoreIsArray(savedValue) ? savedValue : defaultValue);
        }
        if (defaultType === "object") {
            var savedIsObject = settingsStoreIsPlainObject(savedValue);
            var hasDefaultKeys = false;
            var mergedObject = {};
            for (var key in defaultValue) {
                if (!defaultValue.hasOwnProperty(key)) continue;
                hasDefaultKeys = true;
                mergedObject[key] = settingsStoreMerge(defaultValue[key], savedIsObject ? savedValue[key] : undefined);
            }
            /* 既定値が {} なら自由な入れ物として中身ごと受け取る / an empty default {} is a free-form map */
            if (!hasDefaultKeys && savedIsObject) return settingsStoreClone(savedValue);
            return mergedObject;
        }
        return defaultValue;
    }

    // 設定の保存（再利用パーツ）ここまで / End of the reusable settings store

    // 基準点ウィジェット（再利用パーツ） / Anchor widget (reusable)

    // -----------------------------------------
    // 基準点ウィジェットの寸法 / Anchor widget metrics
    // -----------------------------------------
    var ANCHOR_WIDGET_SIZE      = 66;   /* ウィジェット全体の一辺 / overall size of the widget */
    var ANCHOR_WIDGET_CELL_SIZE = 9;    /* □1個の一辺 / size of one square */
    var ANCHOR_WIDGET_CELL_GAP  = 7.5;  /* □どうしの間隔 / gap between squares */
    var ANCHOR_WIDGET_NONE      = -1;   /* 未選択のインデックス / index while nothing is selected */

    /* セルの名前（行優先：上 → 中 → 下、列：左 → 中 → 右）。Transformation の列挙名にそろえる
       Cell names in row-major order, matching the Transformation enumeration */
    var ANCHOR_WIDGET_NAMES = ["topLeft", "top", "topRight", "left", "center", "right", "bottomLeft", "bottom", "bottomRight"];

    /* 中央(4)を除く外周の□どうしをつなぐケイ線 / Rules joining the outer squares (the center stands alone) */
    var ANCHOR_WIDGET_CONNECTIONS = [[0, 1], [1, 2], [6, 7], [7, 8], [0, 3], [3, 6], [2, 5], [5, 8]];

    // -----------------------------------------
    // 基準点ウィジェットの配色 / Anchor widget colors
    // -----------------------------------------
    var ANCHOR_WIDGET_UI_DARK = isDarkUI();
    /* 枠線・ケイ線はグレー、選択セルの塗りはライトで濃いグレー・ダークで明るいグレー（既存スクリプトの配色を踏襲）。
       無効時は同じ色を半透明にして背景へ沈める（不透明の薄いグレーだとダークUIで逆に明るく浮くため）
       Gray rules; the selected fill is dark gray on light UI and light gray on dark UI (as in the existing scripts).
       Disabled colors are translucent versions so they sink into any background */
    var ANCHOR_WIDGET_LINE_COLOR     = ANCHOR_WIDGET_UI_DARK ? [0.7, 0.7, 0.7, 1]     : [0.42, 0.42, 0.42, 1];  /* 枠線・ケイ線 / rules */
    var ANCHOR_WIDGET_FILL_COLOR     = ANCHOR_WIDGET_UI_DARK ? [0.9, 0.9, 0.9, 1]     : [0.27, 0.27, 0.27, 1];  /* 選択セルの塗り / selected fill */
    var ANCHOR_WIDGET_DIM_LINE_COLOR = ANCHOR_WIDGET_UI_DARK ? [0.7, 0.7, 0.7, 0.4]   : [0.42, 0.42, 0.42, 0.4];  /* 無効時の枠線 / rules when disabled */
    var ANCHOR_WIDGET_DIM_FILL_COLOR = ANCHOR_WIDGET_UI_DARK ? [0.9, 0.9, 0.9, 0.3]   : [0.27, 0.27, 0.27, 0.3];  /* 無効時の塗り / fill when disabled */

    // -----------------------------------------
    // ウィジェットを作る・読み書きする（外から呼ぶ関数） / Public API
    // -----------------------------------------
    /**
     * 基準点（3×3）を選ぶウィジェットを追加する。クリックしたセルを選び、onChange を呼ぶ
     * @param {Group|Panel} parent - 追加先
     * @param {number|string} initialValue - 最初に選ぶセル（0〜8 か "topLeft" などの名前。allowNone なら -1 も可）
     * @param {Function} [onChange] - クリックで選んだときに呼ぶ関数（引数はセルのインデックスとウィジェット）
     * @param {Object} [widgetOptions] - allowNone（true で未選択 -1 を許す）/ disabledCells（選べないセルの配列）/ size（一辺。既定 66）
     * @returns {Button} ウィジェット（値は getAnchorWidgetIndex() / getAnchorWidgetName() で読む）
     */
    function addAnchorWidget(parent, initialValue, onChange, widgetOptions) {
        var anchorOptions = widgetOptions || {};
        var widgetSize = anchorOptions.size || ANCHOR_WIDGET_SIZE;
        var anchorWidget = parent.add("button", undefined, "");
        anchorWidget.minimumSize = [widgetSize, widgetSize];
        anchorWidget.preferredSize = [widgetSize, widgetSize];
        anchorWidget.maximumSize = [widgetSize, widgetSize];
        anchorWidget.isAnchorWidget = true; /* redrawAnchorWidgetsIn() の目印 / marker for redrawAnchorWidgetsIn() */
        anchorWidget.anchorAllowNone = !!anchorOptions.allowNone;
        anchorWidget.anchorDisabledCells = toAnchorCellFlags(anchorOptions.disabledCells);
        anchorWidget.anchorWidgetIndex = resolveAnchorWidgetIndex(initialValue, anchorWidget.anchorAllowNone);
        anchorWidget.onDraw = function () { drawAnchorWidget(anchorWidget); };
        anchorWidget.onClick = function () {}; /* セルの判定は mousedown で行う / hit-testing happens in mousedown */

        /* クリック座標（コントロール基準）を3分割してセルを判定する / split the control-relative click into thirds */
        anchorWidget.addEventListener("mousedown", function (event) {
            if (!isAnchorWidgetEnabledInTree(anchorWidget)) return;
            var cellIndex = getAnchorCellAt(event.clientX, event.clientY, anchorWidget.size[0], anchorWidget.size[1]);
            if (anchorWidget.anchorDisabledCells[cellIndex]) return;
            anchorWidget.anchorWidgetIndex = cellIndex;
            redrawAnchorWidget(anchorWidget);
            if (onChange) onChange(cellIndex, anchorWidget);
        });
        return anchorWidget;
    }

    /**
     * 選択中のセルのインデックスを返す
     * @param {Button} anchorWidget - addAnchorWidget() で作ったウィジェット
     * @returns {number} 0〜8（行優先）。未選択なら -1
     */
    function getAnchorWidgetIndex(anchorWidget) {
        return anchorWidget.anchorWidgetIndex;
    }

    /**
     * 選択中のセルの名前を返す
     * @param {Button} anchorWidget - addAnchorWidget() で作ったウィジェット
     * @returns {string} "topLeft" など。未選択なら ""
     */
    function getAnchorWidgetName(anchorWidget) {
        return ANCHOR_WIDGET_NAMES[anchorWidget.anchorWidgetIndex] || "";
    }

    /**
     * 選択するセルを変えて描き直す（onChange は呼ばない）
     * @param {Button} anchorWidget - addAnchorWidget() で作ったウィジェット
     * @param {number|string} anchorValue - 0〜8 か名前（allowNone なら -1 も可）
     * @returns {void}
     */
    function setAnchorWidgetValue(anchorWidget, anchorValue) {
        anchorWidget.anchorWidgetIndex = resolveAnchorWidgetIndex(anchorValue, anchorWidget.anchorAllowNone);
        redrawAnchorWidget(anchorWidget);
    }

    /**
     * ウィジェットの有効／無効を切り替えて描き直す（無効の間は薄く描き、クリックも無視する）
     * @param {Button} anchorWidget - addAnchorWidget() で作ったウィジェット
     * @param {boolean} isEnabled - 有効にするなら true
     * @returns {void}
     */
    function setAnchorWidgetEnabled(anchorWidget, isEnabled) {
        anchorWidget.enabled = isEnabled;
        redrawAnchorWidget(anchorWidget);
    }

    /**
     * 選べないセルを指定し直して描き直す（選択中のセルは変えない）
     * @param {Button} anchorWidget - addAnchorWidget() で作ったウィジェット
     * @param {number[]} disabledCells - 選べないセルのインデックス（空配列ですべて選べる）
     * @returns {void}
     */
    function setAnchorWidgetCellsDisabled(anchorWidget, disabledCells) {
        anchorWidget.anchorDisabledCells = toAnchorCellFlags(disabledCells);
        redrawAnchorWidget(anchorWidget);
    }

    /**
     * コンテナ以下にある基準点ウィジェットをすべて描き直す。パネルや行の enabled を切り替えたあとに呼ぶ
     * @param {Object} container - パネル・グループ・ウィンドウなど
     * @returns {void}
     */
    function redrawAnchorWidgetsIn(container) {
        if (container.isAnchorWidget) {
            redrawAnchorWidget(container);
            return;
        }
        if (!container.children) return;
        for (var i = 0; i < container.children.length; i++) {
            redrawAnchorWidgetsIn(container.children[i]);
        }
    }

    // -----------------------------------------
    // 値の変換 / Value helpers
    // -----------------------------------------
    /**
     * セルのインデックスか名前を 0〜8 のインデックスにする。解釈できない値は中央（4）
     * @param {number|string} anchorValue - 0〜8 / -1 / "topLeft" などの名前
     * @param {boolean} [allowNone] - true なら -1（未選択）をそのまま返す
     * @returns {number} 0〜8。allowNone で -1 を渡したときだけ -1
     */
    function resolveAnchorWidgetIndex(anchorValue, allowNone) {
        if (typeof anchorValue === "string") {
            for (var i = 0; i < ANCHOR_WIDGET_NAMES.length; i++) {
                if (ANCHOR_WIDGET_NAMES[i] === anchorValue) return i;
            }
            return 4;
        }
        if (anchorValue === ANCHOR_WIDGET_NONE && allowNone) return ANCHOR_WIDGET_NONE;
        if (typeof anchorValue === "number" && anchorValue >= 0 && anchorValue <= 8 && anchorValue === Math.floor(anchorValue)) {
            return anchorValue;
        }
        return 4;
    }

    /**
     * セルの位置を割合で返す（左・上が 0、中央が 0.5、右・下が 1）
     * @param {number|string} anchorValue - 0〜8 か名前
     * @returns {number[]} [横の割合, 縦の割合]
     */
    function getAnchorRatio(anchorValue) {
        var anchorIndex = resolveAnchorWidgetIndex(anchorValue);
        return [(anchorIndex % 3) / 2, Math.floor(anchorIndex / 3) / 2];
    }

    /**
     * 境界ボックス上の基準点の座標を返す（Illustrator の [左, 上, 右, 下] でも、y 下向きの座標でもそのまま使える）
     * @param {number[]} bounds - [左, 上, 右, 下]（geometricBounds・visibleBounds・artboardRect など）
     * @param {number|string} anchorValue - 0〜8 か名前
     * @returns {number[]} [x, y]
     */
    function getAnchorPointOnBounds(bounds, anchorValue) {
        var anchorRatio = getAnchorRatio(anchorValue);
        return [
            bounds[0] + (bounds[2] - bounds[0]) * anchorRatio[0],
            bounds[1] + (bounds[3] - bounds[1]) * anchorRatio[1]
        ];
    }

    /**
     * resize()・rotate()・transform() に渡す基準点を返す（Illustrator 専用）。
     * 基準は効果を含まない境界（geometricBounds）
     * @param {number|string} anchorValue - 0〜8 か名前
     * @returns {Transformation} Transformation.TOPLEFT など
     */
    function getAnchorTransformation(anchorValue) {
        var transformations = [
            Transformation.TOPLEFT, Transformation.TOP, Transformation.TOPRIGHT,
            Transformation.LEFT, Transformation.CENTER, Transformation.RIGHT,
            Transformation.BOTTOMLEFT, Transformation.BOTTOM, Transformation.BOTTOMRIGHT
        ];
        return transformations[resolveAnchorWidgetIndex(anchorValue)];
    }

    /**
     * symbols.add() に渡す登録点を返す（Illustrator 専用）
     * @param {number|string} anchorValue - 0〜8 か名前
     * @returns {SymbolRegistrationPoint} SymbolRegistrationPoint.SYMBOLTOPLEFTPOINT など
     */
    function getAnchorSymbolRegistrationPoint(anchorValue) {
        var registrationPoints = [
            SymbolRegistrationPoint.SYMBOLTOPLEFTPOINT, SymbolRegistrationPoint.SYMBOLTOPMIDDLEPOINT, SymbolRegistrationPoint.SYMBOLTOPRIGHTPOINT,
            SymbolRegistrationPoint.SYMBOLMIDDLELEFTPOINT, SymbolRegistrationPoint.SYMBOLCENTERPOINT, SymbolRegistrationPoint.SYMBOLMIDDLERIGHTPOINT,
            SymbolRegistrationPoint.SYMBOLBOTTOMLEFTPOINT, SymbolRegistrationPoint.SYMBOLBOTTOMMIDDLEPOINT, SymbolRegistrationPoint.SYMBOLBOTTOMRIGHTPOINT
        ];
        return registrationPoints[resolveAnchorWidgetIndex(anchorValue)];
    }

    /**
     * クリック位置からセルのインデックスを求める（ウィジェットを縦横3等分し、外にはみ出した座標は端のセルに寄せる）
     * @param {number} clickX - コントロール基準の x
     * @param {number} clickY - コントロール基準の y
     * @param {number} widgetWidth - ウィジェットの幅
     * @param {number} widgetHeight - ウィジェットの高さ
     * @returns {number} 0〜8
     */
    function getAnchorCellAt(clickX, clickY, widgetWidth, widgetHeight) {
        var column = Math.min(2, Math.max(0, Math.floor(clickX / (widgetWidth / 3))));
        var row = Math.min(2, Math.max(0, Math.floor(clickY / (widgetHeight / 3))));
        return row * 3 + column;
    }

    /**
     * セルのインデックスの配列を、9個の真偽値に直す
     * @param {number[]} [cellIndexes] - セルのインデックスの配列
     * @returns {boolean[]} 含まれるセルだけ true
     */
    function toAnchorCellFlags(cellIndexes) {
        var cellFlags = [false, false, false, false, false, false, false, false, false];
        if (!cellIndexes) return cellFlags;
        for (var i = 0; i < cellIndexes.length; i++) {
            if (cellIndexes[i] >= 0 && cellIndexes[i] <= 8) cellFlags[cellIndexes[i]] = true;
        }
        return cellFlags;
    }

    // -----------------------------------------
    // 描画 / Drawing
    // -----------------------------------------
    /**
     * ウィジェットを描く（外周の□をケイ線でつなぎ、中央は独立。選択セルだけ塗る）
     * @param {Button} anchorWidget - 描くウィジェット
     * @returns {void}
     */
    function drawAnchorWidget(anchorWidget) {
        var graphics = anchorWidget.graphics;
        var widgetWidth = anchorWidget.size[0];
        var widgetHeight = anchorWidget.size[1];
        var cellSize = ANCHOR_WIDGET_CELL_SIZE;
        var halfCell = cellSize / 2;
        /* 自作描画は自動でディムにならないので、親までたどって判定する / custom drawing is not dimmed automatically */
        var isEnabled = isAnchorWidgetEnabledInTree(anchorWidget);

        /* ボタンの地をコントロールの地色で塗り、パネルに溶け込ませる（backgroundColor が無い環境では例外）
           Paint the control's own background so the widget blends into the panel; throws where backgroundColor is missing */
        try {
            graphics.newPath();
            graphics.rectPath(0, 0, widgetWidth, widgetHeight);
            graphics.fillPath(graphics.backgroundColor);
        } catch (e) {}

        var cellStep = cellSize + ANCHOR_WIDGET_CELL_GAP;
        var gridSize = cellSize * 3 + ANCHOR_WIDGET_CELL_GAP * 2;
        var originX = Math.round((widgetWidth - gridSize) / 2);
        var originY = Math.round((widgetHeight - gridSize) / 2);
        var cellPositions = [];
        var i;
        for (i = 0; i < 9; i++) {
            cellPositions.push([originX + (i % 3) * cellStep, originY + Math.floor(i / 3) * cellStep]);
        }

        var linePen = graphics.newPen(graphics.PenType.SOLID_COLOR, isEnabled ? ANCHOR_WIDGET_LINE_COLOR : ANCHOR_WIDGET_DIM_LINE_COLOR, 1);
        for (i = 0; i < ANCHOR_WIDGET_CONNECTIONS.length; i++) {
            var cellA = cellPositions[ANCHOR_WIDGET_CONNECTIONS[i][0]];
            var cellB = cellPositions[ANCHOR_WIDGET_CONNECTIONS[i][1]];
            graphics.newPath();
            if (ANCHOR_WIDGET_CONNECTIONS[i][1] - ANCHOR_WIDGET_CONNECTIONS[i][0] === 1) {
                /* 横方向：右隣の□へ / horizontal: to the square on the right */
                graphics.moveTo(cellA[0] + cellSize, cellA[1] + halfCell);
                graphics.lineTo(cellB[0], cellB[1] + halfCell);
            } else {
                /* 縦方向：下の□へ / vertical: to the square below */
                graphics.moveTo(cellA[0] + halfCell, cellA[1] + cellSize);
                graphics.lineTo(cellB[0] + halfCell, cellB[1]);
            }
            graphics.strokePath(linePen);
        }

        for (i = 0; i < 9; i++) {
            var isCellEnabled = isEnabled && !anchorWidget.anchorDisabledCells[i];
            drawAnchorWidgetCell(graphics, cellPositions[i][0], cellPositions[i][1], i === anchorWidget.anchorWidgetIndex, isCellEnabled);
        }
    }

    /**
     * □を1つ描く（選択中だけ塗り、枠は塗りの上に重ねる）
     * @param {ScriptUIGraphics} graphics - 描画先
     * @param {number} cellX - 左端
     * @param {number} cellY - 上端
     * @param {boolean} isSelected - 選択中なら true
     * @param {boolean} isEnabled - 選べるセルなら true（false なら薄く描く）
     * @returns {void}
     */
    function drawAnchorWidgetCell(graphics, cellX, cellY, isSelected, isEnabled) {
        var cellSize = ANCHOR_WIDGET_CELL_SIZE;
        /* rectPath の前には毎回 newPath()（呼ばないとパスが累積して塗りが線画になる）
           Always call newPath() before rectPath(), or paths accumulate and fills turn into outlines */
        if (isSelected) {
            graphics.newPath();
            graphics.rectPath(cellX, cellY, cellSize, cellSize);
            graphics.fillPath(graphics.newBrush(graphics.BrushType.SOLID_COLOR, isEnabled ? ANCHOR_WIDGET_FILL_COLOR : ANCHOR_WIDGET_DIM_FILL_COLOR));
        }
        graphics.newPath();
        graphics.rectPath(cellX, cellY, cellSize, cellSize);
        graphics.strokePath(graphics.newPen(graphics.PenType.SOLID_COLOR, isEnabled ? ANCHOR_WIDGET_LINE_COLOR : ANCHOR_WIDGET_DIM_LINE_COLOR, 1));
    }

    /**
     * コントロールと、その親をたどってすべて有効かを返す（親の無効化は子の enabled に出ない）
     * @param {Object} control - 対象のコントロール
     * @returns {boolean} すべて有効なら true
     */
    function isAnchorWidgetEnabledInTree(control) {
        for (var node = control; node; node = node.parent) {
            if (node.enabled === false) return false;
        }
        return true;
    }

    /**
     * ウィジェットの onDraw を呼び直す。notify("onDraw") は環境によって例外や空振りになるため、隠して再表示して描き直させる
     * @param {Button} anchorWidget - 描き直すウィジェット
     * @returns {void}
     */
    function redrawAnchorWidget(anchorWidget) {
        anchorWidget.hide();
        anchorWidget.show();
    }

    // 基準点ウィジェット（再利用パーツ）ここまで / End of the reusable anchor widget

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

    // 模式図（再利用パーツ） / Schematic (reusable)

    var SCHEMATIC_CURVE_DIVISIONS = 12;       /* 曲線1区間を直線に分ける数 / line segments per curve */
    var SCHEMATIC_MAX_DETAILED_ITEMS = 500;   /* 形まで読むオブジェクトの上限（超えた分は外接矩形） / items drawn in detail; the rest become boxes */
    var SCHEMATIC_HIT_TOLERANCE = 3;          /* 細い線もつかめるよう、当たり判定に足す幅（px） / extra hit area for thin lines */
    var SCHEMATIC_PADDING = 20;               /* 描画域の内側の余白（px） / padding inside the canvas */
    var SCHEMATIC_BADGE_FONT_SIZE = 10;       /* 札の文字サイズ（px） / font size of the badges */
    var SCHEMATIC_BADGE_PADDING = [4, 1];     /* 札の余白 [左右, 上下]（px） / padding of the badges */
    var SCHEMATIC_GROUP_FRAME_OUTSET = 4;     /* グループの枠を、中の図形から離す距離（px） / gap between a group's shapes and its frame */
    var SCHEMATIC_GROUP_FRAME_DASH = [4, 3];  /* グループの枠の破線 [線分, 間隔]（px） / dash and gap of the group frame */
    var SCHEMATIC_TEXT_MAX_SIZE = 24;         /* 文字サイズの上限（px） / largest text size */
    var SCHEMATIC_TEXT_MIN_SIZE = 7;          /* これより小さくなる文字は描かない（px） / smaller text is not drawn */

    /* 部品（shape）は次の形。座標は、読み取ったときはドキュメントの pt（y は上向き）、fitSchematicToCanvas() のあとは描画域の px（y は下向き）
       { kind: "path" / "text" / "image" / "box", outlines: [{ points: [[x, y], …], closed }], filled, text }
       Shape record; document points (y up) when read, canvas pixels (y down) after fitSchematicToCanvas() */

    /**
     * オブジェクトを、背面→前面の順の「まとまり」（オブジェクト1つ分）にする。描くものが無いオブジェクトは外す
     * まとまり（unit）：{ item, itemIndex: items の番号, shapes: 部品, isGroup: クリップグループ以外のグループか, canvasBox: 描画域での範囲（最初は null） }
     * @param {PageItem[]} items - オブジェクト（選択と同じ、前面→背面の順）
     * @returns {Object[]} まとまりの配列
     */
    function collectSchematicUnits(items) {
        var units = [];
        var progress = { itemCount: 0 };
        for (var i = items.length - 1; i >= 0; i--) {
            var shapes = [];
            appendSchematicShapes(items[i], shapes, progress);
            if (shapes.length > 0) units.push({ item: items[i], itemIndex: i, shapes: shapes, isGroup: isPlainSchematicGroup(items[i]), canvasBox: null });
        }
        return units;
    }

    /**
     * クリップグループ以外のグループかを返す（クリップグループはマスクの形1つで描くので、枠を付けない）
     * @param {PageItem} item - 対象のオブジェクト
     * @returns {boolean} グループなら true
     */
    function isPlainSchematicGroup(item) {
        return item.typename === "GroupItem" && !getClipMaskItem(item);
    }

    /**
     * オブジェクト1つを部品にして加える（グループは中をたどり、クリップグループはマスクの形だけにする）
     * @param {PageItem} item - 対象のオブジェクト
     * @param {Object[]} shapes - 加える先
     * @param {{itemCount: number}} progress - 読んだ数
     * @returns {void}
     */
    function appendSchematicShapes(item, shapes, progress) {
        if (item.hidden === true || item.guides === true) return;
        progress.itemCount++;
        if (progress.itemCount > SCHEMATIC_MAX_DETAILED_ITEMS) {
            shapes.push(createSchematicBoxShape(item, "box"));
            return;
        }
        switch (item.typename) {
            case "GroupItem":
                var maskItem = getClipMaskItem(item);
                if (maskItem) {
                    appendSchematicShapes(maskItem, shapes, progress);
                    return;
                }
                for (var i = item.pageItems.length - 1; i >= 0; i--) appendSchematicShapes(item.pageItems[i], shapes, progress);
                return;
            case "PathItem":
                appendSchematicPath([item], shapes);
                return;
            case "CompoundPathItem":
                var childPaths = [];
                for (var j = 0; j < item.pathItems.length; j++) childPaths.push(item.pathItems[j]);
                appendSchematicPath(childPaths, shapes);
                return;
            case "TextFrame":
                var textShape = createSchematicBoxShape(item, "text");
                textShape.text = getSchematicTextLine(item.contents);
                shapes.push(textShape);
                return;
            case "PlacedItem":
            case "RasterItem":
                shapes.push(createSchematicBoxShape(item, "image"));
                return;
            default:
                shapes.push(createSchematicBoxShape(item, "box"));
        }
    }

    /**
     * パス（複合パスなら中のパスすべて）を1つの部品にして加える
     * @param {PathItem[]} pathItems - 対象のパス
     * @param {Object[]} shapes - 加える先
     * @returns {void}
     */
    function appendSchematicPath(pathItems, shapes) {
        var outlines = [];
        for (var i = 0; i < pathItems.length; i++) {
            var points = getSchematicPathPoints(pathItems[i]);
            if (points.length > 1) outlines.push({ points: points, closed: pathItems[i].closed });
        }
        if (outlines.length === 0) return;
        /* マスクは塗りが無くても面として見せる / masks are shown as areas even without a fill */
        shapes.push({ kind: "path", outlines: outlines, filled: pathItems[0].filled || pathItems[0].clipping, text: "" });
    }

    /**
     * 外接矩形の部品を作る
     * @param {PageItem} item - 対象のオブジェクト
     * @param {string} kind - "text" / "image" / "box"
     * @returns {Object} 模式図の部品
     */
    function createSchematicBoxShape(item, kind) {
        var bounds = item.geometricBounds; /* [左, 上, 右, 下] / [left, top, right, bottom] */
        var corners = [[bounds[0], bounds[1]], [bounds[2], bounds[1]], [bounds[2], bounds[3]], [bounds[0], bounds[3]]];
        return { kind: kind, outlines: [{ points: corners, closed: true }], filled: true, text: "" };
    }

    /**
     * 最初の空でない行を返す
     * @param {string} contents - テキストの内容
     * @returns {string} 1行分の文字列
     */
    function getSchematicTextLine(contents) {
        var lines = String(contents).split(/[\r\n\x03]/);
        for (var i = 0; i < lines.length; i++) {
            if (/\S/.test(lines[i])) return lines[i];
        }
        return "";
    }

    /**
     * パスを折れ線の点にする（ScriptUI には曲線を描く命令が無いため）
     * @param {PathItem} pathItem - 対象のパス
     * @returns {Array} [[x, y], …]（クローズパスでも始点は繰り返さない）
     */
    function getSchematicPathPoints(pathItem) {
        var nodes = [];
        var pathPoints = pathItem.pathPoints;
        for (var i = 0; i < pathPoints.length; i++) {
            nodes.push({ anchor: pathPoints[i].anchor, left: pathPoints[i].leftDirection, right: pathPoints[i].rightDirection });
        }
        var points = [];
        if (nodes.length === 0) return points;
        points.push(nodes[0].anchor);
        var segmentCount = pathItem.closed ? nodes.length : nodes.length - 1;
        for (var j = 0; j < segmentCount; j++) {
            var startNode = nodes[j];
            var endNode = nodes[(j + 1) % nodes.length];
            var isStraight = isSameSchematicPoint(startNode.anchor, startNode.right) && isSameSchematicPoint(endNode.anchor, endNode.left);
            var divisions = isStraight ? 1 : SCHEMATIC_CURVE_DIVISIONS;
            for (var k = 1; k <= divisions; k++) {
                /* 閉じる区間の終点は始点と同じなので加えない / skip the end that repeats the start */
                if (pathItem.closed && j === segmentCount - 1 && k === divisions) break;
                points.push(getSchematicCurvePoint(startNode.anchor, startNode.right, endNode.left, endNode.anchor, k / divisions));
            }
        }
        return points;
    }

    /**
     * 2点が同じ位置か
     * @param {number[]} pointA - [x, y]
     * @param {number[]} pointB - [x, y]
     * @returns {boolean} 同じなら true
     */
    function isSameSchematicPoint(pointA, pointB) {
        return isNearlySameCoordinate(pointA[0], pointB[0]) && isNearlySameCoordinate(pointA[1], pointB[1]);
    }

    /**
     * 3次ベジェ曲線の上の点を返す
     * @param {number[]} p0 - 始点
     * @param {number[]} p1 - 始点側のハンドル
     * @param {number[]} p2 - 終点側のハンドル
     * @param {number[]} p3 - 終点
     * @param {number} t - 0〜1
     * @returns {number[]} [x, y]
     */
    function getSchematicCurvePoint(p0, p1, p2, p3, t) {
        var u = 1 - t;
        var w0 = u * u * u, w1 = 3 * u * u * t, w2 = 3 * u * t * t, w3 = t * t * t;
        return [w0 * p0[0] + w1 * p1[0] + w2 * p2[0] + w3 * p3[0], w0 * p0[1] + w1 * p1[1] + w2 * p2[1] + w3 * p3[1]];
    }

    /**
     * 部品の座標を、縦横比を保って描画域の中央に収まる px に書き換える
     * @param {Object[]} shapes - 模式図の部品
     * @param {number[]} canvasSize - 描画域の [幅, 高さ]（px）
     * @param {boolean} [isOnCanvas] - 座標がすでに描画域の px（下向きが正）なら true
     * @returns {{scale: number, originX: number, originY: number}} 倍率（元の座標の1が何 px か）と、元の座標の 0 が来る位置（px）
     */
    function fitSchematicToCanvas(shapes, canvasSize, isOnCanvas) {
        var minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
        eachSchematicOutline(shapes, function (outline) {
            for (var i = 0; i < outline.points.length; i++) {
                minX = Math.min(minX, outline.points[i][0]);
                maxX = Math.max(maxX, outline.points[i][0]);
                minY = Math.min(minY, outline.points[i][1]);
                maxY = Math.max(maxY, outline.points[i][1]);
            }
        });
        /* 水平線・垂直線だけの選択で 0 で割らない / avoid dividing by zero for a single straight line */
        var scale = Math.min((canvasSize[0] - SCHEMATIC_PADDING * 2) / Math.max(maxX - minX, 0.001),
            (canvasSize[1] - SCHEMATIC_PADDING * 2) / Math.max(maxY - minY, 0.001));
        var directionY = isOnCanvas ? 1 : -1; /* ドキュメントの座標は上向きが正 / document coordinates point up */
        var centerX = (minX + maxX) / 2, centerY = (minY + maxY) / 2;
        eachSchematicOutline(shapes, function (outline) {
            for (var i = 0; i < outline.points.length; i++) {
                outline.points[i] = [
                    canvasSize[0] / 2 + (outline.points[i][0] - centerX) * scale,
                    canvasSize[1] / 2 + (outline.points[i][1] - centerY) * scale * directionY
                ];
            }
        });
        return { scale: scale, originX: canvasSize[0] / 2 - centerX * scale, originY: canvasSize[1] / 2 - centerY * scale * directionY };
    }

    /**
     * すべての部品の輪郭に処理をする
     * @param {Object[]} shapes - 模式図の部品
     * @param {function(Object): void} callback - 輪郭を受け取る関数
     * @returns {void}
     */
    function eachSchematicOutline(shapes, callback) {
        for (var i = 0; i < shapes.length; i++) {
            for (var j = 0; j < shapes[i].outlines.length; j++) callback(shapes[i].outlines[j]);
        }
    }

    /**
     * まとまりをすべて囲む、模式図での範囲を返す（グループは枠の分だけ広い）
     * @param {Object[]} shapes - 部品の配列（座標は描画域の px）
     * @param {boolean} isGroup - グループなら true
     * @returns {{left: number, top: number, right: number, bottom: number}} 範囲
     */
    function getSchematicCanvasBox(shapes, isGroup) {
        var canvasBox = { left: Infinity, top: Infinity, right: -Infinity, bottom: -Infinity };
        eachSchematicOutline(shapes, function (outline) {
            for (var i = 0; i < outline.points.length; i++) {
                canvasBox.left = Math.min(canvasBox.left, outline.points[i][0]);
                canvasBox.right = Math.max(canvasBox.right, outline.points[i][0]);
                canvasBox.top = Math.min(canvasBox.top, outline.points[i][1]);
                canvasBox.bottom = Math.max(canvasBox.bottom, outline.points[i][1]);
            }
        });
        var outset = isGroup ? SCHEMATIC_GROUP_FRAME_OUTSET : 0;
        return {
            left: canvasBox.left - outset, top: canvasBox.top - outset,
            right: canvasBox.right + outset, bottom: canvasBox.bottom + outset
        };
    }

    /**
     * 複数の輪郭を、穴が抜ける1本の多角形につなぐ。
     * 穴は向きを逆にし、始点どうしを往復の線（面積 0）で結ぶので、塗りの規則によらず抜ける
     * @param {Object[]} outlines - 輪郭
     * @returns {Array} [[x, y], …]
     */
    function joinSchematicOutlines(outlines) {
        if (outlines.length === 1) return outlines[0].points;
        var joined = [];
        var startPoint = outlines[0].points[0];
        for (var i = 0; i < outlines.length; i++) {
            var points = outlines[i].points;
            var depth = 0;
            for (var j = 0; j < outlines.length; j++) {
                if (j !== i && isPointInSchematicPolygon(points[0], outlines[j].points)) depth++;
            }
            /* 外側と穴を逆回りにそろえる / outer outlines and holes run in opposite directions */
            var isReversed = (getSchematicSignedArea(points) > 0) !== (depth % 2 === 0);
            for (var k = 0; k <= points.length; k++) {
                var pointIndex = k % points.length;
                joined.push(points[isReversed ? (points.length - pointIndex) % points.length : pointIndex]);
            }
            joined.push(startPoint);
        }
        return joined;
    }

    /**
     * 多角形の符号付き面積を返す（符号で回る向きがわかる）
     * @param {Array} points - [[x, y], …]
     * @returns {number} 面積
     */
    function getSchematicSignedArea(points) {
        var area = 0;
        for (var i = 0; i < points.length; i++) {
            var nextPoint = points[(i + 1) % points.length];
            area += points[i][0] * nextPoint[1] - nextPoint[0] * points[i][1];
        }
        return area / 2;
    }

    /**
     * 点が多角形の中にあるか
     * @param {number[]} point - [x, y]
     * @param {Array} polygon - [[x, y], …]
     * @returns {boolean} 中なら true
     */
    function isPointInSchematicPolygon(point, polygon) {
        var isInside = false;
        for (var i = 0, j = polygon.length - 1; i < polygon.length; j = i++) {
            var a = polygon[i], b = polygon[j];
            if ((a[1] > point[1]) !== (b[1] > point[1])) {
                var crossX = (b[0] - a[0]) * (point[1] - a[1]) / (b[1] - a[1]) + a[0];
                if (point[0] < crossX) isInside = !isInside;
            }
        }
        return isInside;
    }

    /**
     * 点が部品の外接矩形の中（SCHEMATIC_HIT_TOLERANCE の余裕つき）にあるか
     * @param {Object} shape - 模式図の部品（座標は px）
     * @param {number} x - 横の位置（px）
     * @param {number} y - 縦の位置（px）
     * @returns {boolean} 中なら true
     */
    function isPointNearSchematicShape(shape, x, y) {
        var minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
        eachSchematicOutline([shape], function (outline) {
            for (var i = 0; i < outline.points.length; i++) {
                minX = Math.min(minX, outline.points[i][0]);
                maxX = Math.max(maxX, outline.points[i][0]);
                minY = Math.min(minY, outline.points[i][1]);
                maxY = Math.max(maxY, outline.points[i][1]);
            }
        });
        return x >= minX - SCHEMATIC_HIT_TOLERANCE && x <= maxX + SCHEMATIC_HIT_TOLERANCE && y >= minY - SCHEMATIC_HIT_TOLERANCE && y <= maxY + SCHEMATIC_HIT_TOLERANCE;
    }

    /**
     * 明暗に合わせた配色を返す
     * @returns {Object} 名前 → RGBA
     */
    function getSchematicColors() {
        if (isDarkUI()) {
            return {
                background: [0.16, 0.16, 0.16, 1], frame: [0.4, 0.4, 0.4, 1], outline: [0.55, 0.75, 0.95, 1],
                groupFrame: [0.95, 0.65, 0.35, 1], groupFill: [0.27, 0.22, 0.17, 1],
                dragged: [1, 0.35, 0.35, 1],
                lineFrame: [0.7, 0.7, 0.7, 1], lineFill: [0.21, 0.21, 0.21, 1], /* 暗い地では K60 が沈むので明るくする / lighter than K60 so it shows on a dark background */
                dropFrame: [0.4, 0.85, 0.5, 1], dropFill: [0.17, 0.29, 0.2, 1],
                path: [0.22, 0.36, 0.5, 1], text: [0.28, 0.28, 0.28, 1], image: [0.33, 0.33, 0.33, 1], box: [0.33, 0.33, 0.33, 1]
            };
        }
        return {
            background: [1, 1, 1, 1], frame: [0.7, 0.7, 0.7, 1], outline: [0.15, 0.4, 0.65, 1],
            groupFrame: [0.85, 0.45, 0.1, 1], groupFill: [1, 0.95, 0.88, 1],
            dragged: [0.9, 0.1, 0.1, 1],
            lineFrame: [0.4, 0.4, 0.4, 1], lineFill: [0.96, 0.96, 0.96, 1], /* 行・列の枠は K60 / rows and columns are framed in K60 */
            dropFrame: [0.1, 0.6, 0.3, 1], dropFill: [0.87, 0.97, 0.89, 1],
            path: [0.78, 0.88, 0.97, 1], text: [0.95, 0.95, 0.95, 1], image: [0.88, 0.88, 0.88, 1], box: [0.88, 0.88, 0.88, 1]
        };
    }

    /**
     * 部品をずらした写しを返す
     * @param {Object} shape - 模式図の部品（座標は px）
     * @param {number} offsetX - 右へずらす量（px）
     * @param {number} offsetY - 下へずらす量（px）
     * @returns {Object} ずらした部品
     */
    function getOffsetSchematicShape(shape, offsetX, offsetY) {
        var outlines = [];
        for (var i = 0; i < shape.outlines.length; i++) {
            var points = [];
            for (var j = 0; j < shape.outlines[i].points.length; j++) {
                points.push([shape.outlines[i].points[j][0] + offsetX, shape.outlines[i].points[j][1] + offsetY]);
            }
            outlines.push({ points: points, closed: shape.outlines[i].closed });
        }
        return { kind: shape.kind, outlines: outlines, filled: shape.filled, text: shape.text };
    }

    /**
     * 点をつないだパスを今のパスにする
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Array} points - [[x, y], …]
     * @param {boolean} isClosed - 始点に戻すか
     * @returns {void}
     */
    function traceSchematicPoints(canvasGraphics, points, isClosed) {
        canvasGraphics.newPath();
        canvasGraphics.moveTo(points[0][0], points[0][1]);
        for (var i = 1; i < points.length; i++) canvasGraphics.lineTo(points[i][0], points[i][1]);
        if (isClosed) canvasGraphics.lineTo(points[0][0], points[0][1]);
    }

    /**
     * 部品1つを描く
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Object} shape - 模式図の部品（座標は px）
     * @param {Object} colors - getSchematicColors() の戻り値
     * @param {number} outlineWidth - 輪郭の太さ（px）
     * @param {number[]} outlineColor - 輪郭の色
     * @returns {void}
     */
    function drawSchematicShape(canvasGraphics, shape, colors, outlineWidth, outlineColor) {
        if (shape.filled) {
            traceSchematicPoints(canvasGraphics, joinSchematicOutlines(shape.outlines), true);
            canvasGraphics.fillPath(canvasGraphics.newBrush(canvasGraphics.BrushType.SOLID_COLOR, colors[shape.kind]));
        }
        var outlinePen = canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, outlineColor, outlineWidth);
        for (var i = 0; i < shape.outlines.length; i++) {
            traceSchematicPoints(canvasGraphics, shape.outlines[i].points, shape.outlines[i].closed);
            canvasGraphics.strokePath(outlinePen);
        }
        var corners = shape.outlines[0].points;
        if (shape.kind === "image") {
            /* 画像は対角線で示す / images are marked with diagonals */
            traceSchematicPoints(canvasGraphics, [corners[0], corners[2]], false);
            canvasGraphics.strokePath(outlinePen);
            traceSchematicPoints(canvasGraphics, [corners[1], corners[3]], false);
            canvasGraphics.strokePath(outlinePen);
        } else if (shape.kind === "text" && shape.text) {
            drawSchematicText(canvasGraphics, shape.text, corners, outlinePen);
        }
    }

    /**
     * 枠に収まる大きさで文字を描く（小さくなりすぎるときは描かない）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {string} text - 文字列
     * @param {Array} corners - 枠の角（左上・右上・右下・左下）
     * @param {ScriptUIPen} textPen - 文字の色
     * @returns {void}
     */
    function drawSchematicText(canvasGraphics, text, corners, textPen) {
        var boxWidth = corners[2][0] - corners[0][0], boxHeight = corners[2][1] - corners[0][1];
        var fontSize = Math.floor(Math.min(SCHEMATIC_TEXT_MAX_SIZE, boxHeight * 0.7));
        while (fontSize >= SCHEMATIC_TEXT_MIN_SIZE) {
            var textFont = getThumbnailFont(canvasGraphics, fontSize);
            var textSize = measureThumbnailText(canvasGraphics, text, textFont);
            if (textSize[0] <= boxWidth - 4 && textSize[1] <= boxHeight) {
                canvasGraphics.drawString(text, textPen, corners[0][0] + (boxWidth - textSize[0]) / 2,
                    corners[0][1] + (boxHeight - textSize[1]) / 2, textFont);
                return;
            }
            fontSize--;
        }
    }

    /**
     * グループの中の図形を、破線の枠で囲む
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Object} unit - まとまり
     * @param {number} shiftX - 右へずらす量（px）
     * @param {number} shiftY - 下へずらす量（px）
     * @param {Object} colors - getSchematicColors() の戻り値
     * @param {number} frameWidth - 枠の太さ（px）
     * @returns {void}
     */
    function drawSchematicGroupFrame(canvasGraphics, unit, shiftX, shiftY, colors, frameWidth) {
        var left = unit.canvasBox.left + shiftX, top = unit.canvasBox.top + shiftY;
        var right = unit.canvasBox.right + shiftX, bottom = unit.canvasBox.bottom + shiftY;
        var framePen = canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, colors.groupFrame, frameWidth);
        var dashStep = SCHEMATIC_GROUP_FRAME_DASH[0] + SCHEMATIC_GROUP_FRAME_DASH[1];
        /* ScriptUI に破線は無いので、短い線を並べる / ScriptUI has no dashed pen, so draw short segments */
        for (var x = left; x < right; x += dashStep) {
            var dashRight = Math.min(x + SCHEMATIC_GROUP_FRAME_DASH[0], right);
            traceSchematicPoints(canvasGraphics, [[x, top], [dashRight, top]], false);
            canvasGraphics.strokePath(framePen);
            traceSchematicPoints(canvasGraphics, [[x, bottom], [dashRight, bottom]], false);
            canvasGraphics.strokePath(framePen);
        }
        for (var y = top; y < bottom; y += dashStep) {
            var dashBottom = Math.min(y + SCHEMATIC_GROUP_FRAME_DASH[0], bottom);
            traceSchematicPoints(canvasGraphics, [[left, y], [left, dashBottom]], false);
            canvasGraphics.strokePath(framePen);
            traceSchematicPoints(canvasGraphics, [[right, y], [right, dashBottom]], false);
            canvasGraphics.strokePath(framePen);
        }
    }

    /**
     * まとまりの左上に、文字の札（番号など）を描く（札より小さい図形には描かない）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Object} unit - まとまり
     * @param {string} badgeText - 札の文字
     * @param {number} shiftX - 右へずらす量（px）
     * @param {number} shiftY - 下へずらす量（px）
     * @param {Object} colors - getSchematicColors() の戻り値
     * @returns {void}
     */
    function drawSchematicBadge(canvasGraphics, unit, badgeText, shiftX, shiftY, colors) {
        var badgeFont = getThumbnailFont(canvasGraphics, SCHEMATIC_BADGE_FONT_SIZE);
        var badgeTextSize = measureThumbnailText(canvasGraphics, badgeText, badgeFont);
        var badgeWidth = badgeTextSize[0] + SCHEMATIC_BADGE_PADDING[0] * 2, badgeHeight = badgeTextSize[1] + SCHEMATIC_BADGE_PADDING[1] * 2;
        if (unit.canvasBox.right - unit.canvasBox.left < badgeWidth && unit.canvasBox.bottom - unit.canvasBox.top < badgeHeight) return;
        var badgeLeft = unit.canvasBox.left + shiftX, badgeTop = unit.canvasBox.top + shiftY;
        fillThumbnailRect(canvasGraphics, badgeLeft, badgeTop, badgeWidth, badgeHeight, unit.isGroup ? colors.groupFrame : colors.outline);
        canvasGraphics.drawString(badgeText, canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, colors.background, 1),
            badgeLeft + SCHEMATIC_BADGE_PADDING[0], badgeTop + SCHEMATIC_BADGE_PADDING[1], badgeFont);
    }

    // 模式図（再利用パーツ）ここまで / End of the reusable schematic

    // =========================================
    // 並び順の入れ替え / Reordering
    // =========================================

    /* 並び（arrangement）：{ kind: "row" / "column" / "grid", units: 今の並び順のまとまり, initialUnits: 最初の並び順, defaultAnchor: 基準点の初期値（0〜8）, … }
       位置の基準は setPositionReference() が入れる：keepsGaps（間隔を保つか）、firstStart・gaps（先頭の位置と隣との間隔）、
       slots・ratioX・ratioY（並び順の置き場所と、その基準点）。1列だけが startKey・endKey を持つ。
       位置は pt で、横は右向き、縦は下向きを正とする
       fitsFrame（大きさを合わせるか）と view（模式図の倍率と原点）は、ダイアログが入れる
       Positions are in points; right and down are positive */

    var isRedrawPaused = false; /* まとめてやり直している間は描き直さない / no repaint while replaying several steps */

    /**
     * アートボードを描き直す（まとめてやり直している間は何もしない）
     * @returns {void}
     */
    function redrawArtwork() {
        if (!isRedrawPaused) app.redraw();
    }

    /**
     * 境界の中心を返す
     * @param {Object} box - 境界
     * @returns {number[]} [x, y]
     */
    function getBoxCenter(box) {
        return [(box.left + box.right) / 2, (box.top + box.bottom) / 2];
    }

    /**
     * 固定したまとまりか（行・列は、中に1つでも固定したものがあれば固定）
     * @param {Object} unit - まとまり
     * @returns {boolean} 固定しているなら true
     */
    function isUnitPinned(unit) {
        if (!unit.members) return unit.isPinned;
        for (var i = 0; i < unit.members.length; i++) {
            if (unit.members[i].isPinned) return true;
        }
        return false;
    }

    /**
     * 固定していないまとまりだけを、並び順に返す
     * @param {Object[]} units - まとまりの配列
     * @returns {Object[]} 固定していないもの
     */
    function getFreeUnits(units) {
        var freeUnits = [];
        for (var i = 0; i < units.length; i++) {
            if (!isUnitPinned(units[i])) freeUnits.push(units[i]);
        }
        return freeUnits;
    }

    /**
     * 固定したものはその場に残し、残りの場所に新しい順番で入れる
     * @param {Object[]} units - 今の並び順
     * @param {Object[]} freeUnits - 固定していないまとまりの、新しい並び順
     * @returns {Object[]} 新しい並び順
     */
    function placeFreeUnits(units, freeUnits) {
        var orderedUnits = [], nextIndex = 0;
        for (var i = 0; i < units.length; i++) orderedUnits.push(isUnitPinned(units[i]) ? units[i] : freeUnits[nextIndex++]);
        return orderedUnits;
    }

    /**
     * オブジェクトの境界を、下向きが正の座標で返す
     * @param {PageItem} item - 対象のオブジェクト
     * @param {boolean} usesVisibleBounds - 線幅・効果を含めるなら true
     * @returns {{left: number, top: number, right: number, bottom: number}|null} 境界（測れなければ null）
     */
    function getUnitBox(item, usesVisibleBounds) {
        var bounds = getClipAwareBounds(item, usesVisibleBounds);
        return bounds ? { left: bounds[0], top: -bounds[1], right: bounds[2], bottom: -bounds[3] } : null;
    }

    /**
     * まとまりの並びを調べて、横1列・縦1列・格子のどれかにする
     * @param {Object[]} units - まとまりの配列
     * @returns {Object|null} 並び（入れ替えられるものが2つ未満なら null）
     */
    function createArrangement(units) {
        var movableUnits = [];
        for (var i = 0; i < units.length; i++) {
            if (units[i].box) movableUnits.push(units[i]);
        }
        if (movableUnits.length < 2) return null;
        var rows = groupIntoLines(movableUnits, "top", "bottom");
        var columns = groupIntoLines(movableUnits, "left", "right");
        var hasOwnColumns = columns.length === movableUnits.length; /* 横に重ならない＝横1列 / nothing overlaps horizontally */
        var hasOwnRows = rows.length === movableUnits.length;       /* 縦に重ならない＝縦1列 / nothing overlaps vertically */
        if (hasOwnColumns && hasOwnRows) {
            /* 階段状は、広がりの大きいほうを向きとする / for a staircase, the wider spread decides */
            hasOwnRows = getCenterSpread(movableUnits, "top", "bottom") > getCenterSpread(movableUnits, "left", "right");
            hasOwnColumns = !hasOwnRows;
        }
        if (hasOwnColumns || rows.length === 1) return createLineArrangement("row", movableUnits, "left", "right");
        if (hasOwnRows || columns.length === 1) return createLineArrangement("column", movableUnits, "top", "bottom");
        return createGridArrangement(rows, columns);
    }

    /**
     * まとまりを、行（または列）に分ける。先頭のものと半分以上重なれば同じ行とみなす
     * @param {Object[]} units - まとまりの配列
     * @param {string} startKey - 行なら "top"、列なら "left"
     * @param {string} endKey - 行なら "bottom"、列なら "right"
     * @returns {Array} 行（まとまりの配列）の配列。上（左）から順
     */
    function groupIntoLines(units, startKey, endKey) {
        var lines = [];
        var sortedUnits = sortByCenter(units, startKey, endKey);
        for (var i = 0; i < sortedUnits.length; i++) {
            var box = sortedUnits[i].box;
            var lastLine = lines.length > 0 ? lines[lines.length - 1] : null;
            if (lastLine) {
                var firstBox = lastLine[0].box;
                var overlap = Math.min(box[endKey], firstBox[endKey]) - Math.max(box[startKey], firstBox[startKey]);
                if (overlap >= Math.min(box[endKey] - box[startKey], firstBox[endKey] - firstBox[startKey]) / 2) {
                    lastLine.push(sortedUnits[i]);
                    continue;
                }
            }
            lines.push([sortedUnits[i]]);
        }
        return lines;
    }

    /**
     * 中心の位置の順に並べた写しを返す
     * @param {Object[]} units - まとまりの配列
     * @param {string} startKey - "left" / "top"
     * @param {string} endKey - "right" / "bottom"
     * @returns {Object[]} 並べ替えた配列
     */
    function sortByCenter(units, startKey, endKey) {
        /* 比較関数つきの sort() は並びが狂うことがあるため、桁をそろえた文字列で並べる
           sort() with a comparator is unreliable in ExtendScript, so sort fixed-width string keys */
        var sortKeys = [], sortedUnits = [];
        for (var i = 0; i < units.length; i++) {
            var center = getBoxAnchor(units[i].box, startKey, endKey, 0.5);
            sortKeys.push((50000000 + center).toFixed(3) + "\u0001" + (1000000 + i));
        }
        sortKeys.sort();
        for (var j = 0; j < sortKeys.length; j++) sortedUnits.push(units[Number(sortKeys[j].split("\u0001")[1]) - 1000000]);
        return sortedUnits;
    }

    /**
     * 中心の位置の広がりを返す
     * @param {Object[]} units - まとまりの配列
     * @param {string} startKey - "left" / "top"
     * @param {string} endKey - "right" / "bottom"
     * @returns {number} 広がり（pt）
     */
    function getCenterSpread(units, startKey, endKey) {
        return getAnchorSpread(units, startKey, endKey, 0.5);
    }

    /**
     * 基準の位置（0＝左・上、0.5＝中心、1＝右・下）の広がりを返す
     * @param {Object[]} units - まとまりの配列
     * @param {string} startKey - "left" / "top"
     * @param {string} endKey - "right" / "bottom"
     * @param {number} ratio - 基準（0〜1）
     * @returns {number} 広がり（pt）
     */
    function getAnchorSpread(units, startKey, endKey, ratio) {
        var minAnchor = Infinity, maxAnchor = -Infinity;
        for (var i = 0; i < units.length; i++) {
            var anchor = getBoxAnchor(units[i].box, startKey, endKey, ratio);
            minAnchor = Math.min(minAnchor, anchor);
            maxAnchor = Math.max(maxAnchor, anchor);
        }
        return maxAnchor - minAnchor;
    }

    /**
     * 境界の中の、基準の位置を返す
     * @param {Object} box - 境界
     * @param {string} startKey - "left" / "top"
     * @param {string} endKey - "right" / "bottom"
     * @param {number} ratio - 基準（0〜1）
     * @returns {number} 位置（pt）
     */
    function getBoxAnchor(box, startKey, endKey, ratio) {
        return box[startKey] + (box[endKey] - box[startKey]) * ratio;
    }

    /**
     * 横1列・縦1列の並びを作る
     * @param {string} kind - "row" / "column"
     * @param {Object[]} units - まとまりの配列
     * @param {string} startKey - "left" / "top"
     * @param {string} endKey - "right" / "bottom"
     * @returns {Object} 並び
     */
    function createLineArrangement(kind, units, startKey, endKey) {
        var orderedUnits = sortByCenter(units, startKey, endKey);
        return { kind: kind, units: orderedUnits, initialUnits: orderedUnits, defaultAnchor: 4, startKey: startKey, endKey: endKey };
    }

    /**
     * 格子状の並びを作る。並び順は左上から右へ、行の終わりで次の行へ
     * @param {Array} rows - 行の配列
     * @param {Array} columns - 列の配列
     * @returns {Object} 並び
     */
    function createGridArrangement(rows, columns) {
        /* 最もそろっている基準を、基準点の初期値にする / start from the reference the objects are already aligned to */
        var ratioX = findAlignmentRatio(columns, "left", "right");
        var ratioY = findAlignmentRatio(rows, "top", "bottom");
        var orderedUnits = [];
        for (var i = 0; i < rows.length; i++) orderedUnits = orderedUnits.concat(sortByCenter(rows[i], "left", "right"));
        assignLineIndexes(rows, "rowIndex");
        assignLineIndexes(columns, "columnIndex");
        return { kind: "grid", units: orderedUnits, initialUnits: orderedUnits, defaultAnchor: ratioY * 6 + ratioX * 2 };
    }

    /**
     * 何行目（何列目）にあるかを、まとまりに持たせる
     * @param {Array} lines - 行（列）の配列
     * @param {string} indexKey - "rowIndex" / "columnIndex"
     * @returns {void}
     */
    function assignLineIndexes(lines, indexKey) {
        for (var i = 0; i < lines.length; i++) {
            for (var j = 0; j < lines[i].length; j++) lines[i][j][indexKey] = i;
        }
    }

    /**
     * 位置の基準を変え、最初の並びから置き場所を計算し直す（実物はまだ動かさない）
     * @param {Object} arrangement - 並び
     * @param {boolean} keepsGaps - 間隔を保つなら true（格子では使えない）、基準点を保つなら false
     * @param {number} anchorIndex - 基準点（0〜8）
     * @param {boolean} usesVisibleBounds - 線幅・効果を含むサイズで計算するなら true
     * @returns {void}
     */
    function setPositionReference(arrangement, keepsGaps, anchorIndex, usesVisibleBounds) {
        var initialUnits = arrangement.initialUnits;
        var anchorRatio = getAnchorRatio(anchorIndex);
        arrangement.keepsGaps = keepsGaps;
        arrangement.usesVisibleBounds = usesVisibleBounds;
        arrangement.ratioX = anchorRatio[0];
        arrangement.ratioY = anchorRatio[1];
        arrangement.slots = [];
        arrangement.gaps = [];
        for (var i = 0; i < initialUnits.length; i++) {
            var box = usesVisibleBounds ? initialUnits[i].visibleBox : initialUnits[i].geometricBox;
            initialUnits[i].box = box;
            arrangement.slots.push([getBoxAnchor(box, "left", "right", arrangement.ratioX), getBoxAnchor(box, "top", "bottom", arrangement.ratioY)]);
            if (keepsGaps && i > 0) arrangement.gaps.push(box[arrangement.startKey] - initialUnits[i - 1].box[arrangement.endKey]);
        }
        if (keepsGaps) arrangement.firstStart = initialUnits[0].box[arrangement.startKey];
    }

    /**
     * 行（列）の中で、いちばんそろっている基準を探す（同じくらいなら中心）
     * @param {Array} lines - 行（列）の配列
     * @param {string} startKey - "left" / "top"
     * @param {string} endKey - "right" / "bottom"
     * @returns {number} 0＝左・上、0.5＝中心、1＝右・下
     */
    function findAlignmentRatio(lines, startKey, endKey) {
        var ratios = [0.5, 0, 1];
        var bestRatio = 0.5, bestSpread = Infinity;
        for (var i = 0; i < ratios.length; i++) {
            var totalSpread = 0;
            for (var j = 0; j < lines.length; j++) totalSpread += getAnchorSpread(lines[j], startKey, endKey, ratios[i]);
            if (totalSpread < bestSpread - SELECTION_ITEMS_TOLERANCE) {
                bestSpread = totalSpread;
                bestRatio = ratios[i];
            }
        }
        return bestRatio;
    }

    /**
     * 行・列をまとめて動かすときは、並びの向きの移動量だけにする（個数の足りない行が横にずれないように）
     * @param {Object} arrangement - 並び
     * @param {number} distanceX - 右への移動量（pt）
     * @param {number} distanceY - 下への移動量（pt）
     * @returns {number[]} [x, y]
     */
    function limitToLineAxis(arrangement, distanceX, distanceY) {
        if (!arrangement.movesLines) return [distanceX, distanceY];
        return arrangement.kind === "row" ? [distanceX, 0] : [0, distanceY];
    }

    /**
     * 並び順を変えたときに、それぞれをどれだけ動かすかを返す
     * 間隔を保つなら先頭から順に詰め、基準点を保つなら最初の置き場所に順に入れる
     * @param {Object} arrangement - 並び
     * @param {Object[]} orderedUnits - 新しい並び順
     * @returns {Array} 最初の位置からの移動量 [x, y]（orderedUnits と同じ順、pt）
     */
    function getArrangedOffsets(arrangement, orderedUnits) {
        var offsets = [];
        var position = arrangement.firstStart;
        var hasPinned = getFreeUnits(orderedUnits).length < orderedUnits.length;
        for (var i = 0; i < orderedUnits.length; i++) {
            var box = orderedUnits[i].box;
            if (isUnitPinned(orderedUnits[i])) {
                offsets.push([orderedUnits[i].offsetX, orderedUnits[i].offsetY]);
                continue;
            }
            if (hasPinned && arrangement.keepsGaps) {
                /* 固定したものがあると順に詰められないので、今そこにあるものの中心に置く / pinned objects rule out packing, so use the center of the unit now in that place */
                var centerShift = getLineCenter(arrangement, arrangement.units[i]) - getBoxAnchor(box, arrangement.startKey, arrangement.endKey, 0.5);
                offsets.push(arrangement.kind === "row" ? [centerShift, orderedUnits[i].offsetY] : [orderedUnits[i].offsetX, centerShift]);
                continue;
            }
            if (!arrangement.keepsGaps) {
                offsets.push(limitToLineAxis(arrangement,
                    arrangement.slots[i][0] - getBoxAnchor(box, "left", "right", arrangement.ratioX),
                    arrangement.slots[i][1] - getBoxAnchor(box, "top", "bottom", arrangement.ratioY)));
                continue;
            }
            var distance = position - box[arrangement.startKey];
            offsets.push(arrangement.kind === "row" ? [distance, 0] : [0, distance]);
            position += box[arrangement.endKey] - box[arrangement.startKey];
            if (i < arrangement.gaps.length) position += arrangement.gaps[i];
        }
        return offsets;
    }

    /**
     * 1つをドラッグした位置に置いたときの並び順を返す
     * @param {Object} arrangement - 並び
     * @param {Object} draggedUnit - ドラッグしているまとまり
     * @param {number} distanceX - 右へ動かした距離（pt）
     * @param {number} distanceY - 下へ動かした距離（pt）
     * @returns {Object[]} 新しい並び順
     */
    function getDroppedOrder(arrangement, draggedUnit, distanceX, distanceY) {
        var otherUnits = [];
        var freeUnits = getFreeUnits(arrangement.units);
        for (var i = 0; i < freeUnits.length; i++) {
            if (freeUnits[i] !== draggedUnit) otherUnits.push(freeUnits[i]);
        }
        var insertIndex = arrangement.kind === "grid" ?
            findNearestSlotIndex(arrangement, draggedUnit, distanceX, distanceY) :
            findLineIndex(arrangement, otherUnits, draggedUnit, arrangement.kind === "row" ? distanceX : distanceY);
        otherUnits.splice(insertIndex, 0, draggedUnit);
        return placeFreeUnits(arrangement.units, otherUnits);
    }

    /**
     * 1列の並びで、差し込む位置を返す（ほかの図形の中心を越えたら入れ替わる）
     * @param {Object} arrangement - 並び
     * @param {Object[]} otherUnits - ドラッグしていないまとまり（並び順）
     * @param {Object} draggedUnit - ドラッグしているまとまり
     * @param {number} distance - 並びの向きに動かした距離（pt）
     * @returns {number} 差し込む位置
     */
    function findLineIndex(arrangement, otherUnits, draggedUnit, distance) {
        var insertIndex = 0;
        for (var i = 0; i < otherUnits.length; i++) {
            if (getLineCenter(arrangement, otherUnits[i]) < getLineCenter(arrangement, draggedUnit) + distance) insertIndex = i + 1;
        }
        return insertIndex;
    }

    /**
     * 1列の並びで、まとまりの今の中心の位置を返す
     * @param {Object} arrangement - 並び
     * @param {Object} unit - まとまり
     * @returns {number} 並びの向きの位置（pt）
     */
    function getLineCenter(arrangement, unit) {
        return getBoxAnchor(unit.box, arrangement.startKey, arrangement.endKey, 0.5) + (arrangement.kind === "row" ? unit.offsetX : unit.offsetY);
    }

    /**
     * 格子で、ドラッグした位置にいちばん近い置き場所を返す
     * @param {Object} arrangement - 並び
     * @param {Object} draggedUnit - ドラッグしているまとまり
     * @param {number} distanceX - 右へ動かした距離（pt）
     * @param {number} distanceY - 下へ動かした距離（pt）
     * @returns {number} 置き場所の番号（固定したものを除いて数える）
     */
    function findNearestSlotIndex(arrangement, draggedUnit, distanceX, distanceY) {
        var anchorX = getBoxAnchor(draggedUnit.box, "left", "right", arrangement.ratioX) + draggedUnit.offsetX + distanceX;
        var anchorY = getBoxAnchor(draggedUnit.box, "top", "bottom", arrangement.ratioY) + draggedUnit.offsetY + distanceY;
        var nearestIndex = 0, nearestDistance = Infinity, freeCount = 0;
        for (var i = 0; i < arrangement.slots.length; i++) {
            if (isUnitPinned(arrangement.units[i])) continue;
            /* 大きさを合わせるときは、枠の位置で比べる / when fitting sizes, compare with the frames */
            var frame = usesFrames(arrangement) ? getCurrentFrame(arrangement.units[i]) : null;
            var slotX = frame ? getBoxAnchor(frame, "left", "right", arrangement.ratioX) : arrangement.slots[i][0];
            var slotY = frame ? getBoxAnchor(frame, "top", "bottom", arrangement.ratioY) : arrangement.slots[i][1];
            var gapX = slotX - anchorX, gapY = slotY - anchorY;
            var squaredDistance = gapX * gapX + gapY * gapY;
            if (squaredDistance < nearestDistance) {
                nearestDistance = squaredDistance;
                nearestIndex = freeCount;
            }
            freeCount++;
        }
        return nearestIndex;
    }

    /**
     * 実物のオブジェクトを、新しい並び順の位置へ動かす（大きさを合わせるときは、拡大・縮小もする）
     * @param {Object} arrangement - 並び（units を書き換える）
     * @param {Object[]} orderedUnits - 新しい並び順
     * @returns {void}
     */
    function applyOrder(arrangement, orderedUnits) {
        var placements = getOrderPlacements(arrangement, orderedUnits);
        for (var i = 0; i < orderedUnits.length; i++) {
            var unit = orderedUnits[i], placement = placements[i];
            if (placement.frame) {
                if (!isNearlySameCoordinate(placement.ratio, 1, 0.000001)) {
                    resizeUnit(unit, unit.fitScale * placement.ratio);
                    remeasureUnit(unit, arrangement.view);
                }
                /* 線幅などの影響を受けないよう、測り直した大きさで置く / place it by the measured size */
                placement.offset = getOffsetInFrame(arrangement, unit, placement.frame, 1);
            }
            moveUnit(unit, placement.offset[0], placement.offset[1]);
            if (placement.frame) unit.frame = getOffsetBox(placement.frame, -unit.offsetX, -unit.offsetY);
        }
        arrangement.units = orderedUnits;
        redrawArtwork();
    }

    /* 大きさを合わせるときは、置き場所ごとに枠（最初にそこにあったものの大きさ）があり、まとまりは枠に収まる大きさで置く。
       まとまりは今の枠を frame に持ち、入れ替えると枠を交換する。倍率は元の大きさから決めるので、何度入れ替えても小さくならない
       When fitting sizes, every place has a frame (the size of what was there first) and units are scaled to fit it.
       A unit keeps its current frame; swapping exchanges frames. The scale is taken from the original size, so it never drifts */

    /**
     * 枠に合わせて大きさを変える並びか（行・列の単位では変えない）
     * @param {Object} arrangement - 並び
     * @returns {boolean} 変えるなら true
     */
    function usesFrames(arrangement) {
        return arrangement.fitsFrame === true && !arrangement.movesLines;
    }

    /**
     * まとまりの枠の、今の位置を返す
     * @param {Object} unit - まとまり
     * @returns {Object} 枠（pt）
     */
    function getCurrentFrame(unit) {
        return getOffsetBox(unit.frame, unit.offsetX, unit.offsetY);
    }

    /**
     * 新しい並び順にしたときの、それぞれの移動量と大きさの変化を返す
     * @param {Object} arrangement - 並び
     * @param {Object[]} orderedUnits - 新しい並び順
     * @returns {Array} { offset: 最初の位置からの移動量 [x, y], ratio: 今の大きさに対する倍率, frame: 収める枠（無ければ null） } の配列
     */
    function getOrderPlacements(arrangement, orderedUnits) {
        var placements = [], i;
        if (!usesFrames(arrangement)) {
            var offsets = getArrangedOffsets(arrangement, orderedUnits);
            for (i = 0; i < offsets.length; i++) placements.push({ offset: offsets[i], ratio: 1, frame: null });
            return placements;
        }
        for (i = 0; i < orderedUnits.length; i++) {
            var unit = orderedUnits[i];
            if (isUnitPinned(unit)) {
                placements.push({ offset: [unit.offsetX, unit.offsetY], ratio: 1, frame: null });
                continue;
            }
            var frame = getCurrentFrame(arrangement.units[i]);
            var ratio = getFitRatio(unit.geometricBox, frame);
            placements.push({ offset: getOffsetInFrame(arrangement, unit, frame, ratio), ratio: ratio, frame: frame });
        }
        return placements;
    }

    /**
     * 2つだけを入れ替えたときの、移動量と大きさの変化を返す
     * @param {Object} arrangement - 並び
     * @param {Object} unitA - まとまり
     * @param {Object} unitB - まとまり
     * @returns {Array} [unitA の結果, unitB の結果]（getOrderPlacements() と同じ形）
     */
    function getSwapPlacements(arrangement, unitA, unitB) {
        if (!usesFrames(arrangement)) {
            var offsets = getSwapOffsets(arrangement, unitA, unitB);
            return [{ offset: offsets[0], ratio: 1, frame: null }, { offset: offsets[1], ratio: 1, frame: null }];
        }
        var orderedUnits = getSwappedOrder(arrangement.units, unitA, unitB);
        var placements = getOrderPlacements(arrangement, orderedUnits);
        var swapPlacements = [];
        for (var i = 0; i < orderedUnits.length; i++) {
            if (orderedUnits[i] === unitA) swapPlacements[0] = placements[i];
            else if (orderedUnits[i] === unitB) swapPlacements[1] = placements[i];
        }
        return swapPlacements;
    }

    /**
     * 縦横比を保って枠に収めるための、今の大きさに対する倍率を返す
     * @param {Object} box - 今の境界
     * @param {Object} frame - 枠
     * @returns {number} 倍率（幅も高さも無くて決められなければ 1）
     */
    function getFitRatio(box, frame) {
        var ratio = Infinity;
        var sizes = [[box.right - box.left, frame.right - frame.left], [box.bottom - box.top, frame.bottom - frame.top]];
        for (var i = 0; i < sizes.length; i++) {
            /* 水平・垂直の線は、長さのある向きだけで決める / for straight lines, use only the direction that has length */
            if (sizes[i][0] > SELECTION_ITEMS_TOLERANCE && sizes[i][1] > SELECTION_ITEMS_TOLERANCE) ratio = Math.min(ratio, sizes[i][1] / sizes[i][0]);
        }
        return ratio === Infinity ? 1 : ratio;
    }

    /**
     * 枠の中に置くための移動量を返す。間隔を保つときは枠の中央、基準点を保つときはその点にそろえる
     * @param {Object} arrangement - 並び
     * @param {Object} unit - まとまり
     * @param {Object} frame - 枠
     * @param {number} ratio - 今の大きさに対する倍率
     * @returns {number[]} 最初の位置からの移動量 [x, y]（pt）
     */
    function getOffsetInFrame(arrangement, unit, frame, ratio) {
        var center = getBoxCenter(unit.geometricBox);
        var halfWidth = (unit.geometricBox.right - unit.geometricBox.left) * ratio / 2, halfHeight = (unit.geometricBox.bottom - unit.geometricBox.top) * ratio / 2;
        var resizedBox = { left: center[0] - halfWidth, top: center[1] - halfHeight, right: center[0] + halfWidth, bottom: center[1] + halfHeight };
        var ratioX = arrangement.keepsGaps ? 0.5 : arrangement.ratioX, ratioY = arrangement.keepsGaps ? 0.5 : arrangement.ratioY;
        return [
            getBoxAnchor(frame, "left", "right", ratioX) - getBoxAnchor(resizedBox, "left", "right", ratioX),
            getBoxAnchor(frame, "top", "bottom", ratioY) - getBoxAnchor(resizedBox, "top", "bottom", ratioY)
        ];
    }

    /**
     * 実物の大きさを変える。最初の中心（動かした分を足した位置）を固定点にするので、間に文字列が変わっても、倍率を戻せば元の位置に戻る
     * @param {Object} unit - まとまり
     * @param {number} scale - 元の大きさに対する倍率
     * @returns {void}
     */
    function resizeUnit(unit, scale) {
        var ratio = scale / unit.fitScale;
        if (isNearlySameCoordinate(ratio, 1, 0.000001)) return;
        var fixedX = unit.homeCenter[0] + unit.movedX, fixedY = unit.homeCenter[1] + unit.movedY;
        var oldCenter = getBoxCenter(getUnitBox(unit.item, false));
        var linePercent = app.preferences.getBooleanPreference("scaleLineWeight") ? ratio * 100 : 100;
        unit.item.resize(ratio * 100, ratio * 100, true, true, true, true, linePercent, Transformation.CENTER);
        var newCenter = getBoxCenter(getUnitBox(unit.item, false));
        unit.item.translate(fixedX + (oldCenter[0] - fixedX) * ratio - newCenter[0], newCenter[1] - (fixedY + (oldCenter[1] - fixedY) * ratio));
        unit.fitScale = scale;
    }

    /**
     * 2つの場所を入れ替えた並び順を返す
     * @param {Object[]} units - 今の並び順
     * @param {Object} unitA - まとまり
     * @param {Object} unitB - まとまり
     * @returns {Object[]} 新しい並び順（写し）
     */
    function getSwappedOrder(units, unitA, unitB) {
        var orderedUnits = units.slice(0);
        for (var i = 0; i < units.length; i++) {
            if (units[i] === unitA) orderedUnits[i] = unitB;
            else if (units[i] === unitB) orderedUnits[i] = unitA;
        }
        return orderedUnits;
    }

    /**
     * 実物のオブジェクトを、すべて最初の位置と並び順に戻す
     * @param {Object} arrangement - 並び
     * @returns {void}
     */
    function restoreUnits(arrangement) {
        for (var i = 0; i < arrangement.units.length; i++) moveUnit(arrangement.units[i], 0, 0);
        arrangement.units = arrangement.initialUnits;
        redrawArtwork();
    }

    /**
     * まとまり1つの実物を動かす（行・列は、中のものをすべて同じだけ動かす）
     * @param {Object} unit - まとまり
     * @param {number} offsetX - 最初の位置から右への移動量（pt）
     * @param {number} offsetY - 最初の位置から下への移動量（pt）
     * @returns {void}
     */
    function moveUnit(unit, offsetX, offsetY) {
        var distanceX = offsetX - unit.offsetX, distanceY = offsetY - unit.offsetY;
        if (isNearlySameCoordinate(distanceX, 0) && isNearlySameCoordinate(distanceY, 0)) return;
        if (unit.members) {
            for (var i = 0; i < unit.members.length; i++) {
                moveUnit(unit.members[i], unit.members[i].offsetX + distanceX, unit.members[i].offsetY + distanceY);
            }
        } else {
            unit.item.translate(distanceX, -distanceY);
            unit.movedX += distanceX;
            unit.movedY += distanceY;
        }
        unit.offsetX = offsetX;
        unit.offsetY = offsetY;
    }

    /* 行・列のまとまり：{ members: 中のまとまり, shapes・box など: 中のものを合わせたもの, isGroup: true（枠の中のアキもつかめる） }
       まとめ方を変えるたびに、今の位置を新しい出発点にする（元の位置までの距離は homeX・homeY に残す）
       A row or column is a unit with members. Changing the grouping makes the current positions the new starting point; homeX/homeY keep the way back */

    /**
     * 格子の並びを、行ごと・列ごとにまとめる切り替えを作る
     * @param {Object} arrangement - 格子の並び（まとめ方に合わせて書き換える）
     * @param {Object[]} units - 描画とドラッグに使うまとまりの配列（中身を入れ替える）
     * @param {Object[]} baseUnits - 1つずつのまとまり（背面→前面の順。重なり順が変わると、呼び出し側が並べ替える）
     * @param {{scale: number, originX: number, originY: number}} view - 模式図の倍率（px / pt）と原点（px）。転置で全体の形が変わったら書き換える
     * @returns {{getMode: Function, setMode: Function, transpose: Function, refresh: Function, restore: Function}} setMode("none" / "row" / "column")＝まとめ方を変える、transpose()＝行と列を入れ替える、refresh()＝中のものの大きさが変わったときに作り直す、restore()＝実物を最初の位置に戻す（まとめ方は保つ）。どれも、あとで setPositionReference() が必要
     */
    function createLineGrouping(arrangement, units, baseUnits, view) {
        var gridUnits = arrangement.initialUnits;
        var currentMode = "none";
        var knownGaps = { left: [], top: [] }; /* 転置で使わなくなった間隔も覚えておき、もう一度転置したら戻す / gaps kept so that transposing twice brings them back */
        var cells = []; /* 1つずつ動かすときの、置き場所ごとの [行, 列] / the row and column of each slot */
        var k;
        for (k = 0; k < baseUnits.length; k++) {
            baseUnits[k].homeX = 0;
            baseUnits[k].homeY = 0;
        }
        for (k = 0; k < gridUnits.length; k++) {
            gridUnits[k].initialCell = [gridUnits[k].rowIndex, gridUnits[k].columnIndex];
            cells.push(gridUnits[k].initialCell);
        }

        /* 今の並び順から、それぞれが何行目・何列目にあるかを決め直す / Update each unit's row and column from the current order */
        function readCells() {
            for (var i = 0; i < arrangement.units.length; i++) {
                var unit = arrangement.units[i];
                if (currentMode === "none") {
                    unit.rowIndex = cells[i][0];
                    unit.columnIndex = cells[i][1];
                    continue;
                }
                for (var j = 0; j < unit.members.length; j++) unit.members[j][currentMode + "Index"] = i;
            }
        }

        /* 今の位置を出発点にする / Make the current positions the starting point */
        function rebaseUnits() {
            for (var i = 0; i < baseUnits.length; i++) {
                var unit = baseUnits[i];
                if (unit.offsetX === 0 && unit.offsetY === 0) continue;
                for (var j = 0; j < unit.shapes.length; j++) {
                    unit.shapes[j] = getOffsetSchematicShape(unit.shapes[j], unit.offsetX * view.scale, unit.offsetY * view.scale);
                }
                unit.canvasBox = getOffsetBox(unit.canvasBox, unit.offsetX * view.scale, unit.offsetY * view.scale);
                unit.geometricBox = getOffsetBox(unit.geometricBox, unit.offsetX, unit.offsetY);
                unit.visibleBox = getOffsetBox(unit.visibleBox, unit.offsetX, unit.offsetY);
                unit.frame = getOffsetBox(unit.frame, unit.offsetX, unit.offsetY);
                unit.box = unit.geometricBox;
                unit.homeX -= unit.offsetX;
                unit.homeY -= unit.offsetY;
                unit.offsetX = 0;
                unit.offsetY = 0;
            }
        }

        /* 模式図の倍率と位置を、今の並びの形に合わせ直す（rebaseUnits のあとに呼ぶ） / Fit the schematic to the current layout; call after rebaseUnits */
        function refitView() {
            var allShapes = [];
            for (var i = 0; i < baseUnits.length; i++) allShapes = allShapes.concat(baseUnits[i].shapes);
            var refit = fitSchematicToCanvas(allShapes, CANVAS_SIZE, true);
            view.scale *= refit.scale;
            view.originX = view.originX * refit.scale + refit.originX;
            view.originY = view.originY * refit.scale + refit.originY;
            for (var j = 0; j < baseUnits.length; j++) baseUnits[j].canvasBox = getSchematicCanvasBox(baseUnits[j].shapes, baseUnits[j].isGroup);
        }

        /* 並びと描画用の配列を、まとめ方に合わせて作り直す / Rebuild the arrangement and the unit list */
        function rebuild(mode) {
            var orderedUnits = mode === "none" ? sortByCell(gridUnits) : createLineUnits(gridUnits, mode, arrangement.fitsFrame === true);
            currentMode = mode;
            arrangement.movesLines = mode !== "none";
            arrangement.kind = mode === "none" ? "grid" : (mode === "row" ? "column" : "row"); /* 行は縦に、列は横に並ぶ / rows stack vertically, columns side by side */
            arrangement.startKey = mode === "row" ? "top" : "left";
            arrangement.endKey = mode === "row" ? "bottom" : "right";
            arrangement.units = orderedUnits;
            arrangement.initialUnits = orderedUnits;
            units.length = 0;
            for (var i = 0; i < baseUnits.length; i++) {
                if (mode === "none" || !baseUnits[i].box) units.push(baseUnits[i]);
            }
            if (mode !== "none") {
                for (var j = 0; j < orderedUnits.length; j++) units.push(orderedUnits[j]);
                return;
            }
            cells = [];
            for (var n = 0; n < orderedUnits.length; n++) cells.push([orderedUnits[n].rowIndex, orderedUnits[n].columnIndex]);
        }

        return {
            getMode: function () { return currentMode; },
            setMode: function (mode) {
                if (mode === currentMode) return;
                readCells();
                rebaseUnits();
                rebuild(mode);
            },
            transpose: function () {
                readCells();
                rebaseUnits();
                /* 行・列にまとめている間は、1つずつの基準点が無いので、元のそろえ方に合う点を使う / while grouped, use the point that matches the original alignment */
                var ratios = currentMode === "none" ? [arrangement.ratioX, arrangement.ratioY] : getAnchorRatio(arrangement.defaultAnchor);
                var offsets = getTransposedOffsets(gridUnits, ratios, arrangement.fitsFrame ? "frame" : (arrangement.usesVisibleBounds ? "visibleBox" : "geometricBox"), knownGaps);
                for (var i = 0; i < gridUnits.length; i++) {
                    var rowIndex = gridUnits[i].rowIndex;
                    gridUnits[i].rowIndex = gridUnits[i].columnIndex;
                    gridUnits[i].columnIndex = rowIndex;
                    moveUnit(gridUnits[i], offsets[i][0], offsets[i][1]);
                }
                rebaseUnits();
                refitView();
                rebuild(currentMode);
                redrawArtwork();
            },
            refresh: function () {
                readCells();
                rebaseUnits();
                rebuild(currentMode);
            },
            restore: function () {
                for (var i = 0; i < gridUnits.length; i++) {
                    moveUnit(gridUnits[i], gridUnits[i].homeX, gridUnits[i].homeY);
                    gridUnits[i].rowIndex = gridUnits[i].initialCell[0];
                    gridUnits[i].columnIndex = gridUnits[i].initialCell[1];
                }
                rebaseUnits();
                for (var j = 0; j < gridUnits.length; j++) gridUnits[j].frame = getOffsetBox(gridUnits[j].geometricBox, 0, 0);
                knownGaps.left = [];
                knownGaps.top = [];
                refitView();
                rebuild(currentMode);
                redrawArtwork();
            }
        };
    }

    /**
     * 行と列を入れ替えたときに、それぞれをどれだけ動かすかを返す。
     * 全体の左上の位置と、左右・上下それぞれの間隔を保ち、行の高さ・列の幅は新しい顔ぶれに合わせる
     * @param {Object[]} units - 1つずつのまとまり（入れ替える前の rowIndex・columnIndex を持つ）
     * @param {number[]} ratios - マスの中でそろえる位置 [横, 縦]（0＝左・上、0.5＝中心、1＝右・下）
     * @param {string} boxKey - 計算に使う境界（"geometricBox" / "visibleBox"＝線幅・効果を含む / "frame"＝大きさを合わせる枠）
     * @param {{left: number[], top: number[]}} knownGaps - 左右・上下の、これまでの間隔（書き換える）
     * @returns {Array} 今の位置からの移動量 [x, y]（units と同じ順、pt）
     */
    function getTransposedOffsets(units, ratios, boxKey, knownGaps) {
        /* 同じマスに重なっているものは、まとめて1つとして動かす / objects stacked in one cell move together */
        var cellBoxes = {};
        for (var i = 0; i < units.length; i++) {
            var cellKey = units[i].rowIndex + "," + units[i].columnIndex;
            cellBoxes[cellKey] = getUnionBox(cellBoxes[cellKey] || null, units[i][boxKey]);
        }
        var rowCount = countLines(units, "rowIndex"), columnCount = countLines(units, "columnIndex");
        /* 新しい列は元の行、新しい行は元の列 / new columns are the old rows, new rows the old columns */
        var newColumns = getTransposedTracks(cellBoxes, columnCount, rowCount, false, "left", "right", knownGaps);
        var newRows = getTransposedTracks(cellBoxes, rowCount, columnCount, true, "top", "bottom", knownGaps);
        var offsets = [];
        for (var j = 0; j < units.length; j++) {
            var box = cellBoxes[units[j].rowIndex + "," + units[j].columnIndex];
            var newColumn = newColumns[units[j].rowIndex], newRow = newRows[units[j].columnIndex];
            offsets.push([
                newColumn.start + newColumn.size * ratios[0] - getBoxAnchor(box, "left", "right", ratios[0]),
                newRow.start + newRow.size * ratios[1] - getBoxAnchor(box, "top", "bottom", ratios[1])
            ]);
        }
        return offsets;
    }

    /**
     * 転置したあとの列（行）の、先頭の位置と幅（高さ）を返す。
     * 間隔は同じ向きの元の間隔を先頭から使う。足りない分は、前に使っていた間隔があればそれ、なければ平均にする
     * @param {Object} cellBoxes - "行,列" → 今の境界
     * @param {number} oldCount - 同じ向きの、元の列（行）の数
     * @param {number} newCount - 新しい列（行）の数
     * @param {boolean} isRow - 行を求めるなら true、列なら false
     * @param {string} startKey - "left" / "top"
     * @param {string} endKey - "right" / "bottom"
     * @param {{left: number[], top: number[]}} knownGaps - これまでの間隔（書き換える）
     * @returns {Array} { start, size } の配列（pt）
     */
    function getTransposedTracks(cellBoxes, oldCount, newCount, isRow, startKey, endKey, knownGaps) {
        var oldStarts = [], oldEnds = [], newSizes = [];
        var i;
        for (i = 0; i < oldCount; i++) {
            oldStarts.push(Infinity);
            oldEnds.push(-Infinity);
        }
        for (i = 0; i < newCount; i++) newSizes.push(0);
        for (var cellKey in cellBoxes) {
            if (!cellBoxes.hasOwnProperty(cellKey)) continue;
            var cell = cellKey.split(",");
            var oldIndex = Number(cell[isRow ? 0 : 1]), newIndex = Number(cell[isRow ? 1 : 0]);
            var box = cellBoxes[cellKey];
            oldStarts[oldIndex] = Math.min(oldStarts[oldIndex], box[startKey]);
            oldEnds[oldIndex] = Math.max(oldEnds[oldIndex], box[endKey]);
            newSizes[newIndex] = Math.max(newSizes[newIndex], box[endKey] - box[startKey]);
        }
        var gaps = [], totalGap = 0;
        for (i = 1; i < oldCount; i++) {
            gaps.push(oldStarts[i] - oldEnds[i - 1]);
            totalGap += gaps[i - 1];
        }
        var averageGap = totalGap / gaps.length; /* 格子なので、行も列も2つ以上ある / a grid has at least two of each */
        gaps = gaps.concat(knownGaps[startKey].slice(gaps.length));
        knownGaps[startKey] = gaps;
        var tracks = [], position = oldStarts[0];
        for (i = 0; i < newCount; i++) {
            tracks.push({ start: position, size: newSizes[i] });
            position += newSizes[i] + (i < gaps.length ? gaps[i] : averageGap);
        }
        return tracks;
    }

    /**
     * まとまりを、行・列の順（同じマスなら左から）に並べた写しを返す
     * @param {Object[]} units - まとまりの配列（rowIndex・columnIndex を持つ）
     * @returns {Object[]} 並べ替えた配列
     */
    function sortByCell(units) {
        /* 左からの順に並べてから、行・列ごとに拾う / sort from the left, then pick cell by cell */
        var sortedUnits = sortByCenter(units, "left", "right");
        var rowCount = countLines(units, "rowIndex"), columnCount = countLines(units, "columnIndex");
        var orderedUnits = [];
        for (var row = 0; row < rowCount; row++) {
            for (var column = 0; column < columnCount; column++) {
                for (var i = 0; i < sortedUnits.length; i++) {
                    if (sortedUnits[i].rowIndex === row && sortedUnits[i].columnIndex === column) orderedUnits.push(sortedUnits[i]);
                }
            }
        }
        return orderedUnits;
    }

    /**
     * 行（列）の数を返す
     * @param {Object[]} units - まとまりの配列
     * @param {string} indexKey - "rowIndex" / "columnIndex"
     * @returns {number} 数
     */
    function countLines(units, indexKey) {
        var lineCount = 0;
        for (var i = 0; i < units.length; i++) lineCount = Math.max(lineCount, units[i][indexKey] + 1);
        return lineCount;
    }

    /**
     * 行ごと（列ごと）のまとまりを作る
     * @param {Object[]} units - 1つずつのまとまり（背面→前面の順でなくてよい）
     * @param {string} mode - "row" / "column"
     * @param {boolean} fitsFrame - 大きさを枠に合わせているなら true（間隔が変わらないよう、枠の大きさで計算する）
     * @returns {Object[]} 行（列）のまとまり。上（左）から順
     */
    function createLineUnits(units, mode, fitsFrame) {
        var indexKey = mode + "Index";
        var sortedUnits = sortByCell(units);
        var lineUnits = [];
        var lineCount = countLines(units, indexKey);
        for (var i = 0; i < lineCount; i++) {
            var lineUnit = {
                members: [], shapes: [], isGroup: true, box: null, geometricBox: null, visibleBox: null, canvasBox: null,
                offsetX: 0, offsetY: 0
            };
            for (var j = 0; j < sortedUnits.length; j++) {
                var member = sortedUnits[j];
                if (member[indexKey] !== i) continue;
                lineUnit.members.push(member);
                lineUnit.shapes = lineUnit.shapes.concat(member.shapes);
                lineUnit.geometricBox = getUnionBox(lineUnit.geometricBox, fitsFrame ? member.frame : member.geometricBox);
                lineUnit.visibleBox = getUnionBox(lineUnit.visibleBox, fitsFrame ? member.frame : member.visibleBox);
                lineUnit.canvasBox = getUnionBox(lineUnit.canvasBox, member.canvasBox);
            }
            lineUnit.box = lineUnit.geometricBox;
            lineUnit.canvasBox.left -= LINE_FRAME_OUTSET;
            lineUnit.canvasBox.top -= LINE_FRAME_OUTSET;
            lineUnit.canvasBox.right += LINE_FRAME_OUTSET;
            lineUnit.canvasBox.bottom += LINE_FRAME_OUTSET;
            lineUnits.push(lineUnit);
        }
        return lineUnits;
    }

    /**
     * 境界をずらした写しを返す
     * @param {Object|null} box - 境界（下向きが正）
     * @param {number} offsetX - 右へずらす量
     * @param {number} offsetY - 下へずらす量
     * @returns {Object|null} ずらした境界
     */
    function getOffsetBox(box, offsetX, offsetY) {
        return box ? { left: box.left + offsetX, top: box.top + offsetY, right: box.right + offsetX, bottom: box.bottom + offsetY } : null;
    }

    /**
     * 2つの境界を合わせた境界を返す
     * @param {Object|null} boxA - 境界（下向きが正）。null なら boxB の写し
     * @param {Object} boxB - 境界（下向きが正）
     * @returns {Object} 合わせた境界
     */
    function getUnionBox(boxA, boxB) {
        if (!boxA) return getOffsetBox(boxB, 0, 0);
        return {
            left: Math.min(boxA.left, boxB.left), top: Math.min(boxA.top, boxB.top),
            right: Math.max(boxA.right, boxB.right), bottom: Math.max(boxA.bottom, boxB.bottom)
        };
    }

    /**
     * 模式図の点にある、いちばん前面のまとまりを返す
     * @param {Object[]} units - まとまり（背面→前面の順）
     * @param {number} scale - 倍率（px / pt）
     * @param {number} x - 描画域の左からの位置（px）
     * @param {number} y - 描画域の上からの位置（px）
     * @param {Object} [excludedUnit] - 探す対象から外すまとまり（ドラッグしているもの）
     * @returns {Object|null} まとまり（無ければ null）
     */
    function findUnitAt(units, scale, x, y, excludedUnit) {
        for (var i = units.length - 1; i >= 0; i--) {
            if (!units[i].box || units[i] === excludedUnit) continue;
            var localX = x - units[i].offsetX * scale;
            var localY = y - units[i].offsetY * scale;
            for (var j = 0; j < units[i].shapes.length; j++) {
                if (isPointNearSchematicShape(units[i].shapes[j], localX, localY)) return units[i];
            }
        }
        /* 図形に当たらなければ、グループの枠の中のアキもつかめるようにする / otherwise the space inside a group frame counts too */
        for (var g = units.length - 1; g >= 0; g--) {
            var unit = units[g];
            if (!unit.isGroup || !unit.box || unit === excludedUnit) continue;
            var groupX = x - unit.offsetX * scale, groupY = y - unit.offsetY * scale;
            if (groupX >= unit.canvasBox.left && groupX <= unit.canvasBox.right &&
                groupY >= unit.canvasBox.top && groupY <= unit.canvasBox.bottom) return unit;
        }
        return null;
    }

    /**
     * 2つだけを入れ替えるときの相手を返す（離す位置にある、ドラッグしているもの以外の図形）
     * @param {Object[]} units - まとまり（背面→前面の順）
     * @param {Object} dragState - ドラッグの状態
     * @param {number} scale - 倍率（px / pt）
     * @returns {Object|null} 相手のまとまり（無ければ null。固定したものと、文字列・見た目・クリップグループの中身だけを入れ替えるときに入れ替えられない相手も null）
     */
    function findSwapTarget(units, dragState, scale) {
        var targetUnit = findUnitAt(units, scale, dragState.startX + dragState.moveX, dragState.startY + dragState.moveY, dragState.unit);
        if (!targetUnit || isUnitPinned(targetUnit)) return null;
        if (dragState.mode === "text" && !canSwapText(dragState.unit, targetUnit)) return null;
        if (dragState.mode === "look" && !canSwapLook(dragState.unit, targetUnit)) return null;
        if (dragState.mode === "clip" && !canSwapClip(dragState.unit, targetUnit)) return null;
        return targetUnit;
    }

    /**
     * 2つだけを入れ替えたあとの移動量を返す。位置の基準に従う
     * - 基準点を保つ：2つの基準点（中心・左上など）の位置を交換する
     * - 間隔を保つ（1列）：2つの外側の端を保つ。前にあったものの先頭の位置に後ろのものの先頭を、後ろにあったものの末尾の位置に前のものの末尾を置く
     * @param {Object} arrangement - 並び
     * @param {Object} unitA - まとまり
     * @param {Object} unitB - まとまり
     * @returns {Array} [unitA の移動量 [x, y], unitB の移動量 [x, y]]（最初の位置から、pt）
     */
    function getSwapOffsets(arrangement, unitA, unitB) {
        if (!arrangement.keepsGaps) {
            var anchorA = getCurrentAnchor(arrangement, unitA), anchorB = getCurrentAnchor(arrangement, unitB);
            var anchorDistance = limitToLineAxis(arrangement, anchorB[0] - anchorA[0], anchorB[1] - anchorA[1]);
            var distanceX = anchorDistance[0], distanceY = anchorDistance[1];
            return [
                [unitA.offsetX + distanceX, unitA.offsetY + distanceY],
                [unitB.offsetX - distanceX, unitB.offsetY - distanceY]
            ];
        }
        var isRow = arrangement.kind === "row";
        var startKey = arrangement.startKey, endKey = arrangement.endKey;
        var shiftA = isRow ? unitA.offsetX : unitA.offsetY, shiftB = isRow ? unitB.offsetX : unitB.offsetY;
        var isAFirst = unitA.box[startKey] + shiftA <= unitB.box[startKey] + shiftB;
        var firstUnit = isAFirst ? unitA : unitB, secondUnit = isAFirst ? unitB : unitA;
        var firstShift = isAFirst ? shiftA : shiftB, secondShift = isAFirst ? shiftB : shiftA;
        /* 後ろのものを前の先頭へ、前のものを後ろの末尾へ / the second goes to the first's start, the first to the second's end */
        var newSecondShift = firstUnit.box[startKey] + firstShift - secondUnit.box[startKey];
        var newFirstShift = secondUnit.box[endKey] + secondShift - firstUnit.box[endKey];
        var newShiftA = isAFirst ? newFirstShift : newSecondShift, newShiftB = isAFirst ? newSecondShift : newFirstShift;
        return isRow ?
            [[newShiftA, unitA.offsetY], [newShiftB, unitB.offsetY]] :
            [[unitA.offsetX, newShiftA], [unitB.offsetX, newShiftB]];
    }

    /**
     * まとまりの今の基準点の位置を返す（動かした量を含む）
     * @param {Object} arrangement - 並び（ratioX・ratioY を読む）
     * @param {Object} unit - まとまり
     * @returns {number[]} [x, y]（pt、下向きが正）
     */
    function getCurrentAnchor(arrangement, unit) {
        return [
            getBoxAnchor(unit.box, "left", "right", arrangement.ratioX) + unit.offsetX,
            getBoxAnchor(unit.box, "top", "bottom", arrangement.ratioY) + unit.offsetY
        ];
    }

    /**
     * 実物の2つを入れ替える。ほかのオブジェクトは動かさない
     * @param {Object} arrangement - 並び（units の中の2つの順番も入れ替える）
     * @param {Object} unitA - まとまり
     * @param {Object} unitB - まとまり
     * @returns {void}
     */
    function applySwap(arrangement, unitA, unitB) {
        /* 最初の並び順（initialUnits）と同じ配列のことがあるので、写しを入れ替える / copy first: units may be the same array as initialUnits */
        var orderedUnits = getSwappedOrder(arrangement.units, unitA, unitB);
        if (usesFrames(arrangement)) {
            applyOrder(arrangement, orderedUnits);
            return;
        }
        var offsets = getSwapOffsets(arrangement, unitA, unitB);
        moveUnit(unitA, offsets[0][0], offsets[0][1]);
        moveUnit(unitB, offsets[1][0], offsets[1][1]);
        arrangement.units = orderedUnits;
        redrawArtwork();
    }

    /**
     * 模式図の図形をドラッグ＆ドロップできるようにする。
     * ドラッグ中は、ほかの図形を入れ替え後の位置に描いて見せ、離したときに実物を動かす
     * @param {Group} schematicCanvas - 描画域
     * @param {Object} arrangement - 並び
     * @param {Object[]} units - まとまり（背面→前面の順）
     * @param {{scale: number}} view - 模式図の倍率（px / pt）
     * @param {string} dropMode - ドロップしたときの動き（"swap" / "reorder" / "text" / "look" / "clip"）
     * @param {Function} onDrop - 入れ替えるときに呼ぶ関数。動き、動かしていたもの、相手（"reorder" では新しい並び順）を渡す。赤い枠を残すまとまりを返す
     * @param {Function} onPin - option＋クリックしたまとまりを渡して呼ぶ関数
     * @param {Function} onChange - ドラッグを始めたときと、離したあと（実物を動かしたあと）に呼ぶ関数。実物を動かしたときは、動かしたまとまりを渡す
     * @returns {Object} ドラッグの状態 { unit, moveX, moveY, isMoving, mode }（描画が読む。mode は "swap" / "reorder" / "text" / "look" / "clip"）
     */
    function enableDragReorder(schematicCanvas, arrangement, units, view, dropMode, onDrop, onPin, onChange) {
        var dragState = { unit: null, startX: 0, startY: 0, moveX: 0, moveY: 0, isMoving: false, mode: dropMode };

        /* 動かした距離を読み取る / Read how far the pointer has moved */
        function updateMovement(mouseEvent) {
            dragState.moveX = mouseEvent.clientX - dragState.startX;
            dragState.moveY = mouseEvent.clientY - dragState.startY;
            if (Math.abs(dragState.moveX) > DRAG_THRESHOLD || Math.abs(dragState.moveY) > DRAG_THRESHOLD) dragState.isMoving = true;
        }

        schematicCanvas.addEventListener("mousedown", function (mouseEvent) {
            var clickedUnit = findUnitAt(units, view.scale, mouseEvent.clientX, mouseEvent.clientY);
            if (clickedUnit && (mouseEvent.altKey || ScriptUI.environment.keyboardState.altKey)) {
                dragState.unit = null;
                onPin(clickedUnit);
                return;
            }
            /* 固定したものはつかめない / pinned units cannot be dragged */
            dragState.unit = clickedUnit && !isUnitPinned(clickedUnit) ? clickedUnit : null;
            dragState.startX = mouseEvent.clientX;
            dragState.startY = mouseEvent.clientY;
            dragState.moveX = 0;
            dragState.moveY = 0;
            dragState.isMoving = false;
        });
        schematicCanvas.addEventListener("mousemove", function (mouseEvent) {
            if (!dragState.unit) return;
            var previousX = dragState.moveX, previousY = dragState.moveY;
            var wasMoving = dragState.isMoving;
            updateMovement(mouseEvent);
            if (dragState.isMoving && !wasMoving) {
                /* ドラッグの始まり。実物を枠で囲む / the drag starts here: mark the actual object */
                onChange();
                return;
            }
            /* 同じ位置では描き直さない（ちらつきを抑える） / skip redundant redraws to reduce flicker */
            if (!dragState.isMoving || (previousX === dragState.moveX && previousY === dragState.moveY)) return;
            redrawThumbnailCanvas(schematicCanvas);
        });
        schematicCanvas.addEventListener("mouseup", function (mouseEvent) {
            if (!dragState.unit) return;
            updateMovement(mouseEvent);
            var droppedUnit = dragState.unit;
            var wasMoving = dragState.isMoving;
            var swapTarget = wasMoving && dragState.mode !== "reorder" ? findSwapTarget(units, dragState, view.scale) : null;
            dragState.unit = null;
            dragState.isMoving = false;
            if (!wasMoving) return;
            if (dragState.mode === "reorder") {
                onChange(onDrop("reorder", droppedUnit, getDroppedOrder(arrangement, droppedUnit, dragState.moveX / view.scale, dragState.moveY / view.scale)));
                return;
            }
            /* ほかの図形の上で離したときだけ、その2つを入れ替える / swap only when dropped onto another shape */
            onChange(swapTarget ? onDrop(dragState.mode, droppedUnit, swapTarget) : null);
        });
        return dragState;
    }

    /**
     * 最初の並び順の番号をまとまりに持たせる
     * @param {Object} arrangement - 並び
     * @returns {void}
     */
    function assignUnitNumbers(arrangement) {
        for (var i = 0; i < arrangement.initialUnits.length; i++) {
            arrangement.initialUnits[i].numberText = String(i + 1);
        }
    }

    /**
     * グループの範囲を、薄い地色で塗る
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Object} unit - まとまり
     * @param {number} shiftX - 右へずらす量（px）
     * @param {number} shiftY - 下へずらす量（px）
     * @param {Object} colors - getSchematicColors() の戻り値
     * @returns {void}
     */
    function fillGroupArea(canvasGraphics, unit, shiftX, shiftY, colors) {
        fillThumbnailRect(canvasGraphics, unit.canvasBox.left + shiftX, unit.canvasBox.top + shiftY,
            unit.canvasBox.right - unit.canvasBox.left, unit.canvasBox.bottom - unit.canvasBox.top, unit.members ? colors.lineFill : colors.groupFill);
        if (!unit.members) return;
        for (var i = 0; i < unit.members.length; i++) {
            if (unit.members[i].isGroup) fillGroupArea(canvasGraphics, unit.members[i], shiftX, shiftY, colors);
        }
    }

    /**
     * 行・列のまとまりを、実線の枠で囲む
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Object} unit - 行・列のまとまり
     * @param {number} shiftX - 右へずらす量（px）
     * @param {number} shiftY - 下へずらす量（px）
     * @param {number[]} frameColor - 枠の色
     * @returns {void}
     */
    function drawLineFrame(canvasGraphics, unit, shiftX, shiftY, frameColor) {
        var left = unit.canvasBox.left + shiftX, top = unit.canvasBox.top + shiftY;
        var right = unit.canvasBox.right + shiftX, bottom = unit.canvasBox.bottom + shiftY;
        traceSchematicPoints(canvasGraphics, [[left, top], [right, top], [right, bottom], [left, bottom]], true);
        canvasGraphics.strokePath(canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, frameColor, 2));
    }

    /**
     * ドラッグしている図形が収まる位置（ドロップ先）を、枠と地色で示す
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Object} unit - ドラッグしているまとまり
     * @param {number} shiftX - 右へずらす量（px）
     * @param {number} shiftY - 下へずらす量（px）
     * @param {Object} colors - getSchematicColors() の戻り値
     * @returns {void}
     */
    function drawDropFrame(canvasGraphics, unit, shiftX, shiftY, colors) {
        var left = unit.canvasBox.left + shiftX - DROP_FRAME_OUTSET, top = unit.canvasBox.top + shiftY - DROP_FRAME_OUTSET;
        var width = unit.canvasBox.right - unit.canvasBox.left + DROP_FRAME_OUTSET * 2;
        var height = unit.canvasBox.bottom - unit.canvasBox.top + DROP_FRAME_OUTSET * 2;
        fillThumbnailRect(canvasGraphics, left, top, width, height, colors.dropFill);
        strokeThumbnailRect(canvasGraphics, left, top, width, height, colors.dropFrame);
    }

    /**
     * まとまりの左上に、最初の並び順の番号を描く
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Object} unit - まとまり
     * @param {number} shiftX - 右へずらす量（px）
     * @param {number} shiftY - 下へずらす量（px）
     * @param {Object} colors - getSchematicColors() の戻り値
     * @returns {void}
     */
    function drawUnitNumber(canvasGraphics, unit, shiftX, shiftY, colors) {
        if (unit.members) {
            for (var i = 0; i < unit.members.length; i++) drawUnitNumber(canvasGraphics, unit.members[i], shiftX, shiftY, colors);
            return;
        }
        if (unit.numberText) drawSchematicBadge(canvasGraphics, unit, unit.numberText, shiftX, shiftY, colors);
    }

    /**
     * 固定したまとまりの右上に、鍵のマークを描く
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Object} unit - まとまり
     * @param {number} shiftX - 右へずらす量（px）
     * @param {number} shiftY - 下へずらす量（px）
     * @param {Object} colors - getSchematicColors() の戻り値
     * @returns {void}
     */
    function drawPinMark(canvasGraphics, unit, shiftX, shiftY, colors) {
        if (unit.members) {
            for (var i = 0; i < unit.members.length; i++) drawPinMark(canvasGraphics, unit.members[i], shiftX, shiftY, colors);
            return;
        }
        if (!unit.isPinned) return;
        var left = unit.canvasBox.right + shiftX - PIN_MARK_SIZE[0], top = unit.canvasBox.top + shiftY;
        fillThumbnailRect(canvasGraphics, left, top, PIN_MARK_SIZE[0], PIN_MARK_SIZE[1], colors.lineFrame);
        fillThumbnailRect(canvasGraphics, left + 4, top + 7, 8, 6, colors.background);
        traceSchematicPoints(canvasGraphics, [[left + 5.5, top + 7], [left + 5.5, top + 3.5], [left + 10.5, top + 3.5], [left + 10.5, top + 7]], false);
        canvasGraphics.strokePath(canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, colors.background, 1.5));
    }

    /**
     * 模式図での大きさだけを変えた写しを返す（ドラッグ中に、入れ替えたあとの大きさを見せる）
     * @param {Object} unit - まとまり
     * @param {number} ratio - 今の大きさに対する倍率
     * @returns {Object} 写し（倍率が1なら、そのまま返す）
     */
    function getResizedUnit(unit, ratio) {
        if (ratio === 1) return unit;
        var resizedUnit = {};
        for (var key in unit) {
            if (unit.hasOwnProperty(key)) resizedUnit[key] = unit[key];
        }
        var center = getBoxCenter(unit.canvasBox);
        resizedUnit.shapes = [];
        for (var i = 0; i < unit.shapes.length; i++) resizedUnit.shapes.push(getOffsetSchematicShape(unit.shapes[i], 0, 0));
        eachSchematicOutline(resizedUnit.shapes, function (outline) {
            for (var j = 0; j < outline.points.length; j++) {
                outline.points[j] = [center[0] + (outline.points[j][0] - center[0]) * ratio, center[1] + (outline.points[j][1] - center[1]) * ratio];
            }
        });
        resizedUnit.canvasBox = getSchematicCanvasBox(resizedUnit.shapes, unit.isGroup);
        return resizedUnit;
    }

    /**
     * まとまりをすべて描く（ドラッグ中のものは、いちばん前面に太い輪郭で）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Object[]} units - まとまり（背面→前面の順）
     * @param {Object|null} arrangement - 並び（入れ替えられないときは null）
     * @param {Object|null} dragState - ドラッグの状態（入れ替えられないときは null）
     * @param {number} scale - 倍率（px / pt）
     * @param {Object} colors - getSchematicColors() の戻り値
     * @returns {void}
     */
    function drawUnits(canvasGraphics, units, arrangement, dragState, scale, colors) {
        var draggedUnit = dragState && dragState.isMoving ? dragState.unit : null;
        var previewUnits = [], previewPlacements = [], placements = [];
        var swapPartner = null, landing = null; /* 入れ替える相手と、ドラッグ中のものが収まる位置 / the partner and where the dragged unit will land */
        if (draggedUnit && dragState.mode === "swap") {
            /* 相手だけを、入れ替えたあとの位置に描く / draw only the partner at its swapped position */
            var swapTarget = findSwapTarget(units, dragState, scale);
            if (swapTarget) {
                var swapPlacements = getSwapPlacements(arrangement, draggedUnit, swapTarget);
                previewUnits = [swapTarget];
                previewPlacements = [swapPlacements[1]];
                swapPartner = swapTarget;
                landing = swapPlacements[0];
            }
        } else if (draggedUnit && dragState.mode !== "reorder") {
            /* 位置は変わらないので、相手を強調するだけ / positions stay, so only highlight the partner */
            swapPartner = findSwapTarget(units, dragState, scale);
        } else if (draggedUnit) {
            previewUnits = getDroppedOrder(arrangement, draggedUnit, dragState.moveX / scale, dragState.moveY / scale);
            previewPlacements = getOrderPlacements(arrangement, previewUnits);
            for (var d = 0; d < previewUnits.length; d++) {
                if (previewUnits[d] === draggedUnit) landing = previewPlacements[d];
            }
        }
        /* 描く位置を先に決める / settle every position first */
        for (var i = 0; i < units.length; i++) {
            if (units[i] === draggedUnit) continue;
            var offset = [units[i].offsetX, units[i].offsetY], shownUnit = units[i];
            for (var j = 0; j < previewUnits.length; j++) {
                if (previewUnits[j] !== units[i]) continue;
                offset = previewPlacements[j].offset;
                shownUnit = getResizedUnit(units[i], previewPlacements[j].ratio);
            }
            placements.push({ unit: shownUnit, isPartner: units[i] === swapPartner, shiftX: offset[0] * scale, shiftY: offset[1] * scale });
        }
        /* グループの地色は、ほかの図形を隠さないようにいちばん背面に描く / group fills go at the back so they hide nothing */
        for (var g = 0; g < placements.length; g++) {
            if (placements[g].unit.isGroup) fillGroupArea(canvasGraphics, placements[g].unit, placements[g].shiftX, placements[g].shiftY, colors);
        }
        if (landing) drawDropFrame(canvasGraphics, getResizedUnit(draggedUnit, landing.ratio), landing.offset[0] * scale, landing.offset[1] * scale, colors);
        for (var p = 0; p < placements.length; p++) {
            var isPartner = placements[p].isPartner;
            drawUnit(placements[p].unit, placements[p].shiftX, placements[p].shiftY, isPartner ? 2 : 1, isPartner ? colors.dropFrame : colors.outline);
        }
        /* 番号は、前面の図形に隠れないよう図形のあとに描く / numbers come after the shapes so front shapes do not hide them */
        for (var n = 0; n < placements.length; n++) {
            drawUnitNumber(canvasGraphics, placements[n].unit, placements[n].shiftX, placements[n].shiftY, colors);
            drawPinMark(canvasGraphics, placements[n].unit, placements[n].shiftX, placements[n].shiftY, colors);
        }
        if (draggedUnit) {
            var draggedX = draggedUnit.offsetX * scale + dragState.moveX, draggedY = draggedUnit.offsetY * scale + dragState.moveY;
            drawUnit(draggedUnit, draggedX, draggedY, 2, colors.dragged);
            drawUnitNumber(canvasGraphics, draggedUnit, draggedX, draggedY, colors);
        }

        /* まとまり1つを、ずらして描く（px） / Draw one unit shifted by pixels */
        function drawUnit(unit, shiftX, shiftY, outlineWidth, outlineColor) {
            if (unit.members) {
                /* 行・列：枠は K60。動かしているもの・入れ替える相手は、図形の輪郭と同じ色 / rows and columns: K60, or the outline color while dragged or targeted */
                drawLineFrame(canvasGraphics, unit, shiftX, shiftY, outlineColor === colors.outline ? colors.lineFrame : outlineColor);
                for (var m = 0; m < unit.members.length; m++) drawUnit(unit.members[m], shiftX, shiftY, outlineWidth, outlineColor);
                return;
            }
            if (unit.isGroup) drawSchematicGroupFrame(canvasGraphics, unit, shiftX, shiftY, colors, outlineWidth);
            /* 固定したものは、輪郭をグレーにする / pinned units get a gray outline */
            var shapeColor = unit.isPinned ? colors.lineFrame : outlineColor;
            for (var k = 0; k < unit.shapes.length; k++) {
                drawSchematicShape(canvasGraphics, getOffsetSchematicShape(unit.shapes[k], shiftX, shiftY), colors, outlineWidth, shapeColor);
            }
        }
    }

    // =========================================
    // 文字列・見た目・クリップグループの中身の入れ替え / Text, appearance and clipped contents swap
    // =========================================

    /**
     * まとまりの中の、文字列を入れ替えられるテキストを返す（グループは中のものすべて、行・列は並び順）
     * @param {Object} unit - まとまり
     * @returns {TextFrame[]} テキストの配列
     */
    function getUnitTextFrames(unit) {
        if (unit.members) {
            var memberFrames = [];
            for (var i = 0; i < unit.members.length; i++) memberFrames = memberFrames.concat(getUnitTextFrames(unit.members[i]));
            return memberFrames;
        }
        /* ドラッグ中に何度も読むので、控えておく / read repeatedly while dragging, so keep the list */
        if (!unit.textFrames) {
            unit.textFrames = [];
            appendTextFrames(unit.item, unit.textFrames);
        }
        return unit.textFrames;
    }

    /**
     * オブジェクトの中のテキストを集める。隠したもの・ロックしたもの・ほかとつながっているテキスト（スレッド）は除く
     * @param {PageItem} item - 対象のオブジェクト
     * @param {TextFrame[]} textFrames - 結果を足す配列
     * @returns {void}
     */
    function appendTextFrames(item, textFrames) {
        if (item.hidden === true || item.locked === true) return;
        if (item.typename === "TextFrame") {
            if (item.story.textFrames.length === 1) textFrames.push(item);
        } else if (item.typename === "GroupItem") {
            for (var i = 0; i < item.pageItems.length; i++) appendTextFrames(item.pageItems[i], textFrames);
        }
    }

    /**
     * 2つのまとまりの文字列を入れ替えられるか（テキストが同じ数だけあるか）
     * @param {Object} unitA - まとまり
     * @param {Object} unitB - まとまり
     * @returns {boolean} 入れ替えられるなら true
     */
    function canSwapText(unitA, unitB) {
        var textCount = getUnitTextFrames(unitA).length;
        return textCount > 0 && textCount === getUnitTextFrames(unitB).length;
    }

    /**
     * 文字列（見た目、クリップグループの中身）を入れ替えられる組み合わせが1つでもあるか
     * @param {Object[]} units - まとまりの配列
     * @param {Function} canSwap - canSwapText・canSwapLook・canSwapClip のどれか
     * @returns {boolean} あれば true
     */
    function hasSwappablePair(units, canSwap) {
        for (var i = 0; i < units.length; i++) {
            for (var j = i + 1; j < units.length; j++) {
                if (units[i].box && units[j].box && canSwap(units[i], units[j])) return true;
            }
        }
        return false;
    }

    /**
     * 2つのまとまりの文字列を交換する。位置は動かさない（canSwapText が true の組み合わせで使う）
     * @param {Object} unitA - まとまり
     * @param {Object} unitB - まとまり
     * @returns {void}
     */
    function exchangeText(unitA, unitB) {
        var framesA = getUnitTextFrames(unitA), framesB = getUnitTextFrames(unitB);
        for (var i = 0; i < framesA.length; i++) {
            var textA = framesA[i].contents;
            framesA[i].contents = framesB[i].contents;
            framesB[i].contents = textA;
        }
    }

    /**
     * まとまりの中の、見た目を入れ替えられるオブジェクトを返す（行・列は並び順）。グループと画像は対象外
     * @param {Object} unit - まとまり
     * @returns {PageItem[]} パス・複合パス・テキストの配列
     */
    function getUnitLookItems(unit) {
        if (!unit.members) return getLookKind(unit.item) ? [unit.item] : [];
        var memberItems = [];
        for (var i = 0; i < unit.members.length; i++) memberItems = memberItems.concat(getUnitLookItems(unit.members[i]));
        return memberItems.length === unit.members.length ? memberItems : [];
    }

    /**
     * 見た目を入れ替えるときの種類を返す
     * @param {PageItem} item - 対象のオブジェクト
     * @returns {string} "path" / "text"。対象外なら空文字
     */
    function getLookKind(item) {
        if (item.typename === "PathItem" || item.typename === "CompoundPathItem") return "path";
        return item.typename === "TextFrame" && item.story.textFrames.length === 1 ? "text" : "";
    }

    /**
     * 2つのまとまりの見た目を入れ替えられるか（パスどうし、テキストどうしか）
     * @param {Object} unitA - まとまり
     * @param {Object} unitB - まとまり
     * @returns {boolean} 入れ替えられるなら true
     */
    function canSwapLook(unitA, unitB) {
        var itemsA = getUnitLookItems(unitA), itemsB = getUnitLookItems(unitB);
        if (itemsA.length === 0 || itemsA.length !== itemsB.length) return false;
        for (var i = 0; i < itemsA.length; i++) {
            if (getLookKind(itemsA[i]) !== getLookKind(itemsB[i])) return false;
        }
        return true;
    }

    /**
     * まとまりの中の、中身を入れ替えられるクリップグループを返す（行・列は並び順。クリップグループの中のクリップグループは中身として扱う）。
     * つながっているテキスト（スレッド）を含むものは、控えから戻すとつながりが切れるので対象外
     * @param {Object} unit - まとまり
     * @returns {Object[]} { group: クリップグループ, owner: まとまり, homeWidth / homeHeight: 今の中身が最初に入っていたマスクの大きさ } の配列
     */
    function getUnitClipFrames(unit) {
        if (unit.members) {
            var memberFrames = [];
            for (var i = 0; i < unit.members.length; i++) memberFrames = memberFrames.concat(getUnitClipFrames(unit.members[i]));
            return memberFrames;
        }
        /* 中身の元の大きさも持つので、控えておく / kept, since it also holds the home size of the contents */
        if (!unit.clipFrames) {
            unit.clipFrames = [];
            appendClipFrames(unit.item, unit, unit.clipFrames);
            if (unit.clipFrames.length > 0 && hasThreadedText(unit.item)) unit.clipFrames = [];
        }
        return unit.clipFrames;
    }

    /**
     * オブジェクトの中のクリップグループを集める。隠したもの・ロックしたもの、中身が無いもの、中身に隠した・ロックしたものがあるものは除く
     * @param {PageItem} item - 対象のオブジェクト
     * @param {Object} owner - オブジェクトを持つまとまり
     * @param {Object[]} clipFrames - 結果を足す配列
     * @returns {void}
     */
    function appendClipFrames(item, owner, clipFrames) {
        if (item.typename !== "GroupItem" || item.hidden === true || item.locked === true) return;
        var maskItem = getClipMaskItem(item);
        var i;
        if (!maskItem) {
            for (i = 0; i < item.pageItems.length; i++) appendClipFrames(item.pageItems[i], owner, clipFrames);
            return;
        }
        var contentItems = getClipContents(item);
        for (i = 0; i < contentItems.length; i++) {
            if (contentItems[i].hidden === true || contentItems[i].locked === true) return;
        }
        var maskBox = getUnitBox(maskItem, false);
        if (contentItems.length === 0 || !maskBox || maskBox.right - maskBox.left <= 0 || maskBox.bottom - maskBox.top <= 0) return;
        /* 大きさを相手に合わせているときも、元の大きさで持つ / store the original size even while fitted */
        clipFrames.push({
            group: item, owner: owner,
            homeWidth: (maskBox.right - maskBox.left) / owner.fitScale, homeHeight: (maskBox.bottom - maskBox.top) / owner.fitScale
        });
    }

    /**
     * クリップグループの中身（マスク以外）を、前面→背面の順に返す
     * @param {GroupItem} clipGroup - クリップグループ
     * @returns {PageItem[]} 中身の配列
     */
    function getClipContents(clipGroup) {
        var maskItem = getClipMaskItem(clipGroup);
        var contentItems = [];
        for (var i = 0; i < clipGroup.pageItems.length; i++) {
            if (clipGroup.pageItems[i] !== maskItem) contentItems.push(clipGroup.pageItems[i]);
        }
        return contentItems;
    }

    /**
     * ほかとつながっているテキスト（スレッド）を含むか
     * @param {PageItem} item - 対象のオブジェクト
     * @returns {boolean} 含むなら true
     */
    function hasThreadedText(item) {
        if (item.typename === "TextFrame") return item.story.textFrames.length > 1;
        if (item.typename !== "GroupItem") return false;
        for (var i = 0; i < item.pageItems.length; i++) {
            if (hasThreadedText(item.pageItems[i])) return true;
        }
        return false;
    }

    /**
     * 2つのまとまりの、クリップグループの中身を入れ替えられるか（クリップグループが同じ数だけあるか）
     * @param {Object} unitA - まとまり
     * @param {Object} unitB - まとまり
     * @returns {boolean} 入れ替えられるなら true
     */
    function canSwapClip(unitA, unitB) {
        var frameCount = getUnitClipFrames(unitA).length;
        return frameCount > 0 && frameCount === getUnitClipFrames(unitB).length;
    }

    /**
     * 2つのクリップグループの中身を交換する。マスクは変えない
     * @param {Object} frameA - getUnitClipFrames() の要素
     * @param {Object} frameB - getUnitClipFrames() の要素
     * @returns {void}
     */
    function exchangeClipContents(frameA, frameB) {
        var boxA = getUnitBox(getClipMaskItem(frameA.group), false), boxB = getUnitBox(getClipMaskItem(frameB.group), false);
        var contentsA = getClipContents(frameA.group), contentsB = getClipContents(frameB.group);
        placeClipContents(contentsA, frameA, boxA, frameB.group, boxB);
        placeClipContents(contentsB, frameB, boxB, frameA.group, boxA);
        var homeWidth = frameA.homeWidth, homeHeight = frameA.homeHeight;
        frameA.homeWidth = frameB.homeWidth;
        frameA.homeHeight = frameB.homeHeight;
        frameB.homeWidth = homeWidth;
        frameB.homeHeight = homeHeight;
        frameA.owner.textFrames = null; /* 中のテキストも移るので読み直す / the text inside moves too */
        frameB.owner.textFrames = null;
    }

    /**
     * 中身を別のクリップグループへ移し、マスクの中心どうしを合わせて、余白が出ない大きさにする。
     * 倍率は、いつも最初に入っていたマスクとの比から求めるので、何度入れ替えても大きくなっていかない
     * The scale always comes from the mask the contents started in, so repeated swaps never accumulate
     * @param {PageItem[]} contentItems - 中身（前面→背面の順）
     * @param {Object} sourceFrame - 今入っているクリップグループの記録（homeWidth・homeHeight を使う）
     * @param {Object} sourceBox - 今のマスクの境界
     * @param {GroupItem} targetGroup - 移す先のクリップグループ
     * @param {Object} targetBox - 移す先のマスクの境界
     * @returns {void}
     */
    function placeClipContents(contentItems, sourceFrame, sourceBox, targetGroup, targetBox) {
        var ratio = getCoverScale(targetBox, sourceFrame) / getCoverScale(sourceBox, sourceFrame);
        var sourceCenter = getBoxCenter(sourceBox), targetCenter = getBoxCenter(targetBox);
        var linePercent = app.preferences.getBooleanPreference("scaleLineWeight") ? ratio * 100 : 100;
        for (var i = 0; i < contentItems.length; i++) {
            var contentItem = contentItems[i];
            contentItem.move(targetGroup, ElementPlacement.PLACEATEND);
            var oldCenter = getRawCenter(contentItem);
            if (!isNearlySameCoordinate(ratio, 1, 0.000001)) {
                contentItem.resize(ratio * 100, ratio * 100, true, true, true, true, linePercent, Transformation.CENTER);
            }
            var newCenter = getRawCenter(contentItem);
            contentItem.translate(
                targetCenter[0] + (oldCenter[0] - sourceCenter[0]) * ratio - newCenter[0],
                newCenter[1] - (targetCenter[1] + (oldCenter[1] - sourceCenter[1]) * ratio)
            );
        }
    }

    /**
     * マスクをすき間なく覆うための、中身の倍率を返す
     * @param {Object} maskBox - マスクの境界
     * @param {Object} clipFrame - 中身の記録（homeWidth・homeHeight を使う）
     * @returns {number} 最初の大きさに対する倍率
     */
    function getCoverScale(maskBox, clipFrame) {
        return Math.max((maskBox.right - maskBox.left) / clipFrame.homeWidth, (maskBox.bottom - maskBox.top) / clipFrame.homeHeight);
    }

    /**
     * 線幅・効果を含まない外接矩形の中心を返す（下向きが正。クリップグループでも、中身を含む全体で測る）
     * @param {PageItem} item - 対象のオブジェクト
     * @returns {number[]} [x, y]
     */
    function getRawCenter(item) {
        var bounds = item.geometricBounds;
        return [(bounds[0] + bounds[2]) / 2, -(bounds[1] + bounds[3]) / 2];
    }

    // 一時アクション（再利用パーツ） / Temporary action (reusable)

    /**
     * 文字列を UTF-8 のバイト列の16進にする（アクション定義の /name・/localizedName 用）
     * @param {string} sourceText - 変換する文字列
     * @returns {string} 16進の文字列（2文字で1バイト）
     */
    function toActionHex(sourceText) {
        var utf8Text = unescape(encodeURIComponent(String(sourceText)));
        var hexText = "";
        for (var i = 0; i < utf8Text.length; i++) {
            var hexByte = utf8Text.charCodeAt(i).toString(16);
            hexText += (hexByte.length < 2 ? "0" : "") + hexByte;
        }
        return hexText;
    }

    /**
     * アクション定義の「/name [ バイト数 16進 ]」の3行を返す
     * @param {string} indent - 行頭の字下げ（"\t" など）
     * @param {string} nameText - 名前
     * @param {string} [fieldName] - 項目名（既定は "name"。"localizedName" など）
     * @returns {string[]} 3行ぶんの配列
     */
    function buildActionNameLines(indent, nameText, fieldName) {
        var nameHex = toActionHex(nameText);
        return [
            indent + "/" + (fieldName || "name") + " [ " + (nameHex.length / 2),
            indent + "\t" + nameHex,
            indent + "]"
        ];
    }

    /**
     * アクション定義を一時ファイルに書き出してセットを読み込む。読み込んだら一時ファイルは消す
     * （読み込んだ時点で解釈済みなので、以降の失敗でファイルが残らない）
     * @param {string} actionSource - アクション定義のテキスト
     * @param {string} setName - アクションセット名
     * @returns {boolean} 読み込めたら true
     */
    function loadTemporaryActionSet(actionSource, setName) {
        var actionFile = new File(Folder.temp + "/" + setName + "_" + new Date().getTime() + ".aia");
        try {
            actionFile.encoding = "UTF-8";
            if (!actionFile.open("w")) throw new Error("cannot open " + actionFile.fsName);
            actionFile.write(actionSource);
            actionFile.close();
            /* 前回の失敗で同じ名前のセットが残っていれば外す / Remove a same-name set left by an earlier failure */
            unloadTemporaryActionSet(setName);
            app.loadAction(actionFile);
            return true;
        } catch (e) {
            $.writeln("loadTemporaryActionSet: " + e);
            return false;
        } finally {
            try { actionFile.close(); } catch (closeError) { /* 閉じ済み / already closed */ }
            try { actionFile.remove(); } catch (removeError) { /* 消せなくても続ける / keep going */ }
        }
    }

    /**
     * 一時アクションのセットを解除する（読み込まれていなくてもエラーにしない）
     * @param {string} setName - アクションセット名
     * @returns {void}
     */
    function unloadTemporaryActionSet(setName) {
        try {
            app.unloadAction(setName, "");
        } catch (e) {
            /* 読み込まれていない / not loaded */
        }
    }

    /**
     * アクション定義を読み込んで1回実行し、解除する。途中で失敗しても解除は必ず試みる
     * @param {string} actionSource - アクション定義のテキスト
     * @param {string} setName - アクションセット名
     * @param {string} actionName - 実行するアクション名
     * @returns {boolean} 実行できたら true
     */
    function runTemporaryAction(actionSource, setName, actionName) {
        if (!loadTemporaryActionSet(actionSource, setName)) return false;
        try {
            app.doScript(actionName, setName);
            return true;
        } catch (e) {
            $.writeln("runTemporaryAction: " + e);
            return false;
        } finally {
            unloadTemporaryActionSet(setName);
        }
    }

    // 一時アクション（再利用パーツ）ここまで / End of the reusable temporary action

    var LOOK_ACTION_SET_NAME = "__SwapByDraggingGS"; /* 既存のアクションセットと重ならない名前 / must not match a user's action set */
    var LOOK_ACTION_NAME = "AddStyleForSwap";
    var LOOK_STYLE_NAMES = ["__SwapByDragging A", "__SwapByDragging B"]; /* 一時的に登録するグラフィックスタイルの名前 / temporary graphic styles */

    /**
     * 選択しているオブジェクトの見た目を、グラフィックスタイルに新規登録するアクションの定義を返す
     * @returns {string} アクション定義
     */
    function buildAddStyleAction() {
        return buildActionNameLines("", LOOK_ACTION_SET_NAME).concat(["/isOpen 1", "/actionCount 1", "/action-1 {"], buildActionNameLines("\t", LOOK_ACTION_NAME), [
            "\t/keyIndex 0", "\t/colorIndex 0", "\t/isOpen 1", "\t/eventCount 1", "\t/event-1 {",
            "\t\t/useRulersIn1stQuadrant 0", "\t\t/internalName (ai_plugin_styles)"
        ], buildActionNameLines("\t\t", "グラフィックスタイル", "localizedName"), [
            "\t\t/isOpen 1", "\t\t/isOn 1", "\t\t/hasDialog 1", "\t\t/showDialog 0", "\t\t/parameterCount 1", "\t\t/parameter-1 {",
            "\t\t\t/key 1835363957", "\t\t\t/showInPalette 4294967295", "\t\t\t/type (enumerated)"
        ], buildActionNameLines("\t\t\t", "新規グラフィックスタイル"), ["\t\t\t/value 1", "\t\t}", "\t}", "}"]).join("\n");
    }

    /**
     * 一時的に登録したグラフィックスタイルを消す（見た目はオブジェクトに残る）
     * @param {Document} doc - 対象のドキュメント
     * @returns {void}
     */
    function removeLookStyles(doc) {
        for (var i = 0; i < LOOK_STYLE_NAMES.length; i++) {
            try { doc.graphicStyles.getByName(LOOK_STYLE_NAMES[i]).remove(); } catch (e) { /* 無ければそのまま / not there */ }
        }
    }

    /**
     * 2つのオブジェクトの見た目を、グラフィックスタイルに登録して交換する
     * @param {Document} doc - 対象のドキュメント
     * @param {PageItem} itemA - オブジェクト
     * @param {PageItem} itemB - オブジェクト
     * @returns {boolean} 交換できたら true（登録できなければ、何も変えずに false）
     */
    function exchangeGraphicStyles(doc, itemA, itemB) {
        var items = [itemA, itemB];
        removeLookStyles(doc);
        if (!loadTemporaryActionSet("/version 3\n" + buildAddStyleAction(), LOOK_ACTION_SET_NAME)) return false;
        try {
            for (var i = 0; i < items.length; i++) {
                doc.selection = null;
                items[i].selected = true;
                var styleCount = doc.graphicStyles.length;
                app.doScript(LOOK_ACTION_NAME, LOOK_ACTION_SET_NAME, false);
                /* 登録できていないのに最後のスタイルを使うと、既存のスタイルの名前を変えてしまう / otherwise an existing style would be renamed */
                if (doc.graphicStyles.length <= styleCount) return false;
                doc.graphicStyles[doc.graphicStyles.length - 1].name = LOOK_STYLE_NAMES[i];
            }
            doc.graphicStyles.getByName(LOOK_STYLE_NAMES[1]).applyTo(itemA);
            doc.graphicStyles.getByName(LOOK_STYLE_NAMES[0]).applyTo(itemB);
            return true;
        } catch (e) {
            $.writeln("SwapObjectsByDragging style: " + e);
            return false;
        } finally {
            unloadTemporaryActionSet(LOOK_ACTION_SET_NAME);
            removeLookStyles(doc);
        }
    }

    /* グラフィックスタイルに登録できないときに、個別に入れ替える属性 / Properties swapped one by one when styles are not available */
    var LOOK_PATH_PROPERTIES = ["fillColor", "strokeColor", "strokeWidth", "filled", "stroked"]; /* 色や線幅を書くと塗り・線が付くことがあるので、有無は最後に / write filled and stroked last: setting a color or width may turn them on */
    var LOOK_ITEM_PROPERTIES = ["opacity", "blendingMode"];

    /**
     * 属性を読み取る（読めないものは除く）
     * @param {Object} source - 読み取る対象
     * @param {string[]} propertyNames - 属性名
     * @returns {Array} [属性名, 値] の配列
     */
    function readProperties(source, propertyNames) {
        var pairs = [];
        for (var i = 0; i < propertyNames.length; i++) {
            try { pairs.push([propertyNames[i], source[propertyNames[i]]]); } catch (e) { /* その種類には無い属性 / not available here */ }
        }
        return pairs;
    }

    /**
     * 読み取った属性を書き込む（書けないものは飛ばす）
     * @param {Object} target - 書き込む対象
     * @param {Array} pairs - readProperties() の戻り値
     * @returns {void}
     */
    function writeProperties(target, pairs) {
        for (var i = 0; i < pairs.length; i++) {
            if (pairs[i][1] === undefined) continue;
            try { target[pairs[i][0]] = pairs[i][1]; } catch (e) { $.writeln("SwapObjectsByDragging " + pairs[i][0] + ": " + e); }
        }
    }

    /**
     * 複合パスは、塗りと線を持つ中のパスを返す（ほかはそのまま）
     * @param {PageItem} item - パスまたは複合パス
     * @returns {PathItem} 塗りと線を読み書きするパス
     */
    function getPaintedPath(item) {
        return item.typename === "CompoundPathItem" ? item.pathItems[0] : item;
    }

    /**
     * 2つのオブジェクトの見た目を交換する。位置と文字列は変えない
     * @param {Document} doc - 対象のドキュメント
     * @param {PageItem} itemA - オブジェクト
     * @param {PageItem} itemB - 同じ種類のオブジェクト
     * @returns {void}
     */
    function exchangeItemLook(doc, itemA, itemB) {
        var isText = getLookKind(itemA) === "text";
        /* スタイルを適用すると文字の塗りと線も変わることがあるので、先に読む / read first: applying a style may change the characters */
        var textA = isText ? readTextLook(itemA) : null, textB = isText ? readTextLook(itemB) : null;
        if (!exchangeGraphicStyles(doc, itemA, itemB)) {
            var lookA = readProperties(itemA, LOOK_ITEM_PROPERTIES), lookB = readProperties(itemB, LOOK_ITEM_PROPERTIES);
            writeProperties(itemA, lookB);
            writeProperties(itemB, lookA);
            if (!isText) {
                var pathA = getPaintedPath(itemA), pathB = getPaintedPath(itemB);
                var paintA = readProperties(pathA, LOOK_PATH_PROPERTIES), paintB = readProperties(pathB, LOOK_PATH_PROPERTIES);
                writeProperties(pathA, paintB);
                writeProperties(pathB, paintA);
            }
        }
        if (textB) writeTextLook(itemA, textB);
        if (textA) writeTextLook(itemB, textA);
    }

    /**
     * テキストに、読み取った塗りと線を書き込む。
     * 線がないテキストに線の色（なし）や線幅を書くと、黒い線が付いてしまうので、相手に線がなければ、線のある文字だけをなしにする
     * Writing a NoColor stroke or a weight to unstroked text makes a black stroke appear, so only touch what has a stroke
     * @param {TextFrame} textFrame - 書き込むテキスト
     * @param {Object} textLook - readTextLook() の戻り値
     * @returns {void}
     */
    function writeTextLook(textFrame, textLook) {
        writeProperties(textFrame.textRange.characterAttributes, textLook.fill);
        if (textLook.stroke) {
            writeProperties(textFrame.textRange.characterAttributes, textLook.stroke);
            return;
        }
        for (var i = 0; i < textFrame.characters.length; i++) {
            var characterAttributes = textFrame.characters[i].characterAttributes;
            if (hasCharacterStroke(characterAttributes)) characterAttributes.strokeColor = new NoColor();
        }
    }

    /**
     * 文字に線が付いているか
     * @param {CharacterAttributes} characterAttributes - 文字の属性
     * @returns {boolean} 線があれば true
     */
    function hasCharacterStroke(characterAttributes) {
        try {
            var strokeColor = characterAttributes.strokeColor;
            return !!strokeColor && strokeColor.typename !== "NoColor";
        } catch (e) {
            return false; /* 読めないのは線がないとき / unreadable means no stroke */
        }
    }

    /**
     * テキストの先頭の文字の塗りと線を読み取る（グラフィックスタイルに含まれないので、いつも個別に入れ替える）。
     * フォントや文字サイズまで入れ替えると、結果が［文字列のみ］とほぼ同じになるので、含めない
     * Font and size stay: swapping them too would look the same as Swap Text Only
     * @param {TextFrame} textFrame - テキスト
     * @returns {{fill: Array, stroke: Array|null}|null} それぞれ [属性名, 値] の配列。線がなければ stroke は null（文字がなければ全体が null）
     */
    function readTextLook(textFrame) {
        if (textFrame.characters.length === 0) return null;
        var characterAttributes = textFrame.characters[0].characterAttributes;
        return {
            fill: readProperties(characterAttributes, ["fillColor"]),
            stroke: hasCharacterStroke(characterAttributes) ? readProperties(characterAttributes, ["strokeColor", "strokeWeight"]) : null
        };
    }

    /**
     * 文字列・見た目・クリップグループの中身の入れ替えと、元に戻す処理を作る。
     * クリップグループを含むものは、中身がまとまりの間を行き来するので、まとまりごと控える（ほかは書き換えるものだけ）
     * 文字列を書き換えると一部の文字だけの書式が失われ、見た目も個別には戻せないので、書き換える前に複製を非表示の一時レイヤーに控え、戻すときは複製と差し替える
     * Rewriting loses mixed formatting and appearance, so keep a duplicate on a hidden layer and put it back on restore
     * @param {Document} doc - 対象のドキュメント
     * @returns {{swapText: Function, swapLook: Function, swapClip: Function, restore: Function, finish: Function}} swapText(unitA, unitB)・swapLook(unitA, unitB)・swapClip(unitA, unitB)＝入れ替える、restore()＝元のオブジェクトに戻し、戻したまとまりの配列を返す、finish()＝控えを消す
     */
    function createContentSwapper(doc) {
        var backups = []; /* { unit, frame, copy, movedX, movedY } */
        var backupLayer = null;

        /* 書き換える前のものを控える。大きさを変えているときは、元の大きさに戻してから複製する / Back up what is about to change, at its original size */
        function backUpUnit(unit, getItems) {
            if (unit.members) {
                for (var m = 0; m < unit.members.length; m++) backUpUnit(unit.members[m], getItems);
                return;
            }
            /* クリップグループを含むなら、まとまりごと控える / units with clip groups are backed up whole */
            var items = getUnitClipFrames(unit).length > 0 ? [unit.item] : getItems(unit), newItems = [], i;
            for (i = 0; i < items.length; i++) {
                if (!hasBackup(items[i])) newItems.push(items[i]);
            }
            if (newItems.length === 0) return;
            var fitScale = unit.fitScale;
            resizeUnit(unit, 1);
            for (i = 0; i < newItems.length; i++) {
                backups.push({
                    unit: unit, frame: newItems[i], copy: newItems[i].duplicate(backupLayer, ElementPlacement.PLACEATEND),
                    movedX: unit.movedX, movedY: unit.movedY
                });
            }
            resizeUnit(unit, fitScale);
        }

        function backUpPair(unitA, unitB, getItems) {
            openBackupLayer();
            try {
                backUpUnit(unitA, getItems);
                backUpUnit(unitB, getItems);
            } finally {
                backupLayer.visible = false;
            }
        }

        function hasBackup(textFrame) {
            for (var i = 0; i < backups.length; i++) {
                if (backups[i].frame === textFrame) return true;
            }
            return false;
        }

        function openBackupLayer() {
            if (backupLayer) {
                backupLayer.visible = true;
                return;
            }
            var activeLayer = doc.activeLayer;
            backupLayer = doc.layers.add();
            backupLayer.name = TEXT_BACKUP_LAYER_NAME;
            doc.activeLayer = activeLayer;
        }

        function removeBackupLayer() {
            if (backupLayer) removeLayersByName(doc, TEXT_BACKUP_LAYER_NAME);
            backupLayer = null;
            backups = [];
        }

        return {
            swapText: function (unitA, unitB) {
                backUpPair(unitA, unitB, getUnitTextFrames);
                exchangeText(unitA, unitB);
            },
            swapLook: function (unitA, unitB) {
                backUpPair(unitA, unitB, getUnitLookItems);
                var itemsA = getUnitLookItems(unitA), itemsB = getUnitLookItems(unitB);
                for (var i = 0; i < itemsA.length; i++) exchangeItemLook(doc, itemsA[i], itemsB[i]);
            },
            swapClip: function (unitA, unitB) {
                backUpPair(unitA, unitB, getUnitClipFrames); /* まとまりごと控える / backs up the whole units */
                var framesA = getUnitClipFrames(unitA), framesB = getUnitClipFrames(unitB);
                for (var i = 0; i < framesA.length; i++) exchangeClipContents(framesA[i], framesB[i]);
            },
            restore: function () {
                var restoredUnits = [];
                if (backupLayer) backupLayer.visible = true;
                for (var i = 0; i < backups.length; i++) {
                    var backup = backups[i];
                    /* 控えたあとに動かした分だけ、複製もずらす（大きさは先に戻しておく） / shift the copy by what the object has moved since the backup */
                    backup.copy.translate(backup.unit.movedX - backup.movedX, -(backup.unit.movedY - backup.movedY));
                    backup.copy.move(backup.frame, ElementPlacement.PLACEBEFORE);
                    if (backup.unit.item === backup.frame) backup.unit.item = backup.copy;
                    backup.frame.remove();
                    backup.unit.textFrames = null;
                    backup.unit.clipFrames = null;
                    if (restoredUnits[restoredUnits.length - 1] !== backup.unit) restoredUnits.push(backup.unit);
                }
                removeBackupLayer();
                return restoredUnits;
            },
            finish: function () {
                removeBackupLayer();
            }
        };
    }

    /**
     * 文字列・見た目が変わったまとまりを測り直す。大きさを合わせるための枠も、変わった分だけ広げる（縮める）ので、倍率は変わらない
     * @param {Object} unit - まとまり
     * @param {Object} view - 模式図の倍率と原点
     * @returns {void}
     */
    function remeasureChangedUnit(unit, view) {
        if (unit.members) {
            for (var m = 0; m < unit.members.length; m++) remeasureChangedUnit(unit.members[m], view);
            return;
        }
        var oldBox = unit.geometricBox;
        remeasureUnit(unit, view);
        var newBox = unit.geometricBox;
        unit.frame = {
            left: unit.frame.left + newBox.left - oldBox.left, top: unit.frame.top + newBox.top - oldBox.top,
            right: unit.frame.right + newBox.right - oldBox.right, bottom: unit.frame.bottom + newBox.bottom - oldBox.bottom
        };
    }

    // =========================================
    // 重なり順の入れ替え / Stacking order
    // =========================================

    /**
     * 重なり順の場所ごとに、中身を入れ替える
     * @param {Object[]} currentUnits - 今その場所にあるまとまり
     * @param {Object[]} newUnits - 新しく入れるまとまり（currentUnits と同じ顔ぶれ）
     * @returns {boolean} 入れ替えたら true。異なるレイヤーやグループへ移ることになるものがあれば、何もせずに false
     */
    function exchangeDepth(currentUnits, newUnits) {
        var places = [], i;
        for (i = 0; i < currentUnits.length; i++) {
            if (currentUnits[i] !== newUnits[i]) places.push(i);
        }
        if (places.length === 0) return false;
        for (i = 0; i < places.length; i++) {
            if (currentUnits[places[i]].item.parent !== newUnits[places[i]].item.parent) return false;
        }
        /* 今の場所に目印を置いてから、それぞれを目印の位置へ移す / mark every place first, then move the objects to the marks */
        var marks = [];
        try {
            for (i = 0; i < places.length; i++) {
                var placedItem = currentUnits[places[i]].item;
                marks.push(placedItem.parent.pathItems.add());
                marks[i].move(placedItem, ElementPlacement.PLACEBEFORE);
            }
            for (i = 0; i < places.length; i++) newUnits[places[i]].item.move(marks[i], ElementPlacement.PLACEBEFORE);
        } finally {
            for (i = 0; i < marks.length; i++) marks[i].remove();
        }
        return true;
    }

    /**
     * 文字列が変わったまとまりの、境界と模式図の部品を測り直す（行・列は中のものすべて）
     * @param {Object} unit - まとまり
     * @param {{scale: number, originX: number, originY: number}} view - 模式図の倍率（px / pt）と原点（px）
     * @returns {void}
     */
    function remeasureUnit(unit, view) {
        if (unit.members) {
            for (var m = 0; m < unit.members.length; m++) remeasureUnit(unit.members[m], view);
            return;
        }
        var geometricBox = getUnitBox(unit.item, false);
        if (!geometricBox) return;
        var isVisibleBoxUsed = unit.box === unit.visibleBox;
        /* 境界と部品は、動かす前の位置で持つ / boxes and shapes are kept at the unmoved position */
        unit.geometricBox = getOffsetBox(geometricBox, -unit.offsetX, -unit.offsetY);
        unit.visibleBox = getOffsetBox(getUnitBox(unit.item, true) || geometricBox, -unit.offsetX, -unit.offsetY);
        unit.box = isVisibleBoxUsed ? unit.visibleBox : unit.geometricBox;
        var shapes = [];
        appendSchematicShapes(unit.item, shapes, { itemCount: 0 });
        eachSchematicOutline(shapes, function (outline) {
            for (var i = 0; i < outline.points.length; i++) {
                outline.points[i] = [
                    view.originX + (outline.points[i][0] - unit.offsetX) * view.scale,
                    view.originY + (-outline.points[i][1] - unit.offsetY) * view.scale
                ];
            }
        });
        unit.shapes = shapes;
        unit.canvasBox = getSchematicCanvasBox(shapes, unit.isGroup);
    }

    // =========================================
    // 選択の表示 / Selection display
    // =========================================

    /**
     * 選択の境界線（パスやアンカーポイントの表示）とバウンディングボックスを、隠す・戻す切り替えを作る。
     * どちらもトグルのコマンドなので、このスクリプトで切り替えたかを覚えておき、変わるときだけ実行する
     * @returns {{setHidden: Function}} setHidden(hidesEdges, hidesBoundingBox)＝true で隠す、false で元に戻す
     */
    function createSelectionDisplaySwitch() {
        var isEdgeToggled = false, isBoxToggled = false;
        /* バウンディングボックスは今の状態を読める。もともと隠してあれば、何もしない
           The bounding box state is readable, so leave it alone when it is already hidden */
        var isBoxShown = app.preferences.getBooleanPreference("showBoundingBox");
        return {
            setHidden: function (hidesEdges, hidesBoundingBox) {
                if (hidesEdges !== isEdgeToggled) {
                    app.executeMenuCommand('edge');
                    isEdgeToggled = hidesEdges;
                }
                if (isBoxShown && hidesBoundingBox !== isBoxToggled) {
                    app.executeMenuCommand('AI Bounding Box Toggle');
                    isBoxToggled = hidesBoundingBox;
                }
            }
        };
    }

    // =========================================
    // アートボード上の枠 / Frame on the artboard
    // =========================================

    /**
     * 模式図でドラッグしているオブジェクトと、まとめた行・列を、最上位の一時レイヤーに描く枠で囲む
     * @param {Document} doc - 対象のドキュメント
     * @param {Object[]} units - まとまり（閉じるときに選択を戻すのに使う）
     * @returns {{update: Function, fadeOut: Function, finish: Function}} update(unit, lineUnits)＝枠を描き直す（unit は赤、lineUnits の残りは K60。null と空の配列で消す）、fadeOut(seconds)＝赤い枠をだんだん薄くする、finish()＝枠を消して選択を戻す
     */
    function createTargetFrame(doc, units) {
        var isDrawn = false, wasUsed = false;
        var targetPath = null; /* 動かすものを囲む赤い枠 / the red frame */
        var targetStyle = { rgb: TARGET_FRAME_RGB, cmyk: TARGET_FRAME_CMYK, width: TARGET_FRAME_STROKE_WIDTH, opacity: TARGET_FRAME_OPACITY };
        var lineStyle = { rgb: LINE_FRAME_RGB, cmyk: LINE_FRAME_CMYK, width: LINE_FRAME_STROKE_WIDTH, opacity: LINE_FRAME_OPACITY };

        /* 枠のレイヤーを名前で探して消す（途中で止まったときの残りも消える） / Remove frame layers by name, leftovers included */
        function clearFrame() {
            removeLayersByName(doc, TARGET_FRAME_LAYER_NAME);
            isDrawn = false;
            targetPath = null;
        }

        function update(unit, lineUnits) {
            var hasFrames = unit !== null || lineUnits.length > 0;
            if (!hasFrames && !isDrawn) return;
            var activeLayer = null;
            /* 枠は目印なので、描けなくても入れ替えは続ける / the frame is only a marker, so a failure must not stop the work */
            try {
                activeLayer = doc.activeLayer;
                if (activeLayer.name === TARGET_FRAME_LAYER_NAME) activeLayer = null;
                clearFrame();
                if (hasFrames) {
                    wasUsed = true;
                    isDrawn = true;
                    var frameLayer = createFrameLayer(doc);
                    for (var i = 0; i < lineUnits.length; i++) {
                        if (lineUnits[i] !== unit) drawUnitFrame(doc, frameLayer, lineUnits[i], lineStyle);
                    }
                    if (unit) targetPath = drawUnitFrame(doc, frameLayer, unit, targetStyle);
                    frameLayer.printable = false;
                    frameLayer.locked = true;
                }
            } catch (e) {
                $.writeln("SwapObjectsByDragging frame: " + e);
            }
            try { if (activeLayer) doc.activeLayer = activeLayer; } catch (e) { /* 戻せなくても続ける / keep going */ }
            app.redraw();
        }

        /* 赤い枠を、seconds 秒かけてだんだん薄くする。描き直しが遅くても時間が延びないよう、経過時間から濃さを決める
           Fade the red frame out. The opacity follows the elapsed time, so slow redraws do not stretch the fade */
        function fadeOut(seconds) {
            if (!targetPath || seconds <= 0) return;
            try {
                targetPath.layer.locked = false;
                var startTime = new Date().getTime();
                var progress = 0;
                while (progress < 1) {
                    $.sleep(FRAME_FADE_INTERVAL);
                    progress = Math.min(1, (new Date().getTime() - startTime) / (seconds * 1000));
                    targetPath.opacity = targetStyle.opacity * (1 - progress);
                    app.redraw();
                }
            } catch (e) {
                /* 薄くできなくても、このあと枠ごと消える / the frame is removed afterwards anyway */
                $.writeln("SwapObjectsByDragging fade: " + e);
            }
        }

        function finish() {
            if (!wasUsed) return;
            update(null, []);
            selectUnits(doc, units);
        }

        return { update: update, fadeOut: fadeOut, finish: finish };
    }

    /**
     * 名前が同じレイヤーをすべて消す
     * @param {Document} doc - 対象のドキュメント
     * @param {string} layerName - レイヤーの名前
     * @returns {void}
     */
    function removeLayersByName(doc, layerName) {
        for (var i = doc.layers.length - 1; i >= 0; i--) {
            if (doc.layers[i].name !== layerName) continue;
            doc.layers[i].locked = false;
            doc.layers[i].visible = true;
            doc.layers[i].remove();
        }
    }

    /**
     * まとまりの実物を選択し直す（レイヤーの追加・削除で選択が外れることがあるため）
     * @param {Document} doc - 対象のドキュメント
     * @param {Object[]} units - まとまり（背面→前面の順）
     * @returns {void}
     */
    function selectUnits(doc, units) {
        var selectedItems = [];
        for (var i = units.length - 1; i >= 0; i--) selectedItems.push(units[i].item);
        try { doc.selection = selectedItems; } catch (e) { $.writeln("SwapObjectsByDragging selection: " + e); }
    }

    /**
     * まとまりの実物の境界を返す（行・列は、中のものをすべて合わせる）
     * @param {Object} unit - まとまり
     * @returns {number[]|null} [左, 上, 右, 下]（pt、上向きが正）。測れなければ null
     */
    function getActualBounds(unit) {
        if (!unit.members) return getClipAwareBounds(unit.item, true);
        var unionBounds = null;
        for (var i = 0; i < unit.members.length; i++) {
            var bounds = getClipAwareBounds(unit.members[i].item, true);
            if (!bounds) continue;
            unionBounds = unionBounds ? [
                Math.min(unionBounds[0], bounds[0]), Math.max(unionBounds[1], bounds[1]),
                Math.max(unionBounds[2], bounds[2]), Math.min(unionBounds[3], bounds[3])
            ] : [bounds[0], bounds[1], bounds[2], bounds[3]];
        }
        return unionBounds;
    }

    /**
     * 枠を描く一時レイヤーを、最上位に作る
     * @param {Document} doc - 対象のドキュメント
     * @returns {Layer} レイヤー
     */
    function createFrameLayer(doc) {
        var frameLayer = doc.layers.add();
        frameLayer.name = TARGET_FRAME_LAYER_NAME;
        frameLayer.zOrder(ZOrderMethod.BRINGTOFRONT);
        return frameLayer;
    }

    /**
     * まとまりの実物を囲む枠を描く
     * @param {Document} doc - 対象のドキュメント
     * @param {Layer} frameLayer - 描く先のレイヤー
     * @param {Object} unit - まとまり
     * @param {{rgb: number[], cmyk: number[], width: number, opacity: number}} frameStyle - 枠の見た目
     * @returns {PathItem|null} 枠。測れなければ null
     */
    function drawUnitFrame(doc, frameLayer, unit, frameStyle) {
        var frameBounds = getActualBounds(unit);
        if (!frameBounds) return null;
        var framePath = frameLayer.pathItems.rectangle(frameBounds[1], frameBounds[0], frameBounds[2] - frameBounds[0], frameBounds[1] - frameBounds[3]);
        framePath.filled = false;
        framePath.stroked = true;
        framePath.strokeColor = createFrameColor(doc, frameStyle);
        framePath.strokeWidth = frameStyle.width;
        framePath.strokeDashes = [];
        framePath.opacity = frameStyle.opacity;
        return framePath;
    }

    /**
     * 枠の線の色を、ドキュメントのカラーモードに合わせて作る
     * @param {Document} doc - 対象のドキュメント
     * @param {{rgb: number[], cmyk: number[]}} frameStyle - 枠の見た目
     * @returns {CMYKColor|RGBColor} 線の色
     */
    function createFrameColor(doc, frameStyle) {
        if (doc.documentColorSpace === DocumentColorSpace.CMYK) {
            var cmykColor = new CMYKColor();
            cmykColor.cyan = frameStyle.cmyk[0];
            cmykColor.magenta = frameStyle.cmyk[1];
            cmykColor.yellow = frameStyle.cmyk[2];
            cmykColor.black = frameStyle.cmyk[3];
            return cmykColor;
        }
        var rgbColor = new RGBColor();
        rgbColor.red = frameStyle.rgb[0];
        rgbColor.green = frameStyle.rgb[1];
        rgbColor.blue = frameStyle.rgb[2];
        return rgbColor;
    }

    // =========================================
    // ダイアログ / Dialog
    // =========================================

    // キーボードショートカット（再利用パーツ） / Keyboard shortcuts (reusable)

    /* 入力中はショートカットを止めるコントロールの種類 / Control types that swallow keys while focused */
    var KEY_SHORTCUT_TYPING_TYPES = { edittext: true, dropdownlist: true, listbox: true };

    /* 修飾キーの並び順（キーの表記をそろえる）/ Canonical order of modifiers in a key spec */
    var KEY_SHORTCUT_MODIFIERS = ["SHIFT", "ALT", "CMD"];

    /* 修飾キーの別名 / Aliases accepted for the modifiers */
    var KEY_SHORTCUT_MODIFIER_ALIASES = {
        SHIFT: "SHIFT",
        ALT: "ALT", OPTION: "ALT", OPT: "ALT",
        CMD: "CMD", COMMAND: "CMD", META: "CMD", CTRL: "CMD", CONTROL: "CMD"
    };

    /**
     * キーの指定（"Shift+R" など）を、照合用の表記（"SHIFT+R"）にそろえる
     * @param {string} keySpec - キーの指定。修飾キーは "Shift+" / "Alt+" / "Cmd+" を前に付ける
     * @returns {string} 照合用の表記（大文字、修飾キーは SHIFT → ALT → CMD の順）
     */
    function normalizeKeyShortcutSpec(keySpec) {
        var specParts = String(keySpec).split("+");
        var baseKey = specParts.pop().toUpperCase();
        var modifierFlags = {};
        for (var i = 0; i < specParts.length; i++) {
            var modifierName = KEY_SHORTCUT_MODIFIER_ALIASES[specParts[i].toUpperCase()];
            if (modifierName) modifierFlags[modifierName] = true;
        }
        return buildKeyShortcutSpec(modifierFlags, baseKey);
    }

    /**
     * 修飾キーの状態とキー名から照合用の表記を組み立てる
     * @param {Object} modifierFlags - { SHIFT: true, ALT: true, CMD: true } のうち押されているもの
     * @param {string} baseKey - 大文字のキー名
     * @returns {string} 照合用の表記
     */
    function buildKeyShortcutSpec(modifierFlags, baseKey) {
        var specText = "";
        for (var i = 0; i < KEY_SHORTCUT_MODIFIERS.length; i++) {
            if (modifierFlags[KEY_SHORTCUT_MODIFIERS[i]]) specText += KEY_SHORTCUT_MODIFIERS[i] + "+";
        }
        return specText + baseKey;
    }

    /**
     * keydown イベントから照合用の表記を作る。修飾キーはイベントと keyboardState の両方を見る
     * @param {Object} keyEvent - keydown イベント
     * @returns {string} 照合用の表記。キー名が無いときは空文字
     */
    function readKeyShortcutSpec(keyEvent) {
        if (!keyEvent || !keyEvent.keyName) return "";
        var keyboardState = {};
        try { keyboardState = ScriptUI.environment.keyboardState; } catch (e) { }
        var modifierFlags = {
            SHIFT: !!(keyEvent.shiftKey || keyboardState.shiftKey),
            ALT: !!(keyEvent.altKey || keyboardState.altKey),
            CMD: !!(keyEvent.metaKey || keyEvent.ctrlKey || keyboardState.metaKey || keyboardState.ctrlKey)
        };
        return buildKeyShortcutSpec(modifierFlags, String(keyEvent.keyName).toUpperCase());
    }

    /**
     * コントロールが押せる状態か（自分と親がすべて有効で表示中か）を返す
     * @param {Object} control - コントロール
     * @returns {boolean} 押せるなら true
     */
    function isKeyShortcutControlUsable(control) {
        for (var node = control; node; node = node.parent) {
            if (node.enabled === false) return false;
            /* モーダルのダイアログは表示中も visible が false なので、ウィンドウ自体の visible は見ない
               A modal dialog reports visible=false even while shown, so ignore it on the window itself */
            var isWindow = node.type === "dialog" || node.type === "palette" || node.type === "window";
            if (!isWindow && node.visible === false) return false;
        }
        return true;
    }

    /**
     * キーを受けたコントロールが、文字を入力する欄か
     * @param {Object} focusedControl - イベントの発生元
     * @param {Object[]} numericFields - 数値だけの欄（ショートカットを効かせる）
     * @returns {boolean} 入力中としてショートカットを止めるなら true
     */
    function isKeyShortcutTypingTarget(focusedControl, numericFields) {
        if (!focusedControl || !KEY_SHORTCUT_TYPING_TYPES[focusedControl.type]) return false;
        for (var i = 0; i < numericFields.length; i++) {
            if (numericFields[i] === focusedControl) return false;
        }
        return true;
    }

    /**
     * コントロールをクリックしたときと同じ動作をする
     * ラジオは同じ親のラジオを外して選び、チェックボックスは反転してから onClick を呼ぶ
     * @param {Object} control - ラジオボタン・チェックボックス・ボタンなど
     * @returns {void}
     */
    function pressKeyShortcutControl(control) {
        if (control.type === "radiobutton") {
            /* 同じ親の直下だけが排他になるので、クリックと同じく兄弟を外す / Clear siblings like a click would */
            var siblings = control.parent ? control.parent.children : [];
            for (var i = 0; i < siblings.length; i++) {
                if (siblings[i] !== control && siblings[i].type === "radiobutton") siblings[i].value = false;
            }
            control.value = true;
        } else if (control.type === "checkbox") {
            control.value = !control.value;
        }
        if (typeof control.onClick === "function") {
            control.onClick.call(control);
        } else if (control.type === "button" && typeof control.notify === "function") {
            /* onClick の無い OK・キャンセルは notify で既定の動作（閉じる）を起こす / Let default buttons close the dialog */
            control.notify("onClick");
        }
    }

    /**
     * 1つのショートカットを実行する
     * @param {Object|Function} shortcutTarget - コントロール、または関数
     * @param {Object} keyEvent - keydown イベント
     * @returns {boolean} キーを使ったなら true（false なら文字をそのまま通す）
     */
    function runKeyShortcutTarget(shortcutTarget, keyEvent) {
        var targetControl = shortcutTarget;
        if (typeof shortcutTarget === "function") {
            var runResult = shortcutTarget(keyEvent);
            if (runResult === false || runResult === null) return false;
            if (!runResult || typeof runResult !== "object" || !runResult.type) return true;
            targetControl = runResult;
        }
        /* 無効なコントロールのキーも使ったことにして、数値欄へ文字を入れない / Consume the key even when disabled */
        if (isKeyShortcutControlUsable(targetControl)) pressKeyShortcutControl(targetControl);
        return true;
    }

    /**
     * キーの指定に修飾キーの表示名を当てて、ツールチップ用の表記にする
     * @param {string} normalizedSpec - 照合用の表記（"SHIFT+R" など）
     * @returns {string} 表示用の表記（"Shift+R" など）
     */
    function formatKeyShortcutLabel(normalizedSpec) {
        var isMac = ($.os.indexOf("Mac") === 0);
        var displayNames = { SHIFT: "Shift", ALT: isMac ? "Option" : "Alt", CMD: isMac ? "Cmd" : "Ctrl" };
        var specParts = normalizedSpec.split("+");
        var baseKey = specParts.pop();
        var labelText = "";
        for (var i = 0; i < specParts.length; i++) labelText += displayNames[specParts[i]] + "+";
        if (baseKey.length > 1) baseKey = baseKey.charAt(0) + baseKey.substring(1).toLowerCase();
        return labelText + baseKey;
    }

    /**
     * コントロールのツールチップの末尾にキーを足す（すでに書いてあれば足さない）
     * @param {Object} control - コントロール
     * @param {string} normalizedSpec - 照合用の表記
     * @returns {void}
     */
    function appendKeyShortcutToTip(control, normalizedSpec) {
        var keyLabel = formatKeyShortcutLabel(normalizedSpec);
        var currentTip = control.helpTip ? String(control.helpTip) : "";
        if (currentTip.indexOf("（" + keyLabel) >= 0 || currentTip.indexOf("(" + keyLabel) >= 0) return;
        var keySuffix = (uiLang === "ja") ? "（" + keyLabel + "）" : " (" + keyLabel + ")";
        control.helpTip = currentTip ? currentTip + keySuffix : keyLabel;
    }

    /**
     * ダイアログ・パレットに文字キーのショートカットを付ける
     * @param {Window} targetWindow - キーを受けるダイアログ・パレット
     * @param {Object} shortcutMap - { "L": ラジオ, "Shift+R": ボタン, "G": 関数, "Escape": { target: 関数, inFields: true } }
     * @param {Object} [shortcutOptions] - numericFields（数値だけの欄の配列）/ afterKey（キーを使ったあとに呼ぶ関数）/ showInTip（ツールチップにキーを足す）
     * @returns {Object} 照合用の表記 → { target, inFields } の表（テスト・デバッグ用）
     */
    function addKeyShortcuts(targetWindow, shortcutMap, shortcutOptions) {
        var shortcutSettings = shortcutOptions || {};
        var numericFields = shortcutSettings.numericFields || [];
        var bindingTable = {};

        for (var keySpec in shortcutMap) {
            if (!shortcutMap.hasOwnProperty(keySpec)) continue;
            var mapEntry = shortcutMap[keySpec];
            if (!mapEntry) continue;
            var isWrapped = (typeof mapEntry === "object" && !mapEntry.type && mapEntry.target);
            var normalizedSpec = normalizeKeyShortcutSpec(keySpec);
            bindingTable[normalizedSpec] = {
                target: isWrapped ? mapEntry.target : mapEntry,
                inFields: !!(isWrapped && mapEntry.inFields)
            };
            var tipControl = bindingTable[normalizedSpec].target;
            if (shortcutSettings.showInTip && typeof tipControl === "object" && tipControl.type) {
                appendKeyShortcutToTip(tipControl, normalizedSpec);
            }
        }

        /* キャプチャで受けて、数値欄に文字が入る前に止める / Capture phase keeps the letter out of numeric fields */
        targetWindow.addEventListener("keydown", function (keyEvent) {
            var binding = bindingTable[readKeyShortcutSpec(keyEvent)];
            if (!binding) return;
            if (!binding.inFields && isKeyShortcutTypingTarget(keyEvent.target, numericFields)) return;
            if (!runKeyShortcutTarget(binding.target, keyEvent)) return;
            if (keyEvent.preventDefault) keyEvent.preventDefault();
            if (typeof shortcutSettings.afterKey === "function") shortcutSettings.afterKey(keyEvent);
        }, true);

        return bindingTable;
    }

    // キーボードショートカット（再利用パーツ）ここまで / End of the reusable keyboard shortcuts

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

    // アイコンのボタン（再利用パーツ） / Icon buttons (reusable)

    var ICON_BUTTON_SIZE = [24, 22]; /* 既定の大きさ / default size */
    var ICON_BUTTON_UI_DARK = isDarkUI();
    var ICON_BUTTON_COLOR     = ICON_BUTTON_UI_DARK ? [1, 1, 1, 1]    : [0, 0, 0, 0.70]; /* 絵の色 / icon color */
    var ICON_BUTTON_DIM_COLOR = ICON_BUTTON_UI_DARK ? [1, 1, 1, 0.20] : [0, 0, 0, 0.25]; /* 無効時の色 / color when disabled */

    /**
     * onDraw で絵を描くアイコンのボタンを追加する。押すと onClick を呼ぶ（無効の間は押せず、薄く描く）
     * @param {Group} parent - 追加先
     * @param {number[]} iconSize - [幅, 高さ]
     * @param {Function} drawIcon - 絵を描く関数 (iconGraphics, iconWidth, iconHeight, iconColor)
     * @returns {Group} アイコン
     */
    function addIconButton(parent, iconSize, drawIcon) {
        var iconButton = parent.add("group");
        iconButton.preferredSize = iconSize;
        iconButton.minimumSize = iconSize;
        iconButton.maximumSize = iconSize;
        iconButton.onDraw = function () {
            var iconColor = isIconButtonEnabledInTree(iconButton) ? ICON_BUTTON_COLOR : ICON_BUTTON_DIM_COLOR;
            drawIcon(iconButton.graphics, iconSize[0], iconSize[1], iconColor);
        };
        iconButton.addEventListener("mousedown", function () {
            if (!isIconButtonEnabledInTree(iconButton)) return;
            if (typeof iconButton.onClick === "function") iconButton.onClick();
        });
        return iconButton;
    }

    /**
     * アイコンのボタンの有効／無効を切り替えて描き直す（変わらないときは描き直さない）
     * @param {Group} iconButton - addIconButton() で作ったアイコン
     * @param {boolean} isEnabled - 有効にするなら true
     * @returns {void}
     */
    function setIconButtonEnabled(iconButton, isEnabled) {
        if (iconButton.enabled === isEnabled) return;
        iconButton.enabled = isEnabled;
        /* group には notify() が無いため、隠して再表示して描き直させる / groups have no notify(), so hide and show to repaint */
        iconButton.hide();
        iconButton.show();
    }

    /**
     * コントロールと親がすべて有効かを判定する（親の無効化は子の enabled に出ないため、親もたどる）
     * @param {Object} control - 判定するコントロール
     * @returns {boolean} すべて有効なら true
     */
    function isIconButtonEnabledInTree(control) {
        for (var node = control; node; node = node.parent) {
            if (!node.enabled) return false;
        }
        return true;
    }

    /**
     * 絵の座標の長方形の並びを、縦横比を保って中央に置いて塗る（ScriptUI は多角形を塗れないため、斜めも長方形の並びで描く）
     * @param {ScriptUIGraphics} iconGraphics - 描画先
     * @param {number} iconWidth - アイコンの幅
     * @param {number} iconHeight - アイコンの高さ
     * @param {number[]} designSize - 絵の [幅, 高さ]
     * @param {number[][]} designRects - 長方形 [左, 上, 右, 下] の並び
     * @param {number[]} iconColor - [r, g, b, a]
     * @returns {void}
     */
    function fillIconButtonRects(iconGraphics, iconWidth, iconHeight, designSize, designRects, iconColor) {
        var iconScale = Math.min(iconWidth / designSize[0], iconHeight / designSize[1]);
        var originX = (iconWidth - designSize[0] * iconScale) / 2;
        var originY = (iconHeight - designSize[1] * iconScale) / 2;
        iconGraphics.newPath();
        for (var i = 0; i < designRects.length; i++) {
            var designRect = designRects[i];
            if (designRect[2] <= designRect[0] || designRect[3] <= designRect[1]) continue;
            iconGraphics.rectPath(originX + designRect[0] * iconScale, originY + designRect[1] * iconScale,
                (designRect[2] - designRect[0]) * iconScale, (designRect[3] - designRect[1]) * iconScale);
        }
        iconGraphics.fillPath(iconGraphics.newBrush(iconGraphics.BrushType.SOLID_COLOR, iconColor));
    }

    /**
     * 保存アイコン（トレイに下向きの矢印）を描く。1223×993 の絵。
     * 矢じりとトレイの V 字の切り欠きは細い長方形を並べ、トレイの四角い穴は塗らずに残す
     * @param {ScriptUIGraphics} iconGraphics - 描画先
     * @param {number} iconWidth - アイコンの幅
     * @param {number} iconHeight - アイコンの高さ
     * @param {number[]} iconColor - [r, g, b, a]
     * @returns {void}
     */
    function drawSaveIcon(iconGraphics, iconWidth, iconHeight, iconColor) {
        var designWidth = 1223;
        var trayHole = [78, 688, 230, 840]; /* トレイの四角い穴 [左, 上, 右, 下] / the tray's square hole */
        var sliceCount = 16;
        var designRects = [[535, 0, 688, 383]]; /* 矢印の軸 / arrow shaft */
        var k;

        /** 穴と重なる部分を除いて長方形を足す / add a rectangle minus the tray hole */
        function addTrayRect(left, top, right, bottom) {
            if (right <= trayHole[0] || left >= trayHole[2] || bottom <= trayHole[1] || top >= trayHole[3]) {
                designRects.push([left, top, right, bottom]);
                return;
            }
            designRects.push([left, top, right, trayHole[1]], [left, trayHole[3], right, bottom],
                [left, Math.max(top, trayHole[1]), trayHole[0], Math.min(bottom, trayHole[3])],
                [trayHole[2], Math.max(top, trayHole[1]), right, Math.min(bottom, trayHole[3])]);
        }

        /* 下向きの矢じり（上の付け根から先端へ細っていく）/ the downward head */
        for (k = 0; k < sliceCount; k++) {
            var headHalf = 251 * (1 - (k + 0.5) / sliceCount);
            var headTop = 383 + (703 - 383) * k / sliceCount;
            designRects.push([612 - headHalf, headTop, 612 + headHalf, headTop + (703 - 383) / sliceCount]);
        }
        /* トレイ：上辺に V 字の切り欠き（幅 458 から下へ細り、856 で閉じる）/ tray with a V notch along the top */
        for (k = 0; k < sliceCount; k++) {
            var notchTop = 612 + (856 - 612) * k / sliceCount;
            var notchBottom = notchTop + (856 - 612) / sliceCount;
            var notchHalf = 229 * (1 - (k + 0.5) / sliceCount);
            addTrayRect(0, notchTop, 612 - notchHalf, notchBottom);
            addTrayRect(612 + notchHalf, notchTop, designWidth, notchBottom);
        }
        addTrayRect(0, 856, designWidth, 993);
        fillIconButtonRects(iconGraphics, iconWidth, iconHeight, [designWidth, 993], designRects, iconColor);
    }

    /**
     * 削除アイコン（ゴミ箱）を描く。756×825 の絵
     * @param {ScriptUIGraphics} iconGraphics - 描画先
     * @param {number} iconWidth - アイコンの幅
     * @param {number} iconHeight - アイコンの高さ
     * @param {number[]} iconColor - [r, g, b, a]
     * @returns {void}
     */
    function drawTrashIcon(iconGraphics, iconWidth, iconHeight, iconColor) {
        fillIconButtonRects(iconGraphics, iconWidth, iconHeight, [756, 825], [
            [206, 0, 550, 70], [206, 70, 275, 137], [481, 70, 550, 137],     /* 取っ手 / handle */
            [0, 137, 756, 207],                                               /* ふた / lid */
            [69, 207, 138, 825], [618, 207, 688, 825], [138, 756, 618, 825], /* 本体 / body */
            [206, 275, 275, 687], [343, 275, 413, 687], [481, 275, 550, 687] /* 縦の線 / ribs */
        ], iconColor);
    }

    /**
     * 自動計算アイコン（魔法の杖と3つのきらめき）を描く。24×22 の絵を、縦横比を保って中央に置く。
     * 行数・列数や比率など、値を自動で求める［自動］ボタンの代わりに使う
     * @param {ScriptUIGraphics} iconGraphics - 描画先
     * @param {number} iconWidth - アイコンの幅
     * @param {number} iconHeight - アイコンの高さ
     * @param {number[]} iconColor - [r, g, b, a]
     * @returns {void}
     */
    function drawAutoIcon(iconGraphics, iconWidth, iconHeight, iconColor) {
        var iconScale = Math.min(iconWidth / 24, iconHeight / 22);
        var originX = (iconWidth - 24 * iconScale) / 2;
        var originY = (iconHeight - 22 * iconScale) / 2;

        /** 絵の座標で線を1本引く / stroke one line in design coordinates */
        function strokeLine(x1, y1, x2, y2, lineWidth) {
            iconGraphics.newPath();
            iconGraphics.moveTo(originX + x1 * iconScale, originY + y1 * iconScale);
            iconGraphics.lineTo(originX + x2 * iconScale, originY + y2 * iconScale);
            iconGraphics.strokePath(iconGraphics.newPen(iconGraphics.PenType.SOLID_COLOR, iconColor, lineWidth * iconScale));
        }

        /** 十字のきらめきを描く / draw a cross-shaped sparkle */
        function drawSparkle(centerX, centerY, radius) {
            strokeLine(centerX - radius, centerY, centerX + radius, centerY, 1.2);
            strokeLine(centerX, centerY - radius, centerX, centerY + radius, 1.2);
        }

        strokeLine(4, 19, 14, 9, 2.2);     /* 杖 / wand */
        strokeLine(14, 9, 16.5, 6.5, 3.2); /* 杖の先 / wand tip */
        drawSparkle(18.5, 12.5, 2.5);
        drawSparkle(9, 5, 2.5);
        drawSparkle(20, 3.5, 1.8);
    }

    // アイコンのボタン（再利用パーツ）ここまで / End of the reusable icon buttons

    var GEAR_TOOTH_COUNT = 8;          /* 歯車の歯の数 / number of gear teeth */
    var GEAR_RADII = [8.5, 6.3, 2.8];  /* 歯車の半径 [歯の先, 歯の根元, 中央の穴]（px） / radii: tooth tip, tooth base, center hole */
    var GEAR_STROKE_WIDTH = 1.3;       /* 歯車の線幅（px） / stroke width of the gear */

    /**
     * 歯車のアイコンを線で描く（設定）
     * @param {ScriptUIGraphics} iconGraphics - 描画先
     * @param {number} iconWidth - アイコンの幅
     * @param {number} iconHeight - アイコンの高さ
     * @param {number[]} iconColor - [r, g, b, a]
     * @returns {void}
     */
    function drawGearIcon(iconGraphics, iconWidth, iconHeight, iconColor) {
        var centerX = iconWidth / 2, centerY = iconHeight / 2;
        var toothAngle = Math.PI * 2 / GEAR_TOOTH_COUNT;
        /* 歯1つ分の4点 [角度（歯の間隔に対する割合）, 半径] / four points per tooth: angle as a share of the pitch, and radius */
        var toothPoints = [[-0.3, GEAR_RADII[1]], [-0.17, GEAR_RADII[0]], [0.17, GEAR_RADII[0]], [0.3, GEAR_RADII[1]]];
        var gearPen = iconGraphics.newPen(iconGraphics.PenType.SOLID_COLOR, iconColor, GEAR_STROKE_WIDTH);

        /* 歯車の上の点を返す（最初の歯は真上） / A point on the gear; the first tooth points up */
        function getGearPoint(pointIndex) {
            var toothIndex = Math.floor(pointIndex / toothPoints.length);
            var toothPoint = toothPoints[pointIndex % toothPoints.length];
            var angle = (toothIndex + toothPoint[0]) * toothAngle - Math.PI / 2;
            return [centerX + Math.cos(angle) * toothPoint[1], centerY + Math.sin(angle) * toothPoint[1]];
        }

        iconGraphics.newPath();
        var startPoint = getGearPoint(0);
        iconGraphics.moveTo(startPoint[0], startPoint[1]);
        /* 閉じ目の角が欠けないように、2点目まで重ねて描く / overlap the first segment so the closing corner is not notched */
        for (var i = 1; i <= GEAR_TOOTH_COUNT * toothPoints.length + 1; i++) {
            var gearPoint = getGearPoint(i);
            iconGraphics.lineTo(gearPoint[0], gearPoint[1]);
        }
        iconGraphics.strokePath(gearPen);
        iconGraphics.newPath();
        iconGraphics.ellipsePath(centerX - GEAR_RADII[2], centerY - GEAR_RADII[2], GEAR_RADII[2] * 2, GEAR_RADII[2] * 2);
        iconGraphics.strokePath(gearPen);
    }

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

    /**
     * 位置の基準を選ぶパネルを加える。変えるたびに、今の並び順のまま実物の位置を直す。
     * 格子では、間隔と基準点の設定を使わず、書き換えもしない（基準点は元のそろえ方から決める）
     * @param {Window|Group} parent - 追加先
     * @param {Object} arrangement - 並び
     * @param {Object} dialogSettings - 保存する設定（keepsGaps・anchorIndex・usesVisibleBounds を書き換える）
     * @param {Function} onChange - 実物を動かしたあとに呼ぶ関数
     * @returns {Function} 並びの種類が変わったあとに呼び、欄と置き場所を合わせ直す関数（実物は動かさない）
     */
    function addPositionReferencePanel(parent, arrangement, dialogSettings, onChange) {
        var isGrid = arrangement.kind === "grid";
        var keepsGaps = !isGrid && dialogSettings.keepsGaps;
        var gridAnchorIndex = arrangement.defaultAnchor;
        var anchorIndex = isGrid ? gridAnchorIndex : resolveAnchorWidgetIndex(dialogSettings.anchorIndex);
        var referencePanel = parent.add("panel", undefined, getLabel("panel.positionReference"));
        setupPanel(referencePanel);
        /* 英語など中身が長いときは、中身の幅まで広がる / longer contents widen it */
        referencePanel.alignment = ["fill", "top"];
        referencePanel.minimumSize.width = REFERENCE_PANEL_MIN_WIDTH;
        var referenceRow = referencePanel.add("group");
        setupRow(referenceRow, "left", 24);
        var radioGroup = referenceRow.add("group");
        radioGroup.orientation = "column";
        radioGroup.alignChildren = ["left", "center"];
        var keepGapsRadio = radioGroup.add("radiobutton", undefined, getLabel("radio.keepGaps"));
        keepGapsRadio.helpTip = getLabel("tooltip.keepGaps");
        keepGapsRadio.enabled = !isGrid;
        keepGapsRadio.value = keepsGaps;
        var useAnchorRadio = radioGroup.add("radiobutton", undefined, getLabel("radio.useAnchor"));
        useAnchorRadio.helpTip = getLabel("tooltip.useAnchor");
        useAnchorRadio.value = !keepsGaps;
        /* 基準点は間隔を保つときは未選択にし、クリックしたら［基準点を保つ］に切り替える
           No cell is selected while keeping gaps; clicking a cell switches to the reference point */
        var anchorWidget = addAnchorWidget(referenceRow, keepsGaps ? ANCHOR_WIDGET_NONE : anchorIndex, function (clickedIndex) {
            anchorIndex = clickedIndex;
            keepGapsRadio.value = false;
            useAnchorRadio.value = true;
            applyReference();
        }, { allowNone: true });
        anchorWidget.helpTip = getLabel("tooltip.anchor");
        /* チェックボックスの文は折り返せないので、補足は下の行に分ける / checkbox labels do not wrap, so the note goes on its own line */
        var visibleBoundsGroup = referencePanel.add("group");
        visibleBoundsGroup.orientation = "column";
        visibleBoundsGroup.alignChildren = ["left", "top"];
        visibleBoundsGroup.spacing = 2;
        var visibleBoundsCheckbox = visibleBoundsGroup.add("checkbox", undefined, getLabel("checkbox.useVisibleBounds"));
        var noteGroup = visibleBoundsGroup.add("group");
        noteGroup.margins = [CHECKBOX_NOTE_INDENT, 0, 0, 0];
        noteGroup.add("statictext", undefined, getLabel("text.visibleBoundsNote")).helpTip = getLabel("tooltip.useVisibleBounds");
        visibleBoundsCheckbox.helpTip = getLabel("tooltip.useVisibleBounds");
        visibleBoundsCheckbox.value = dialogSettings.usesVisibleBounds;

        /* 画面の値で計算し直す / Recalculate from the current values */
        function updateReference() {
            setPositionReference(arrangement, keepGapsRadio.value, anchorIndex, visibleBoundsCheckbox.value === true);
            dialogSettings.usesVisibleBounds = visibleBoundsCheckbox.value === true;
            if (isGrid) {
                gridAnchorIndex = anchorIndex;
                return;
            }
            dialogSettings.keepsGaps = keepGapsRadio.value === true;
            dialogSettings.anchorIndex = anchorIndex;
        }

        /* 計算し直して、実物を動かす / Recalculate and move the objects */
        function applyReference() {
            updateReference();
            applyOrder(arrangement, arrangement.units);
            onChange();
        }

        keepGapsRadio.onClick = function () {
            setAnchorWidgetValue(anchorWidget, ANCHOR_WIDGET_NONE);
            applyReference();
        };
        useAnchorRadio.onClick = function () {
            setAnchorWidgetValue(anchorWidget, anchorIndex);
            applyReference();
        };
        visibleBoundsCheckbox.onClick = applyReference;
        /* 表示前のチェックボックスの値は読み戻せないことがあるので、設定の値で始める / a checkbox may not read back before the dialog is shown */
        setPositionReference(arrangement, keepsGaps, anchorIndex, dialogSettings.usesVisibleBounds);

        return function () {
            isGrid = arrangement.kind === "grid";
            keepsGaps = !isGrid && dialogSettings.keepsGaps;
            anchorIndex = isGrid ? gridAnchorIndex : resolveAnchorWidgetIndex(dialogSettings.anchorIndex);
            keepGapsRadio.enabled = !isGrid;
            keepGapsRadio.value = keepsGaps;
            useAnchorRadio.value = !keepsGaps;
            setAnchorWidgetValue(anchorWidget, keepsGaps ? ANCHOR_WIDGET_NONE : anchorIndex);
            setPositionReference(arrangement, keepsGaps, anchorIndex, dialogSettings.usesVisibleBounds);
        };
    }

    /**
     * 並び順をまとめて変えるボタン（繰り上げ・逆順・転置）を縦に並べた、［並び順］パネルを足す
     * @param {Group} parent - 追加先
     * @param {Object} arrangement - 並び
     * @param {Function|null} onTranspose - ［転置］で呼ぶ関数。null なら選べなくする
     * @param {Function} onReorder - 新しい並び順を渡して呼ぶ関数
     * @returns {Button} ［転置］のボタン（固定した図形があるときに、呼び出し側が選べなくする）
     */
    function addOrderPanel(parent, arrangement, onTranspose, onReorder) {
        var orderPanel = parent.add("panel", undefined, getLabel("panel.order"));
        setupPanel(orderPanel);
        orderPanel.alignment = ["fill", "top"];
        var orderColumn = orderPanel.add("group");
        orderColumn.orientation = "column";
        orderColumn.alignment = ["left", "top"]; /* パネルの幅いっぱいには広げない / do not stretch to the panel width */
        orderColumn.alignChildren = ["fill", "top"];
        orderColumn.preferredSize.width = ORDER_BUTTON_WIDTH;
        orderColumn.spacing = BUTTON_ROW_SPACING;
        /* 格子では、左から右へ、行の終わりまで来たら次の行へ、の順で繰り上げる。固定したものは飛ばす / in a grid, shift along each row, then on to the next row; pinned units are skipped */
        var shiftButton = orderColumn.add("button", undefined, getLabel("button.shift"));
        shiftButton.helpTip = getLabel("tooltip.shift");
        shiftButton.enabled = arrangement.units.length > 2; /* 2つだけなら［逆順］と同じ結果になる / with two objects it would do the same as Reverse */
        shiftButton.onClick = function () {
            var units = getFreeUnits(arrangement.units);
            if (units.length < 2) return;
            /* option＋クリックは逆向き（末尾を1番目へ） / Option-click shifts the other way: the last object goes first */
            onReorder(placeFreeUnits(arrangement.units, ScriptUI.environment.keyboardState.altKey ?
                [units[units.length - 1]].concat(units.slice(0, -1)) :
                units.slice(1).concat(units[0])));
        };
        var reverseButton = orderColumn.add("button", undefined, getLabel("button.reverse"));
        reverseButton.helpTip = getLabel("tooltip.reverse");
        reverseButton.onClick = function () {
            onReorder(placeFreeUnits(arrangement.units, getFreeUnits(arrangement.units).reverse()));
        };
        var transposeButton = orderColumn.add("button", undefined, getLabel("button.transpose"));
        transposeButton.helpTip = getLabel("tooltip.transpose");
        transposeButton.enabled = onTranspose !== null;
        transposeButton.onClick = onTranspose;
        return transposeButton;
    }

    /**
     * 位置と一緒に変えるもの（大きさ・重なり順）を選ぶパネルを足す
     * @param {Group} parent - 追加先
     * @param {Object} dialogSettings - 保存する設定（fitsFrame・swapsDepth を書き換える）
     * @param {Function} onChange - 切り替えたあとに呼ぶ関数
     * @returns {void}
     */
    function addOptionsPanel(parent, dialogSettings, onChange) {
        var optionsPanel = parent.add("panel", undefined, getLabel("panel.options"));
        setupPanel(optionsPanel, RADIO_COLUMN_SPACING);
        optionsPanel.alignment = ["fill", "top"];
        addOptionCheckbox("fitFrame", "fitsFrame");
        addOptionCheckbox("swapDepth", "swapsDepth");

        function addOptionCheckbox(labelKey, settingKey) {
            var optionCheckbox = optionsPanel.add("checkbox", undefined, getLabel("checkbox." + labelKey));
            optionCheckbox.helpTip = getLabel("tooltip." + labelKey);
            optionCheckbox.value = dialogSettings[settingKey] === true;
            optionCheckbox.onClick = function () {
                dialogSettings[settingKey] = optionCheckbox.value === true;
                onChange();
            };
        }
    }

    /**
     * パネルを縦に積むカラムを足す
     * @param {Group} parent - 追加先（カラムを横に並べるグループ）
     * @returns {Group} カラム
     */
    function addOptionColumn(parent) {
        var optionColumn = parent.add("group");
        optionColumn.orientation = "column";
        optionColumn.alignChildren = ["fill", "top"];
        optionColumn.spacing = WINDOW_SPACING;
        return optionColumn;
    }

    /**
     * ラジオボタンを縦に並べるグループを足す
     * @param {Panel} parentPanel - 追加先のパネル
     * @returns {Group} グループ
     */
    function addRadioColumn(parentPanel) {
        var radioColumn = parentPanel.add("group");
        radioColumn.orientation = "column";
        radioColumn.alignChildren = ["left", "top"];
        radioColumn.spacing = RADIO_COLUMN_SPACING;
        return radioColumn;
    }

    /**
     * 行ごと・列ごとにまとめるかを選ぶパネルを足す。格子状の並びでなければ選べない。
     * 選択に合うかは並びによるので、設定には保存せず［なし］で始める
     * @param {Group} parent - 追加先
     * @param {boolean} isAvailable - 選べるなら true
     * @param {Function} onSelect - 選んだまとめ方（"none" / "row" / "column"）を渡して呼ぶ関数
     * @returns {Object} まとめ方 → ラジオボタン（none・row・column）
     */
    function addLineModePanel(parent, isAvailable, onSelect) {
        var linePanel = parent.add("panel", undefined, getLabel("panel.lineMode"));
        setupPanel(linePanel);
        var lineColumn = addRadioColumn(linePanel);
        lineColumn.enabled = isAvailable;
        var lineRadios = {
            none: addLineRadio("none", "lineNone"),
            row: addLineRadio("row", "lineRow"),
            column: addLineRadio("column", "lineColumn")
        };
        lineRadios.none.value = true;
        return lineRadios;

        function addLineRadio(mode, labelKey) {
            var lineRadio = lineColumn.add("radiobutton", undefined, getLabel("radio." + labelKey));
            lineRadio.helpTip = getLabel("tooltip." + labelKey);
            lineRadio.onClick = function () { onSelect(mode); };
            return lineRadio;
        }
    }

    /**
     * ドロップしたときの動き（2つを入れ替え／並び順を変更／文字列のみ・見た目のみ・クリップグループの中身のみ入れ替え）のパネルを足す
     * @param {Group} parent - 追加先
     * @param {Object} dragState - ドラッグの状態（mode を書き換える）
     * @param {Object} dialogSettings - 保存する設定（選び直したら dropMode を書き換える）
     * @param {Object[]} units - まとまりの配列（入れ替えられるものが無い項目は、選べないようにする）
     * @param {Function} onSelect - 選び直したあとに呼ぶ関数
     * @returns {RadioButton} 選んだラジオボタン
     */
    function addDropModePanel(parent, dragState, dialogSettings, units, onSelect) {
        var modePanel = parent.add("panel", undefined, getLabel("panel.dropMode"));
        setupPanel(modePanel);
        var modeColumn = addRadioColumn(modePanel);
        var modeRadios = {
            swap: addModeRadio("swap", "swapTwo"),
            reorder: addModeRadio("reorder", "reorder"),
            text: addModeRadio("text", "swapText"),
            look: addModeRadio("look", "swapLook"),
            clip: addModeRadio("clip", "swapClip")
        };
        modeRadios.text.enabled = hasSwappablePair(units, canSwapText);
        modeRadios.look.enabled = hasSwappablePair(units, canSwapLook);
        modeRadios.clip.enabled = hasSwappablePair(units, canSwapClip);
        if (!modeRadios.hasOwnProperty(dialogSettings.dropMode)) dialogSettings.dropMode = "swap"; /* 壊れた設定 / broken settings */
        /* 前回の動きが今の選択で使えなければ、今回だけ［2つを入れ替え］にする / if the previous choice does not suit this selection, fall back for this run only */
        dragState.mode = modeRadios[dialogSettings.dropMode].enabled ? dialogSettings.dropMode : "swap";
        modeRadios[dragState.mode].value = true;
        return modeRadios[dragState.mode];

        /* 選んだ動きを、ドラッグの状態と保存する設定に入れる / store the chosen mode in the drag state and the settings */
        function addModeRadio(mode, labelKey) {
            var modeRadio = modeColumn.add("radiobutton", undefined, getLabel("radio." + labelKey));
            modeRadio.helpTip = getLabel("tooltip." + labelKey);
            modeRadio.onClick = function () {
                dragState.mode = mode;
                dialogSettings.dropMode = mode;
                onSelect();
            };
            return modeRadio;
        }
    }

    /**
     * 入力された秒数を読み取る（全角の数字と小数点も受け付ける）
     * @param {string} inputText - 入力欄の文字
     * @returns {number|null} 秒数。数値でない、または 0〜FRAME_HOLD_SECONDS_MAX の外なら null
     */
    function parseHoldSeconds(inputText) {
        var halfWidthText = inputText.replace(/[０-９．]/g, function (character) {
            return String.fromCharCode(character.charCodeAt(0) - 0xFEE0);
        }).replace(/^\s+|\s+$/g, "");
        if (!/^(\d+\.?\d*|\.\d+)$/.test(halfWidthText)) return null;
        var seconds = parseFloat(halfWidthText);
        return seconds <= FRAME_HOLD_SECONDS_MAX ? seconds : null;
    }

    /**
     * アートボードの表示の設定（赤い枠を付けるか・消えるまでの時間・境界線とバウンディングボックスを隠すか）を変えるダイアログを表示する。
     * ［OK］ですぐに保存する（模式図のダイアログをキャンセルしても残る）
     * @param {Object} dialogSettings - 今の設定（showsFrame・frameHoldSeconds・hidesEdges・hidesBoundingBox を書き換える）
     * @param {Function} savePreferences - このダイアログの設定だけを保存し、画面に反映する関数
     * @returns {void}
     */
    function showPreferencesDialog(dialogSettings, savePreferences) {
        var settingsDialog = new Window("dialog", getLabel("dialog.settings"));
        setupWindow(settingsDialog);
        var framePanel = settingsDialog.add("panel", undefined, getLabel("panel.redFrame"));
        setupPanel(framePanel);
        var showFrameCheckbox = framePanel.add("checkbox", undefined, getLabel("checkbox.showFrame"));
        showFrameCheckbox.helpTip = getLabel("tooltip.showFrame");
        showFrameCheckbox.value = dialogSettings.showsFrame;
        var holdRow = framePanel.add("group");
        setupRow(holdRow);
        holdRow.add("statictext", undefined, labelText("text.frameHold"));
        var secondsInput = holdRow.add("edittext", undefined, String(dialogSettings.frameHoldSeconds));
        secondsInput.characters = 5;
        secondsInput.helpTip = getLabel("tooltip.frameHold", { max: FRAME_HOLD_SECONDS_MAX });
        holdRow.add("statictext", undefined, getLabel("text.seconds"));

        /* 枠を付けないときは、時間を選べない / the time only matters when the frame is shown */
        function updateHoldRow() {
            holdRow.enabled = showFrameCheckbox.value === true;
        }
        showFrameCheckbox.onClick = updateHoldRow;
        holdRow.enabled = dialogSettings.showsFrame;
        var selectionPanel = settingsDialog.add("panel", undefined, getLabel("panel.selectionDisplay"));
        setupPanel(selectionPanel);
        var hideEdgesCheckbox = selectionPanel.add("checkbox", undefined, getLabel("checkbox.hideEdges"));
        hideEdgesCheckbox.helpTip = getLabel("tooltip.hideEdges");
        hideEdgesCheckbox.value = dialogSettings.hidesEdges;
        var hideBoundingBoxCheckbox = selectionPanel.add("checkbox", undefined, getLabel("checkbox.hideBoundingBox"));
        hideBoundingBoxCheckbox.helpTip = getLabel("tooltip.hideBoundingBox");
        hideBoundingBoxCheckbox.value = dialogSettings.hidesBoundingBox;

        var buttonRow = addButtonRow(settingsDialog);
        buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var okButton = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        okButton.onClick = function () {
            var showsFrame = showFrameCheckbox.value === true;
            var seconds = parseHoldSeconds(secondsInput.text);
            if (showsFrame && seconds === null) {
                alert(getLabel("alert.invalidSeconds", { max: FRAME_HOLD_SECONDS_MAX }));
                secondsInput.active = true;
                return;
            }
            dialogSettings.showsFrame = showsFrame;
            dialogSettings.hidesEdges = hideEdgesCheckbox.value === true;
            dialogSettings.hidesBoundingBox = hideBoundingBoxCheckbox.value === true;
            if (seconds !== null) dialogSettings.frameHoldSeconds = seconds;
            savePreferences();
            settingsDialog.close(1);
        };
        alignRightOnlyButtonRow(buttonRow);
        settingsDialog.show();
    }

    /**
     * 設定の保存先を開く
     * @returns {Object} createSettingsStore の戻り値
     */
    function openSettingsStore() {
        return createSettingsStore(SCRIPT_NAME, "persistent", {
            /* 以前の名前（SelectionSchematic）で保存した設定を引き継ぐ / carry over settings saved under the former name */
            legacy: function () { return readSettingsLegacyFile(Folder.userData + "/" + SETTINGS_STORE_FOLDER_NAME + "/SelectionSchematic.json"); }
        });
    }

    /**
     * 設定の初期値を返す
     * @returns {Object} 設定
     */
    function getDefaultSettings() {
        return {
            dropMode: DEFAULT_DROP_MODE, keepsGaps: true, anchorIndex: 4, usesVisibleBounds: false,
            fitsFrame: DEFAULT_FITS_FRAME, swapsDepth: DEFAULT_SWAPS_DEPTH,
            showsFrame: DEFAULT_SHOWS_FRAME, frameHoldSeconds: DEFAULT_FRAME_HOLD_SECONDS,
            hidesEdges: DEFAULT_HIDES_EDGES, hidesBoundingBox: DEFAULT_HIDES_BOUNDING_BOX
        };
    }

    /**
     * 模式図のダイアログを表示する。2つ以上あれば、ドラッグ＆ドロップで並び順を入れ替えられる。
     * 2つだけのときは、ドラッグを待たずに入れ替えた状態で開く
     * @param {Object[]} units - まとまり（部品の座標は px）
     * @param {{scale: number, originX: number, originY: number}} view - 模式図の倍率（px / pt）と原点（px）
     * @param {{setHidden: Function}} displaySwitch - 選択の境界線とバウンディングボックスの切り替え
     * @returns {void}
     */
    function showSchematicDialog(units, view, displaySwitch) {
        var colors = getSchematicColors();
        for (var i = 0; i < units.length; i++) units[i].canvasBox = getSchematicCanvasBox(units[i].shapes, units[i].isGroup);
        var arrangement = createArrangement(units);
        var isPair = arrangement !== null && units.length === 2; /* 2つだけなら入れ替える相手は決まっている / with just two, the partner is obvious */
        var dragState = null;
        var targetFrame = createTargetFrame(app.activeDocument, units.slice(0));
        /* 1つずつのまとまりを、今の重なり順（背面→前面）で持つ。units は行・列のまとまりに入れ替わる / single units in the current stacking order; units may hold rows or columns instead */
        var allUnits = units.slice(0), originalUnits = units.slice(0);
        var contentSwapper = createContentSwapper(app.activeDocument);
        /* 操作の記録。取り消し・やり直しは、最初の状態から doneCount 個目までをやり直して作る
           Steps so far. Undo and redo rebuild the state by replaying the first doneCount steps from the start */
        var steps = [], doneCount = 0;
        var lineGrouping = arrangement && arrangement.kind === "grid" ? createLineGrouping(arrangement, units, allUnits, view) : null;
        var syncPositionReference = null;
        var settingsStore = openSettingsStore();
        var defaultSettings = getDefaultSettings();
        var dialogSettings = settingsStore.load(defaultSettings);
        dialogSettings.frameHoldSeconds = Math.max(0, Math.min(FRAME_HOLD_SECONDS_MAX, dialogSettings.frameHoldSeconds));
        if (arrangement) {
            arrangement.view = view;
            arrangement.fitsFrame = dialogSettings.fitsFrame === true;
        }
        displaySwitch.setHidden(dialogSettings.hidesEdges, dialogSettings.hidesBoundingBox);
        var schematicDialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(schematicDialog);
        var schematicCanvas = addThumbnailCanvas(schematicDialog, CANVAS_SIZE, function (canvasGraphics, canvasWidth, canvasHeight) {
            fillThumbnailRect(canvasGraphics, 0, 0, canvasWidth, canvasHeight, colors.background);
            drawUnits(canvasGraphics, units, arrangement, dragState, view.scale, colors);
            strokeThumbnailRect(canvasGraphics, 0, 0, canvasWidth, canvasHeight, colors.frame);
        });
        schematicCanvas.alignment = ["center", "top"]; /* ほかの欄でダイアログの幅が広がっても、模式図は中央に置く / keep the schematic centered when other rows widen the dialog */
        if (arrangement) {
            assignUnitNumbers(arrangement);
            dragState = enableDragReorder(schematicCanvas, arrangement, units, view, dialogSettings.dropMode, dropUnit, togglePin, refreshView);
            schematicCanvas.helpTip = getLabel("tooltip.canvas");
            /* 左に［自動グループ化］［並び順］［オプション］、右に［ドロップしたとき］［位置の基準］
               Auto Group, Order and Options on the left; On Drop and Position Reference on the right */
            var optionColumns = schematicDialog.add("group");
            optionColumns.orientation = "row";
            optionColumns.alignChildren = ["fill", "top"];
            optionColumns.spacing = COLUMN_SPACING;
            var orderOptionColumn = addOptionColumn(optionColumns);
            var dropColumn = addOptionColumn(optionColumns);
            var lineRadios = addLineModePanel(orderOptionColumn, lineGrouping !== null, function (mode) {
                lineGrouping.setMode(mode);
                syncPositionReference();
                refreshView();
            });
            var dropModeRadio = addDropModePanel(dropColumn, dragState, dialogSettings, units, function () {
                if (!isPair) return;
                /* 2つだけのときは、選んだ動きで最初の状態から入れ替え直す / redo the swap from the original state in the chosen mode */
                steps = [getPairStep()];
                replaySteps(1);
                refreshView();
            });
            syncPositionReference = addPositionReferencePanel(dropColumn, arrangement, dialogSettings, refreshView);
            var transposeButton = addOrderPanel(orderOptionColumn, arrangement, lineGrouping ? function () {
                addStep({ kind: "transpose" });
                refreshView();
            } : null, function (orderedUnits) {
                addStep(getOrderStep(orderedUnits));
                refreshView();
            });
            addOptionsPanel(orderOptionColumn, dialogSettings, function () {
                arrangement.fitsFrame = dialogSettings.fitsFrame;
                replaySteps(doneCount);
                refreshView();
            });
            addKeyShortcuts(schematicDialog, {
                "N": function () { return getIdleRadio("none"); },
                "R": function () { return getIdleRadio("row"); },
                "C": function () { return getIdleRadio("column"); },
                "Cmd+Z": undoStep, "Cmd+Shift+Z": redoStep, "Z": undoStep, "Shift+Z": redoStep
            });
            /* キーが最初から効くよう、フォーカスをラジオボタンに置く / focus a radio so the keys work without clicking first */
            schematicDialog.onShow = function () { (lineGrouping ? lineRadios.none : dropModeRadio).active = true; };
        }
        var buttonRow = addButtonRow(schematicDialog);
        if (arrangement) {
            var resetButton = buttonRow.leftGroup.add("button", undefined, getLabel("button.reset"));
            resetButton.helpTip = getLabel("tooltip.reset");
            resetButton.onClick = function () {
                /* 記録は残すので、やり直しで1つずつ進められる / the steps are kept, so redo can bring them back */
                replaySteps(0);
                refreshView();
            };
            var settingsIcon = addIconButton(buttonRow.leftGroup, ICON_BUTTON_SIZE, drawGearIcon);
            settingsIcon.helpTip = getLabel("tooltip.settings");
            /* mousedown で開くと、離したときのイベントが閉じたあとの欄に届くので mouseup で開く（onClick は mousedown で呼ばれる）
               Open on mouseup so the release does not land on another control; the part calls onClick on mousedown */
            settingsIcon.addEventListener("mouseup", function () {
                showPreferencesDialog(dialogSettings, savePreferences);
            });
            buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
            buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        } else {
            buttonRow.rightGroup.add("button", undefined, getLabel("button.close"), { name: "ok" });
        }
        alignRightOnlyButtonRow(buttonRow);
        addVersionFooter(schematicDialog);
        prepareDialogWindow(schematicDialog, SCRIPT_NAME);
        if (isPair) addStep(getPairStep());

        /* キーで選ぶラジオを返す。ドラッグの途中でまとめ方が変わらないよう、つかんでいる間は使わない / No switching while a shape is held */
        function getIdleRadio(mode) {
            return dragState.unit ? false : lineRadios[mode];
        }

        /* 2つだけのときの入れ替え。［ドロップしたとき］の設定に従う / Swap the only two units, following the On Drop setting */
        function getPairStep() {
            return { kind: dragState.mode === "reorder" ? "swap" : dragState.mode, first: 0, second: 1, lineMode: "none", pinnedUnits: [] };
        }

        /* 新しい並び順を、今の並びでの番号で記録する（行・列のまとまりは作り直されるため） / Record an order by index, since rows and columns are rebuilt */
        function getOrderStep(orderedUnits) {
            var order = [];
            for (var i = 0; i < orderedUnits.length; i++) order.push(getUnitIndex(orderedUnits[i]));
            return { kind: "reorder", order: order };
        }

        function getUnitIndex(unit) {
            for (var i = 0; i < arrangement.units.length; i++) {
                if (arrangement.units[i] === unit) return i;
            }
            return -1;
        }

        /* ドロップを記録して実行し、赤い枠を残すまとまりを返す / Record and run a drop; returns the unit to keep framed */
        function dropUnit(mode, droppedUnit, target) {
            if (mode === "reorder") {
                addStep(getOrderStep(target));
                return droppedUnit;
            }
            var targetIndex = getUnitIndex(target);
            addStep({ kind: mode, first: getUnitIndex(droppedUnit), second: targetIndex });
            if (mode === "swap") return droppedUnit;
            /* 行・列は作り直されるので、同じ場所のものを囲む / rows and columns are rebuilt, so frame the one in the same place */
            return target.members ? arrangement.units[targetIndex] : target;
        }

        /* 1つ実行して記録する。取り消した先の記録は捨てる / Run a step and record it, dropping undone steps */
        function addStep(step) {
            if (step.kind === "reorder") {
                var isChanged = false;
                for (var i = 0; i < step.order.length; i++) isChanged = isChanged || step.order[i] !== i;
                if (!isChanged) return;
            }
            step.lineMode = lineGrouping ? lineGrouping.getMode() : "none";
            step.pinnedUnits = getPinnedUnits();
            steps.length = doneCount;
            steps.push(step);
            doneCount++;
            runStep(step);
        }

        function runStep(step) {
            var oldOrder = arrangement.units;
            if (step.kind === "text" || step.kind === "look" || step.kind === "clip") {
                exchangeContent(step.kind, oldOrder[step.first], oldOrder[step.second]);
                return;
            }
            if (step.kind === "transpose") {
                lineGrouping.transpose();
                syncPositionReference();
                return;
            }
            if (step.kind === "swap") {
                applySwap(arrangement, oldOrder[step.first], oldOrder[step.second]);
            } else {
                var orderedUnits = [];
                for (var i = 0; i < step.order.length; i++) orderedUnits.push(oldOrder[step.order[i]]);
                applyOrder(arrangement, orderedUnits);
            }
            if (dialogSettings.swapsDepth && !arrangement.movesLines) moveDepth(oldOrder, arrangement.units);
        }

        /* 重なり順の場所を交換し、模式図の描く順番も合わせる / Exchange places in the stacking order, in the schematic too */
        function moveDepth(currentUnits, newUnits) {
            if (!exchangeDepth(currentUnits, newUnits)) return;
            var oldUnits = allUnits.slice(0);
            for (var i = 0; i < oldUnits.length; i++) {
                for (var j = 0; j < currentUnits.length; j++) {
                    if (currentUnits[j] === oldUnits[i]) allUnits[i] = newUnits[j];
                }
            }
            if (arrangement.movesLines) return;
            for (var k = 0; k < allUnits.length; k++) units[k] = allUnits[k];
            redrawArtwork();
        }

        /* 最初の状態から、stepCount 個目までをやり直す / Replay the first steps from the original state */
        function replaySteps(stepCount) {
            var pinnedUnits = getPinnedUnits();
            var lineMode = lineGrouping ? lineGrouping.getMode() : "none";
            isRedrawPaused = true;
            try {
                putBack();
                for (var i = 0; i < stepCount; i++) {
                    setPinnedUnits(steps[i].pinnedUnits);
                    setLineMode(steps[i].lineMode);
                    runStep(steps[i]);
                }
                doneCount = stepCount;
            } finally {
                setPinnedUnits(pinnedUnits);
                setLineMode(lineMode);
                isRedrawPaused = false;
            }
            app.redraw();
        }

        function undoStep() {
            if (dragState.unit || doneCount === 0) return;
            replaySteps(doneCount - 1);
            refreshView();
        }

        function redoStep() {
            if (dragState.unit || doneCount === steps.length) return;
            replaySteps(doneCount + 1);
            refreshView();
        }

        function setLineMode(mode) {
            if (!lineGrouping || lineGrouping.getMode() === mode) return;
            lineGrouping.setMode(mode);
            syncPositionReference();
        }

        function getPinnedUnits() {
            var pinnedUnits = [];
            for (var i = 0; i < allUnits.length; i++) {
                if (allUnits[i].isPinned) pinnedUnits.push(allUnits[i]);
            }
            return pinnedUnits;
        }

        function setPinnedUnits(pinnedUnits) {
            var i;
            for (i = 0; i < allUnits.length; i++) allUnits[i].isPinned = false;
            for (i = 0; i < pinnedUnits.length; i++) pinnedUnits[i].isPinned = true;
        }

        /* 固定を切り替える（行・列は中のものすべて）。固定したものがあると転置はできない / Toggle the pin; Transpose needs every unit free */
        function togglePin(unit) {
            var isPinned = !isUnitPinned(unit);
            var pinTargets = unit.members || [unit];
            for (var i = 0; i < pinTargets.length; i++) pinTargets[i].isPinned = isPinned;
            transposeButton.enabled = lineGrouping !== null && getPinnedUnits().length === 0;
            redrawThumbnailCanvas(schematicCanvas);
        }

        /* 2つの文字列・見た目・クリップグループの中身だけを入れ替え、変わった大きさを測り直す / Swap only the text, appearance or clipped contents of two units, then measure their new sizes */
        function exchangeContent(kind, unitA, unitB) {
            if (kind === "text") contentSwapper.swapText(unitA, unitB);
            else if (kind === "look") contentSwapper.swapLook(unitA, unitB);
            else contentSwapper.swapClip(unitA, unitB);
            remeasureChangedUnit(unitA, view);
            remeasureChangedUnit(unitB, view);
            if (lineGrouping) {
                lineGrouping.refresh();
                syncPositionReference();
            }
            redrawArtwork();
        }

        /* 実物を最初の状態に戻す（行・列のまとめ方と記録は保つ） / Put the actual objects back, keeping the grouping and the steps */
        function putBack() {
            var i;
            var changedUnits = [];
            for (i = 0; i < allUnits.length; i++) {
                if (allUnits[i].fitScale === 1) continue;
                resizeUnit(allUnits[i], 1);
                changedUnits.push(allUnits[i]);
            }
            changedUnits = changedUnits.concat(contentSwapper.restore());
            for (i = 0; i < changedUnits.length; i++) remeasureUnit(changedUnits[i], view);
            moveDepth(allUnits.slice(0), originalUnits);
            if (!lineGrouping) {
                restoreUnits(arrangement);
                for (i = 0; i < arrangement.units.length; i++) arrangement.units[i].frame = getOffsetBox(arrangement.units[i].geometricBox, 0, 0);
                syncPositionReference();
                return;
            }
            lineGrouping.restore();
            syncPositionReference();
        }

        /* ［設定］の項目だけを、保存してある設定に書き足す（ほかの項目は［OK］のときに保存） / Save only what Settings changes; the rest is saved on OK */
        function savePreferences() {
            var storedSettings = settingsStore.load(defaultSettings);
            storedSettings.showsFrame = dialogSettings.showsFrame;
            storedSettings.frameHoldSeconds = dialogSettings.frameHoldSeconds;
            storedSettings.hidesEdges = dialogSettings.hidesEdges;
            storedSettings.hidesBoundingBox = dialogSettings.hidesBoundingBox;
            settingsStore.save(storedSettings);
            displaySwitch.setHidden(dialogSettings.hidesEdges, dialogSettings.hidesBoundingBox);
        }

        /* 行・列にまとめているときは、実物も行・列ごとに K60 の枠で囲む。
           ドラッグしている間は実物を赤い枠で囲み、模式図を描き直す。ドロップで動かしたとき（droppedUnit）は、移動先にも少しの間だけ枠を残す
           Rows and columns are framed in K60 on the artboard too. Frame the actual object in red while dragging, then redraw the schematic. After a drop, keep the frame at the new position for a moment */
        function refreshView(droppedUnit) {
            var landedUnit = droppedUnit && dialogSettings.showsFrame && dialogSettings.frameHoldSeconds > 0 ? droppedUnit : null;
            var draggedUnit = dragState.isMoving && dialogSettings.showsFrame ? dragState.unit : null;
            var lineUnits = arrangement.movesLines ? arrangement.units : [];
            targetFrame.update(draggedUnit || landedUnit, lineUnits);
            redrawThumbnailCanvas(schematicCanvas);
            if (!landedUnit) return;
            /* 待っている間は描画されないので、先に模式図を画面に出す / nothing is painted while sleeping, so show the schematic first */
            schematicDialog.update();
            /* ドロップした直後から、設定の時間をかけて薄くする / fade from the moment of the drop, over the whole set time */
            targetFrame.fadeOut(dialogSettings.frameHoldSeconds);
            targetFrame.update(null, lineUnits);
        }

        var isAccepted = schematicDialog.show() === 1;
        if (!arrangement) return;
        targetFrame.finish();
        /* OK 以外（キャンセル・Esc・閉じるボタン）は、最初の位置に戻す / anything but OK puts the objects back */
        if (isAccepted) settingsStore.save(dialogSettings);
        else putBack();
        contentSwapper.finish();
        /* 見た目や重なり順の入れ替えで選択が外れることがあるので戻す / swapping appearance or order may drop the selection */
        if (steps.length > 0) selectUnits(app.activeDocument, allUnits);
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 選択を読み取り、模式図を表示する
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }
        var selectedItems = normalizeSelectionItems(app.activeDocument.selection);
        /* 文字の選択はテキストフレームとして扱う / treat a text selection as its frame */
        if (selectedItems.length === 1 && selectedItems[0].typename === "TextRange") {
            var textFrame = resolveTextRangeFrame(selectedItems[0]);
            selectedItems = textFrame ? [textFrame] : [];
        }
        if (selectedItems.length === 0) {
            alert(getLabel("alert.noSelection"));
            return;
        }
        var units = createSwapUnits(selectedItems);
        if (units.length === 0) {
            alert(getLabel("alert.nothingToDraw"));
            return;
        }
        var allShapes = [];
        for (var i = 0; i < units.length; i++) allShapes = allShapes.concat(units[i].shapes);
        var view = fitSchematicToCanvas(allShapes, CANVAS_SIZE);
        var displaySwitch = createSelectionDisplaySwitch();
        /* キャンセルや例外でも、必ず元に戻す / always restore, including cancel and errors */
        try {
            showSchematicDialog(units, view, displaySwitch);
        } finally {
            displaySwitch.setHidden(false, false);
            removeLayersByName(app.activeDocument, TEXT_BACKUP_LAYER_NAME); /* エラーで止まったときの残り / leftovers after an error */
        }
    }

    main();

})();
