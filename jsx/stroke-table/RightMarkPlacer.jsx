#target illustrator
#targetengine "RightMarkPlacerEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.RightMarkPlacer
Meta-Default-language=ja
Name=隣り合うオブジェクトのアキの中央に記号を配置
Name[en]=Place a mark in the gap between neighbouring objects
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.7.7
Release-Date=2026-03-28
Tags=stroke,線,table,表
X-com.swwwitch-Script-Name=RightMarkPlacer
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RightMarkPlacer.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RightMarkPlacer.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/nebac730ec187
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/stroke-table/RightMarkPlacer.jsx
Description-BEGIN
[ja]
選択した複数オブジェクトを左から（縦に並んでいるときは上から）順に見て、隣り合うオブジェクト同士のアキの中央に記号を配置します。
記号は9種類から選べ、高さ・幅・線幅・位置をダイアログで調整できます。
[en]
Scans the selected objects from left to right (top to bottom when they are stacked vertically) and places a mark in the middle of the gap between each adjacent pair.
Nine marks are available, with height, width, stroke weight and position set from the dialog.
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
    "Version": "1.7.7",
    "Name": "隣り合うオブジェクトのアキの中央に記号を配置",
    "X-com.swwwitch-Script-Name": "RightMarkPlacer",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RightMarkPlacer.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RightMarkPlacer.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/nebac730ec187",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/stroke-table/RightMarkPlacer.jsx"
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

    /* 記号の色（CMYK）/ Mark color (CMYK) */
    var MARK_COLOR_CMYK = [0, 0, 0, 100];

    /* 高さ（％）の上限 / Maximum height percentage */
    var MAX_HEIGHT_PERCENT = 200;

    /* 線幅の下限（pt）/ Minimum stroke width in points */
    var MIN_STROKE_WIDTH_PT = 0.25;

    /* ▶ の凹みの上限（幅に対する割合）/ Maximum inset as a ratio of the width */
    var MAX_INSET_RATIO = 0.8;

    /* ▶ の角丸半径（幅と高さの小さい方に対する割合）/ Rounded-corner radius as a ratio of the smaller side */
    var TRIANGLE_CORNER_RADIUS_RATIO = 0.12;

    /* ＿\ の斜線の角度（度）/ Slash angle in degrees */
    var SLASH_ANGLE_DEFAULT = 35;
    var SLASH_ANGLE_MAX = 89;

    /* ➡ の矢じりの天地を求める、線幅に対する倍率 / Height of the solid arrowhead as a multiple of the stroke width */
    var SOLID_ARROW_HEIGHT_TO_STROKE_RATIO = 3;

    /* → ➡ の矢じりの奥行きが、幅に占める割合の上限 / Maximum arrowhead depth as a ratio of the width */
    var MAX_ARROW_HEAD_RATIO = 0.9;

    /* → の軸の矢じり側の端を、線幅に対してこの割合だけ短くする（矢じりの頂点と重ねない。重なると白フチの［合体］が終わらなくなる）
       Shortens the shaft of → at the head end by this ratio of the stroke width, so it does not meet the head's vertex (which stalls the white outline's unite) */
    var ARROW_SHAFT_TIP_INSET_RATIO = 0.1;

    /* 幅を自動計算するときの、アキに対する割合 / Ratio of the gap used when the width is calculated automatically */
    var AUTO_WIDTH_GAP_RATIO = 0.7;
    var AUTO_WIDTH_GAP_RATIO_SMALL = 0.35;

    /* 山形の幅を自動計算するときの、高さに対する割合 / Ratio of the height used when a chevron width is calculated automatically */
    var AUTO_WIDTH_CHEVRON_HEIGHT_RATIO = 0.5;

    /* 白フチのオフセットの初期値（pt）/ Initial white outline offset in points */
    var WHITE_EDGE_DEFAULT_OFFSET_PT = 1;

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

    var RADIO_SPACING  = 6;                  /* ラジオボタンの間隔 / gap between radio buttons */
    var COLUMN_PANEL_SPACING = 10;           /* カラム内のパネルの間隔 / gap between panels in a column */
    var FIELD_ROW_SPACING = 8;               /* ラベルと入力欄の間隔 / gap between a label and its field */
    var LABEL_COLUMN_WIDTH = 60;             /* ラベル列の最小幅（実際の幅は項目名を測って fitLabelColumn() で決める）/ minimum label column width; fitLabelColumn() measures the captions */
    var LABEL_COLUMN_PADDING = 4;            /* 測った項目名の幅に足す余裕 / extra room added to the measured caption width */
    var FIELD_CHARACTERS = 4;                /* 入力欄の幅（文字数）/ field width in characters */
    var MIRROR_ROW_TOP_MARGIN = 6;           /* ［左右逆］の上余白 / top margin above the mirror checkbox */
    var OPTION_CHECKBOX_INDENT = 40;         /* ［オプション］のチェックボックスの字下げ / indent of the option checkboxes */
    var OPTION_CHECKBOX_TOP_MARGIN = 10;     /* ［オプション］のチェックボックスの上余白 / top margin above the option checkboxes */
    var WHITE_EDGE_JOIN_RADIO_SPACING = 4;   /* 白フチの角の形状のラジオボタンの縦の間隔 / vertical spacing between the white outline join radios */

    /**
     * 縦並びのグループ（カラム）に共通のレイアウトを適用します。
     *
     * @param {Group} columnGroup - 対象のグループ。
     * @param {number} [spacing] - 要素間隔。省略時は PANEL_SPACING。
     * @returns {void}
     */
    function setupColumn(columnGroup, spacing) {
        columnGroup.orientation = "column";
        columnGroup.alignChildren = ["fill", "top"];
        columnGroup.spacing = (typeof spacing === "number") ? spacing : PANEL_SPACING;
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

    var rulerUnit = getUnitInfo("rulerType");
    var strokeUnit = getUnitInfo("strokeUnits");

    /* 表示桁数 / Decimal places used for display */
    var DISPLAY_DECIMALS = 2;          /* 既定の桁数 / default decimal places */
    var DISPLAY_DECIMALS_MAX = 5;      /* 桁数の上限 / maximum decimal places */
    var DISPLAY_DECIMALS_UNIT_PT = 3;  /* 1単位がこの pt 以下なら既定の桁数 / units of up to this many pt keep the default */

    /**
     * pt 値を小数点以下2桁へ丸めます。
     *
     * @param {number} value - 丸める値。
     * @returns {number} 丸めた値。
     */
    function roundDisplayValue(value) {
        return Math.round(value * 100) / 100;
    }

    /**
     * 単位に応じた表示桁数を求めます。
     * inch のように 1単位が大きい単位では、2桁だと pt 換算で精度が足りないため桁数を増やします。
     *
     * @param {object} [unitInfo] - 単位情報。
     * @returns {number} 小数点以下の桁数。
     */
    function getDisplayDecimals(unitInfo) {
        if (!unitInfo) return DISPLAY_DECIMALS;
        var oneUnitPt = unitToPt(1, unitInfo); /* 1単位の pt / one unit in pt */
        if (!(oneUnitPt > DISPLAY_DECIMALS_UNIT_PT)) return DISPLAY_DECIMALS;
        var extraDigits = Math.ceil(Math.log(oneUnitPt) / Math.LN10);
        return Math.min(DISPLAY_DECIMALS + extraDigits, DISPLAY_DECIMALS_MAX);
    }

    /**
     * 単位に合わせた桁数で丸めます。
     *
     * @param {number} value - 単位付きの数値。
     * @param {object} [unitInfo] - 単位情報。
     * @returns {number} 丸めた値。
     */
    function roundDisplayValueForUnit(value, unitInfo) {
        var scale = Math.pow(10, getDisplayDecimals(unitInfo));
        return Math.round(value * scale) / scale;
    }

    /**
     * 矢印キーで増減する量を、単位に合わせて求めます。
     * pt・px・mm・Q・H は 1単位、inch のように 1単位が大きい単位はより細かい刻みにします。
     *
     * @param {object} [unitInfo] - 単位情報。％や度など単位のない入力欄では省略します。
     * @returns {number} 増減量。
     */
    function getArrowKeyStep(unitInfo) {
        if (!unitInfo) return 1;
        var oneUnitPt = unitToPt(1, unitInfo); /* 1単位の pt / one unit in pt */
        if (!(oneUnitPt > 0)) return 1;
        /* ∧∨は小数2桁に丸めて書き込むので、刻みは0.01まで（ft・yd・m で 0.001 にすると値が動かない）
           The stepper writes two decimals, so the step stops at 0.01 (0.001 would never move ft, yd or m) */
        var exponent = Math.min(2, Math.max(0, Math.round(Math.log(oneUnitPt) / Math.LN10)));
        return Math.pow(10, -exponent);
    }

    /**
     * pt 値を単位に換算して入力欄へ表示します。
     *
     * @param {EditText} editText - 対象の入力欄。
     * @param {number} valuePt - pt 値。
     * @param {object} unitInfo - 単位情報。
     * @returns {void}
     */
    function setFieldFromPt(editText, valuePt, unitInfo) {
        editText.text = String(roundDisplayValueForUnit(ptToUnit(valuePt, unitInfo), unitInfo));
    }

    /**
     * 入力欄の値を pt として読み取ります。
     *
     * @param {EditText} editText - 対象の入力欄。
     * @param {object} unitInfo - 単位情報。
     * @param {boolean} allowNegative - 負の値を許可するなら true。
     * @returns {number} pt 値。数値でない場合と、許可していない負の値の場合は NaN。
     */
    function parseFieldToPt(editText, unitInfo, allowNegative) {
        var value = parseFloat(editText.text);
        if (isNaN(value)) return NaN;
        /* 負の値を黙って 0 にせず、呼び出し元でエラーとして扱えるようにする / Report it instead of silently clamping to zero */
        if (!allowNegative && value < 0) return NaN;
        return unitToPt(value, unitInfo);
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


    /* 日英ラベル定義 / Japanese-English label definitions */
    var LABELS = {
        dialog: {
            /* ＋ や × のような無方向の形状と［左右逆］があるため、向きを含めない名前にしています / Kept direction-neutral: some shapes have no direction and the mark can be mirrored */
            title: { ja: "オブジェクト間に記号を配置", en: "Place Marks Between Objects" }
        },
        panel: {
            shape: { ja: "形状", en: "Shape" },
            capStyle: { ja: "先端", en: "End Style" },
            options: { ja: "オプション", en: "Options" },
            position: { ja: "位置調整", en: "Position" },
            whiteEdge: { ja: "白フチ", en: "White Outline" }
        },
        radio: {
            arrowSlash: { ja: "＿\\", en: "─\\" },
            capNone: { ja: "なし", en: "None" },
            capRound: { ja: "丸型", en: "Round" },
            whiteEdgeJoin: {
                miter: { ja: "マイター", en: "Miter" },
                round: { ja: "ラウンド", en: "Round" }
            }
        },
        /* 縦の並びでは記号を下向きに回すので、向きに関わる文言は並びごとに持つ / Marks are turned downward in a vertical stack, so direction-dependent wording exists per arrangement */
        checkbox: {
            mirror: {
                horizontal: { ja: "左右逆", en: "Mirror horizontally" },
                vertical: { ja: "上下逆", en: "Mirror vertically" }
            },
            flatChevron: {
                horizontal: { ja: "天地を水平に", en: "Keep top and bottom edges horizontal" },
                vertical: { ja: "左右を垂直に", en: "Keep left and right edges vertical" }
            },
            roundCorners: { ja: "角丸", en: "Rounded corners" },
            whiteEdge: { ja: "白フチ", en: "White Outline" }
        },
        /* 入力欄の前に置く項目名。区切りのコロンは labelText() で付ける / Field captions; labelText() adds the colon */
        fieldLabel: {
            height: { ja: "高さ", en: "Height" },
            width: { ja: "幅", en: "Width" },
            gap: { ja: "間隔", en: "Gap" },
            inset: { ja: "凹み", en: "Inset" },
            strokeWidth: { ja: "線幅", en: "Stroke" },
            angle: { ja: "角度", en: "Angle" },
            offsetX: { ja: "左右", en: "Horizontal" },
            offsetY: { ja: "上下", en: "Vertical" },
            whiteEdgeOffset: { ja: "オフセット", en: "Offset" },
            whiteEdgeJoin: { ja: "角の形状", en: "Joins" }
        },
        tooltip: {
            solidArrow: { ja: "矢じりの天地は線幅の%1倍になります。", en: "The arrowhead is %1× the stroke width tall." },
            height: {
                horizontal: {
                    ja: "隣り合う2つのオブジェクト全体の高さに対する割合（%1%まで）",
                    en: "Percentage of the overall height of the two adjacent objects (up to %1%)"
                },
                vertical: {
                    ja: "隣り合う2つのオブジェクト全体の幅とアキの、小さい方に対する割合（%1%まで）",
                    en: "Percentage of the overall width of the two adjacent objects or of the gap, whichever is smaller (up to %1%)"
                }
            },
            width: { ja: "空欄にすると自動計算に戻ります", en: "Clear to calculate automatically again" },
            inset: {
                horizontal: { ja: "幅の%1%が上限です", en: "Max %1% of width" },
                vertical: { ja: "高さの%1%が上限です", en: "Max %1% of height" }
            },
            gap: {
                ja: ">> の2つの山形の間隔。負の値で重なります",
                en: "Space between the two chevrons of >>. Negative values overlap them"
            },
            angle: { ja: "＿\\ の斜線の角度（%1°まで）", en: "Slash angle of ─\\ (up to %1°)" },
            flatChevron: {
                horizontal: {
                    ja: "> と >> を、天地が水平な塗りの形状で作成します",
                    en: "Draws > and >> as filled shapes with horizontal top and bottom edges"
                },
                vertical: {
                    ja: "> と >> を、左右が垂直な塗りの形状で作成します",
                    en: "Draws > and >> as filled shapes with vertical left and right edges"
                }
            },
            roundCorners: {
                ja: "▶ の角を丸くします。半径は記号の大きさから自動で決まります",
                en: "Rounds the corners of ▶. The radius is set automatically from the mark size"
            },
            offsetX: {
                ja: "記号を左右にずらします。正の値で右へ移動します",
                en: "Shifts the marks horizontally. Positive values move them right"
            },
            offsetY: {
                ja: "記号を上下にずらします。正の値で上へ移動します",
                en: "Shifts the marks vertically. Positive values move them up"
            },
            whiteEdge: {
                ja: "記号の背面に白い複製を置き、［パスのアウトライン］と［パスのオフセット］効果で白いフチにします。",
                en: "Places a white copy behind each mark and turns it into a white outline with the Outline Stroke and Offset Path effects."
            },
            whiteEdgeOffset: {
                ja: "白フチの幅（［パスのオフセット］の値）を定規の単位で指定します。",
                en: "White outline width (the Offset Path amount) in ruler units."
            },
            whiteEdgeJoin: {
                ja: "白フチの角の形状（［パスのオフセット］の角の形状）を選びます。［先端］が丸型か［角丸］がオンならラウンド、それ以外はマイターで始まります。",
                en: "Corner shape of the white outline (the Offset Path joins). Starts as Round with Round ends or Rounded corners, otherwise Miter."
            },
            stepUp: {
                ja: "値を増やす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Increase (Shift-click to snap to 10s, Option-click by 0.1)"
            },
            stepDown: {
                ja: "値を減らす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Decrease (Shift-click to snap to 10s, Option-click by 0.1)"
            },
            stepUpInteger:   { ja: "値を増やす（shift＋クリックで10の倍数へ）", en: "Increase (Shift-click to snap to 10s)" },
            stepDownInteger: { ja: "値を減らす（shift＋クリックで10の倍数へ）", en: "Decrease (Shift-click to snap to 10s)" }
        },
        button: {
            cancel: { ja: "キャンセル", en: "Cancel" },
            ok: { ja: "OK", en: "OK" }
        },
        alert: {
            openDocument: { ja: "ドキュメントを開いてください。", en: "Please open a document." },
            selectTwoObjects: { ja: "オブジェクトを2つ以上選択してください。", en: "Please select two or more objects." },
            lockedLayer: {
                ja: "作業レイヤーがロックまたは非表示です。解除してから実行してください。",
                en: "The active layer is locked or hidden. Please unlock and show it, then run again."
            },
            positiveNumber: { ja: "正の数値を入力してください。", en: "Please enter a positive value." },
            maxHeight: { ja: "%1% 以下の値を入力してください。", en: "Please enter a value of %1% or less." },
            noGap: {
                ja: "隣り合うオブジェクト間に作成できるアキがありません。",
                en: "There is no usable gap between adjacent objects."
            },
            strokePositive: {
                ja: "線幅は %1 %2 以上の値を入力してください。",
                en: "Please enter a stroke width of %1 %2 or greater."
            },
            widthPositive: {
                horizontal: { ja: "幅は 0 以上の値を入力してください。", en: "Please enter a width value of 0 or greater." },
                vertical: { ja: "高さは 0 以上の値を入力してください。", en: "Please enter a height value of 0 or greater." }
            },
            invalidValue: { ja: "入力値を確認してください。", en: "Please check the input values." }
        },
        log: {
            measureTextBounds: { ja: "テキストの計測用アウトライン化", en: "Outline text for measurement" },
            removeMeasurementCopy: { ja: "計測用複製の削除", en: "Remove measurement copy" },
            applyRoundCorners: { ja: "角丸効果の適用", en: "Apply rounded-corners effect" },
            restoreSelection: { ja: "選択状態の復元", en: "Restore selection" },
            removePreviewItem: { ja: "プレビューの削除", en: "Remove preview item" },
            mergeSolidArrow: { ja: "➡ の合成", en: "Merge the solid arrow" },
            initialPreview: { ja: "初回プレビューの作成", en: "Create the initial preview" },
            addWhiteEdge: { ja: "白フチの複製の整理", en: "Clean up the white outline copy" }
        }
    };

    // =========================================
    // 汎用ユーティリティ / Generic utilities
    // =========================================

    /**
     * コンテキスト付きでエラーを $.writeln に出力します。
     *
     * @param {string} logContext - どの処理で起きたかを示す文言。
     * @param {object} errorObject - エラーオブジェクトまたはメッセージ。
     * @returns {void}
     */
    function logScriptError(logContext, errorObject) {
        $.writeln("[" + SCRIPT_NAME + " " + ("v" + getScriptMetaValue("Version")) + "] " + logContext + ": " + errorObject);
    }

    /**
     * 処理を実行し、失敗した場合はログを出して続行します。
     *
     * @param {Function} operation - 実行する処理。
     * @param {string} logContext - 失敗時にログへ出す文言。
     * @returns {boolean} 成功したら true、失敗したら false。
     */
    function runSafely(operation, logContext) {
        try {
            operation();
            return true;
        } catch (e) {
            logScriptError(logContext, e);
            return false;
        }
    }

    /**
     * ExtendScript のコレクションを通常の配列へコピーします。
     *
     * @param {object} collection - selection などのコレクション。
     * @returns {Array} コピーした配列。
     */
    function collectionToArray(collection) {
        var copiedItems = [];
        if (!collection) return copiedItems;
        for (var i = 0; i < collection.length; i++) {
            copiedItems.push(collection[i]);
        }
        return copiedItems;
    }

    /**
     * アイテムを削除します。削除済みのアイテムを渡しても止まらないよう、失敗はログだけにします。
     *
     * @param {PageItem} pageItem - 対象のアイテム。null なら何もしません。
     * @param {string} logContext - 失敗時にログへ出す文言。
     * @returns {void}
     */
    function removeItemSafely(pageItem, logContext) {
        if (!pageItem) return;
        runSafely(function () {
            pageItem.remove();
        }, logContext);
    }

    /**
     * 選択状態をまとめて復元します。
     * メニューコマンドで置き換わったアイテムが混ざっても止まらないよう、1つずつ選択し直します。
     *
     * @param {PageItem[]} pageItems - 選択し直すアイテムの配列。
     * @returns {void}
     */
    function restoreSelection(pageItems) {
        app.activeDocument.selection = null;
        for (var i = 0; i < pageItems.length; i++) {
            (function (pageItem) {
                runSafely(function () {
                    pageItem.selected = true;
                }, getLabel("log.restoreSelection"));
            })(pageItems[i]);
        }
    }

    // =========================================
    // 選択オブジェクトの計測 / Measuring the selection
    // =========================================

    /*
     * 同じアイテムを何度も計測しないためのキャッシュ。
     * モーダルダイアログの表示中は選択オブジェクトが変化しないため、閉じるまで保持します。
     * テキストの計測はアウトライン化を伴うので、プレビューの更新ごとに測り直すと重くなります。
     *
     * Cache so each item is measured only once.
     * The selection cannot change while the modal dialog is up, so it is kept until the dialog closes.
     * Measuring text requires outlining it, which is too slow to repeat on every preview refresh.
     */
    var measuredBoundsCache = [];

    /**
     * テキストをアウトライン化した状態のバウンズを求めます。
     * 複製をアウトライン化して計測し、計測用のアイテムは必ず削除します。
     *
     * @param {TextFrame} textFrame - 対象のテキスト。
     * @returns {number[]} バウンズ。失敗した場合は元のバウンズ。
     */
    function measureOutlinedTextBounds(textFrame) {
        var duplicatedText = null;
        var outlinedText = null;
        try {
            duplicatedText = textFrame.duplicate();
            outlinedText = duplicatedText.createOutline();
            return outlinedText.geometricBounds;
        } catch (e) {
            logScriptError(getLabel("log.measureTextBounds"), e);
            return textFrame.geometricBounds;
        } finally {
            /* createOutline() は複製を消費するので、アウトラインができたらそちらだけを消す / createOutline() consumes the duplicate, so remove the outline once it exists */
            removeItemSafely(outlinedText || duplicatedText, getLabel("log.removeMeasurementCopy"));
        }
    }

    /**
     * 計測用のバウンズを取得します（テキストはアウトライン化した形状で計測）。
     * 戻り値はキャッシュそのものなので、呼び出し側では書き換えません。
     *
     * @param {PageItem} pageItem - 対象のアイテム。
     * @returns {number[]} バウンズ。
     */
    function getItemMeasurementBounds(pageItem) {
        for (var i = 0; i < measuredBoundsCache.length; i++) {
            if (measuredBoundsCache[i].item === pageItem) return measuredBoundsCache[i].bounds;
        }

        var measuredBounds = (pageItem.typename === "TextFrame")
            ? measureOutlinedTextBounds(pageItem)
            : pageItem.geometricBounds;

        measuredBoundsCache.push({ item: pageItem, bounds: measuredBounds });
        return measuredBounds;
    }

    /**
     * アイテムの中心の座標を求めます。
     *
     * @param {PageItem} pageItem - 対象のアイテム。
     * @returns {number[]} 中心の [X, Y] 座標。
     */
    function getItemCenter(pageItem) {
        var itemBounds = getItemMeasurementBounds(pageItem);
        return [(itemBounds[0] + itemBounds[2]) / 2, (itemBounds[1] + itemBounds[3]) / 2];
    }

    /**
     * アイテムが縦に並んでいるかを判定します。
     * 中心の散らばりが左右より上下に大きければ縦の並びとみなします（同じなら横の並び）。
     *
     * @param {PageItem[]} pageItems - 対象のアイテムの配列。
     * @returns {boolean} 縦の並びなら true。
     */
    function isVerticalArrangement(pageItems) {
        var minX = Infinity;
        var maxX = -Infinity;
        var minY = Infinity;
        var maxY = -Infinity;
        for (var i = 0; i < pageItems.length; i++) {
            var itemCenter = getItemCenter(pageItems[i]);
            if (itemCenter[0] < minX) minX = itemCenter[0];
            if (itemCenter[0] > maxX) maxX = itemCenter[0];
            if (itemCenter[1] < minY) minY = itemCenter[1];
            if (itemCenter[1] > maxY) maxY = itemCenter[1];
        }
        return (maxY - minY) > (maxX - minX);
    }

    /* 並べ替えキーの桁 / Sort key layout */
    var SORT_KEY_OFFSET = 10000000;   /* 負の座標も正にするための下駄 / shifts negative coordinates above zero */
    var SORT_KEY_WIDTH = 16;          /* 座標部分の桁数 / width of the coordinate part */
    var SORT_KEY_INDEX_WIDTH = 6;     /* 元の順番の桁数 / width of the original index */

    /**
     * 文字列の左を 0 で埋めて指定の桁数にします。
     *
     * @param {string} text - 対象の文字列。
     * @param {number} width - 桁数。
     * @returns {string} 0 で埋めた文字列。
     */
    function padZero(text, width) {
        while (text.length < width) text = "0" + text;
        return text;
    }

    /**
     * アイテムの配列を、横の並びなら中心の X 座標で左から右、縦の並びなら中心の Y 座標で上から下の順に並べ替えます（配列そのものを並べ替えます）。
     * ExtendScript の比較関数つき sort() は並びが狂うことがあるため、文字列キーを引数なしの sort() で並べます。
     *
     * @param {PageItem[]} pageItems - 対象のアイテムの配列。
     * @param {boolean} isVertical - 縦の並びなら true。
     * @returns {PageItem[]} 並べ替えた配列。
     */
    function sortItemsAlongArrangement(pageItems, isVertical) {
        var sortKeys = [];
        var i;
        for (i = 0; i < pageItems.length; i++) {
            var itemCenter = getItemCenter(pageItems[i]);
            /* Y は上ほど大きいので、符号を反転して上から並べる / Y grows upward, so negate it to sort from the top */
            var sortCoordinate = isVertical ? -itemCenter[1] : itemCenter[0];
            var coordinateKey = padZero((sortCoordinate + SORT_KEY_OFFSET).toFixed(4), SORT_KEY_WIDTH);
            sortKeys.push(coordinateKey + "\u0001" + padZero(String(i), SORT_KEY_INDEX_WIDTH));
        }
        sortKeys.sort();

        var originalItems = pageItems.slice(0);
        for (i = 0; i < sortKeys.length; i++) {
            pageItems[i] = originalItems[parseInt(sortKeys[i].split("\u0001")[1], 10)];
        }
        return pageItems;
    }

    /**
     * 隣り合う2つのオブジェクトから、記号を置く位置とサイズを求めます。
     * 縦の並びでは、アキは上下方向、記号の高さの基準は2つの合計の幅とアキの小さい方になります（記号は右向きに作ってから下向きに回します）。
     *
     * @param {PageItem} firstItem - 1つ目のアイテム。
     * @param {PageItem} secondItem - 2つ目のアイテム。
     * @param {boolean} isVertical - 縦の並びなら true。
     * @param {number} heightPercent - 高さ（％）。null なら合計高さ（縦の並びでは合計の幅とアキの小さい方）をそのまま使います。
     * @param {number} widthPt - 幅（pt）。
     * @param {number} offsetX - 左右の位置調整（pt）。
     * @param {number} offsetY - 上下の位置調整（pt）。
     * @returns {object} 配置情報。アキがない場合は null。
     */
    function computePlacementBetweenItems(firstItem, secondItem, isVertical, heightPercent, widthPt, offsetX, offsetY) {
        var firstBounds = getItemMeasurementBounds(firstItem);
        var secondBounds = getItemMeasurementBounds(secondItem);
        var gapSize, gapCenter, crossSize, crossCenter;

        if (isVertical) {
            /* 上のアイテムの下辺から、下のアイテムの上辺まで / from the upper item's bottom edge to the lower item's top edge */
            var upperBounds = (firstBounds[1] > secondBounds[1]) ? firstBounds : secondBounds;
            var lowerBounds = (firstBounds[1] > secondBounds[1]) ? secondBounds : firstBounds;
            gapSize = upperBounds[3] - lowerBounds[1];
            gapCenter = (upperBounds[3] + lowerBounds[1]) / 2;
            var spanLeft = Math.min(firstBounds[0], secondBounds[0]);
            var spanRight = Math.max(firstBounds[2], secondBounds[2]);
            crossSize = spanRight - spanLeft;
            crossCenter = (spanLeft + spanRight) / 2;
        } else {
            var leftBounds = (firstBounds[0] < secondBounds[0]) ? firstBounds : secondBounds;
            var rightBounds = (firstBounds[0] < secondBounds[0]) ? secondBounds : firstBounds;
            gapSize = rightBounds[0] - leftBounds[2];
            gapCenter = (leftBounds[2] + rightBounds[0]) / 2;
            var spanTop = Math.max(firstBounds[1], secondBounds[1]);
            var spanBottom = Math.min(firstBounds[3], secondBounds[3]);
            crossSize = spanTop - spanBottom;
            crossCenter = (spanTop + spanBottom) / 2;
        }
        if (gapSize <= 0) return null;

        /* 縦に積むオブジェクトは横幅がアキよりずっと広いことが多く、合計の幅だけを基準にすると記号がアキからはみ出すので、アキで頭打ちにする
           Stacked objects are often far wider than the gap, so the total width alone makes marks overflow it; cap the basis at the gap */
        var sizeBasis = isVertical ? Math.min(crossSize, gapSize) : crossSize;
        var usesFullHeight = (heightPercent === null || typeof heightPercent === "undefined");
        var markHeight = usesFullHeight ? sizeBasis : (sizeBasis * (heightPercent / 100));

        return {
            gapSize: gapSize,
            centerX: (isVertical ? crossCenter : gapCenter) + (offsetX || 0),
            centerY: (isVertical ? gapCenter : crossCenter) + (offsetY || 0),
            totalHeight: sizeBasis, /* 記号の高さの基準（縦の並びでは合計の幅とアキの小さい方）/ basis of the mark height (the smaller of the total width and the gap when stacked) */
            height: markHeight,
            width: widthPt
        };
    }

    /**
     * 隣り合う組を走査し、最も狭いアキと最も低い合計高さ（縦の並びでは、合計の幅とアキの小さい方の最小値）を求めます。
     *
     * @param {PageItem[]} sortedItems - 並びの順に並べたアイテム。
     * @param {boolean} isVertical - 縦の並びなら true。
     * @returns {object} minGapWidth / minTotalHeight を持つオブジェクト。アキのある組がなければ null。
     */
    function measureNarrowestGap(sortedItems, isVertical) {
        var minGapWidth = null;
        var minTotalHeight = null;

        for (var i = 0; i < sortedItems.length - 1; i++) {
            var placement = computePlacementBetweenItems(sortedItems[i], sortedItems[i + 1], isVertical, null, 0, 0, 0);
            if (!placement) continue;

            var gapWidth = placement.gapSize;
            if (minGapWidth === null || gapWidth < minGapWidth) {
                minGapWidth = gapWidth;
            }
            if (minTotalHeight === null || placement.totalHeight < minTotalHeight) {
                minTotalHeight = placement.totalHeight;
            }
        }

        if (minGapWidth === null) return null;
        return { minGapWidth: minGapWidth, minTotalHeight: minTotalHeight };
    }

    // =========================================
    // 形状定義 / Shape definitions
    // =========================================

    /* 形状の設定の既定値。各形状には、既定と違う項目だけを書きます / Shared defaults; each shape lists only what differs */
    var SHAPE_CONFIG_DEFAULTS = {
        symbol: "",                   /* ラジオボタンの表記 / radio button label */
        helpTip: "",                  /* ラジオボタンの tooltip / radio button tooltip */
        enableCapPanel: true,         /* ［先端］パネル / End Style panel */
        enableStrokeInput: true,      /* ［線幅］（有効なら下限も検証）/ stroke width, validated against the minimum */
        enableHeightInput: false,     /* ［高さ］/ height */
        enableMirror: false,          /* ［左右逆］/ mirror */
        enableGap: false,             /* ［間隔］/ gap */
        enableInset: false,           /* ［凹み］/ inset */
        enableRoundCorners: false,    /* ［角丸］/ rounded corners */
        enableAngle: false,           /* ［角度］/ angle */
        enableFlatChevron: false,     /* ［天地を水平に］/ flat chevron */
        defaultRoundCorners: false,   /* ［角丸］の初期値 / rounded corners starts checked */
        changesSelection: false,      /* 作成時にメニューコマンドで選択を変えるか / whether creation drives menu commands on the selection */
        defaultHeightPercent: 0,
        defaultGap: -1,
        defaultStrokePt: 0.6,
        /* 線幅を引き継ぐ組。同じ組の形状どうしでは、切り替えても線幅を保つ / shapes in the same group keep the stroke width across switches */
        strokeWidthGroup: "line",
        defaultAngle: 0,
        /* 幅の自動計算：basis が "gap" なら最も狭いアキ、"height" なら高さ（％）を掛けた合計高さに ratio を掛ける
           Automatic width: ratio × the narrowest gap ("gap"), or × the total height scaled by the height percentage ("height") */
        autoWidth: { basis: "gap", ratio: AUTO_WIDTH_GAP_RATIO },
        createMark: null              /* 記号を作成する関数 / function that draws the mark */
    };

    /**
     * 既定値に、形状ごとの設定を重ねたオブジェクトを返します。
     *
     * @param {object} overrides - 既定値と違う項目。
     * @returns {object} 形状の設定。
     */
    function withShapeDefaults(overrides) {
        var shapeConfig = {};
        var settingKey;
        for (settingKey in SHAPE_CONFIG_DEFAULTS) {
            if (SHAPE_CONFIG_DEFAULTS.hasOwnProperty(settingKey)) shapeConfig[settingKey] = SHAPE_CONFIG_DEFAULTS[settingKey];
        }
        for (settingKey in overrides) {
            if (overrides.hasOwnProperty(settingKey)) shapeConfig[settingKey] = overrides[settingKey];
        }
        return shapeConfig;
    }

    /* 形状ごとの設定 / Per-shape settings */
    var SHAPE_CONFIG = {
        triangle: withShapeDefaults({
            symbol: "▶",
            enableCapPanel: false,
            /* 塗りだけで描くので線幅は使いません / Drawn as a fill only, so the stroke width is unused */
            enableStrokeInput: false,
            enableHeightInput: true,
            enableMirror: true,
            enableInset: true,
            enableRoundCorners: true,
            defaultRoundCorners: true,
            defaultHeightPercent: 30,
            defaultStrokePt: 0.3,
            autoWidth: { basis: "height", ratio: 1 },
            createMark: createTriangleMark
        }),
        chevron: withShapeDefaults({
            symbol: ">",
            enableHeightInput: true,
            enableMirror: true,
            enableFlatChevron: true,
            defaultHeightPercent: 50,
            autoWidth: { basis: "height", ratio: AUTO_WIDTH_CHEVRON_HEIGHT_RATIO },
            createMark: createChevronMark
        }),
        doubleChevron: withShapeDefaults({
            symbol: ">>",
            enableHeightInput: true,
            enableMirror: true,
            enableGap: true,
            enableFlatChevron: true,
            defaultHeightPercent: 50,
            defaultGap: 0,
            /* 幅は山形1つ分。全体の幅は「幅×2＋間隔」になります / The width is per chevron; the pair spans width × 2 + gap */
            autoWidth: { basis: "height", ratio: AUTO_WIDTH_CHEVRON_HEIGHT_RATIO },
            createMark: createDoubleChevronMark
        }),
        dash: withShapeDefaults({
            symbol: "─",
            createMark: createDashMark
        }),
        arrow: withShapeDefaults({
            symbol: "→",
            enableHeightInput: true,
            enableMirror: true,
            defaultHeightPercent: 30,
            createMark: createArrowMark
        }),
        solidArrow: withShapeDefaults({
            symbol: "➡",
            helpTip: getLabel("tooltip.solidArrow", [SOLID_ARROW_HEIGHT_TO_STROKE_RATIO]),
            /* 天地は線幅から決まるため、高さ（％）は使いません（enableHeightInput は既定の false）/ The height comes from the stroke width, so the percentage stays disabled */
            enableCapPanel: false,
            enableMirror: true,
            changesSelection: true,
            defaultStrokePt: 3.6,
            /* 線幅は軸の太さなので、ほかの線の形状とは別に覚える / the stroke is the shaft thickness, so it is kept apart from the line shapes */
            strokeWidthGroup: "solidArrow",
            createMark: createSolidArrowMark
        }),
        arrowSlash: withShapeDefaults({
            symbol: getLabel("radio.arrowSlash"),
            enableHeightInput: true,
            enableMirror: true,
            enableAngle: true,
            defaultHeightPercent: 50,
            defaultAngle: SLASH_ANGLE_DEFAULT,
            createMark: createArrowSlashMark
        }),
        plus: withShapeDefaults({
            symbol: "＋",
            autoWidth: { basis: "gap", ratio: AUTO_WIDTH_GAP_RATIO_SMALL },
            createMark: createPlusMark
        }),
        multiply: withShapeDefaults({
            symbol: "×",
            autoWidth: { basis: "gap", ratio: AUTO_WIDTH_GAP_RATIO_SMALL },
            createMark: createMultiplyMark
        })
    };

    /* ［形状］パネルに並べる順。先頭が初期選択 / Order in the Shape panel; the first one starts selected */
    var SHAPE_ORDER = ["triangle", "chevron", "doubleChevron", "dash", "arrow", "solidArrow", "arrowSlash", "plus", "multiply"];

    // =========================================
    // パス作成のヘルパー / Path creation helpers
    // =========================================

    /**
     * 記号を作成するレイヤー（作業レイヤー）を返します。
     *
     * @returns {Layer} 作業レイヤー。
     */
    function getTargetLayer() {
        return app.activeDocument.activeLayer;
    }

    /**
     * 記号の色を作成します。
     *
     * @returns {CMYKColor} 記号の色。
     */
    function createMarkColor() {
        var markColor = new CMYKColor();
        markColor.cyan = MARK_COLOR_CMYK[0];
        markColor.magenta = MARK_COLOR_CMYK[1];
        markColor.yellow = MARK_COLOR_CMYK[2];
        markColor.black = MARK_COLOR_CMYK[3];
        return markColor;
    }

    /**
     * 線端（と角の形状）を設定します。
     *
     * @param {PathItem} pathItem - 対象のパス。
     * @param {object} endStyle - round（丸型にするか）/ join（角の形状も設定するか）/ flatWhenNotRound（丸型でないとき線端なし・マイターを明示するか）。
     * @returns {void}
     */
    function applyStrokeEnds(pathItem, endStyle) {
        if (endStyle.round) {
            pathItem.strokeCap = StrokeCap.ROUNDENDCAP;
            if (endStyle.join) pathItem.strokeJoin = StrokeJoin.ROUNDENDJOIN;
            return;
        }
        if (endStyle.flatWhenNotRound) {
            pathItem.strokeCap = StrokeCap.BUTTENDCAP;
            if (endStyle.join) pathItem.strokeJoin = StrokeJoin.MITERENDJOIN;
        }
    }

    /**
     * 線だけの開いたパスを作成します。
     *
     * @param {number[][]} points - アンカーポイントの配列。
     * @param {number} strokeWidthPt - 線幅（pt）。
     * @param {object} [endStyle] - applyStrokeEnds に渡す線端の指定。省略時は線端を変えません。
     * @returns {PathItem} 作成したパス。
     */
    function createStrokedPath(points, strokeWidthPt, endStyle) {
        var strokedPath = getTargetLayer().pathItems.add();
        strokedPath.setEntirePath(points);
        strokedPath.closed = false;
        strokedPath.filled = false;
        strokedPath.stroked = true;
        strokedPath.strokeWidth = strokeWidthPt;
        strokedPath.strokeColor = createMarkColor();
        if (endStyle) applyStrokeEnds(strokedPath, endStyle);
        return strokedPath;
    }

    /**
     * 2点を結ぶ直線を、入力値の線幅と線端で作成します。
     *
     * @param {number[]} startPoint - 始点。
     * @param {number[]} endPoint - 終点。
     * @param {object} markSettings - 検証済みの入力値。
     * @returns {PathItem} 作成したパス。
     */
    function createStrokedLine(startPoint, endPoint, markSettings) {
        return createStrokedPath([startPoint, endPoint], markSettings.strokeWidthPt, { round: markSettings.roundEnds });
    }

    /**
     * 塗りだけの閉じたパスを作成します。
     *
     * @param {number[][]} points - アンカーポイントの配列。
     * @returns {PathItem} 作成したパス。
     */
    function createFilledPath(points) {
        var filledPath = getTargetLayer().pathItems.add();
        filledPath.setEntirePath(points);
        filledPath.closed = true;
        filledPath.filled = true;
        filledPath.fillColor = createMarkColor();
        filledPath.stroked = false;
        return filledPath;
    }

    /**
     * 複数のアイテムを1つのグループにまとめます。
     *
     * @param {PageItem[]} pageItems - まとめるアイテムの配列。
     * @returns {GroupItem} 作成したグループ。
     */
    function groupPageItems(pageItems) {
        var markGroup = getTargetLayer().groupItems.add();
        for (var i = 0; i < pageItems.length; i++) {
            pageItems[i].move(markGroup, ElementPlacement.INSIDE);
        }
        return markGroup;
    }

    /**
     * 角丸のライブエフェクトを適用します。
     * 効果はプラグイン側で解釈されるため、適用に失敗しても角丸なしで続行します。
     *
     * @param {PageItem} pageItem - 対象のアイテム。
     * @param {number} radiusPt - 角丸の半径（pt）。
     * @returns {void}
     */
    function applyRoundCornersEffect(pageItem, radiusPt) {
        runSafely(function () {
            pageItem.applyEffect('<LiveEffect name="Adobe Round Corners"><Dict data="R radius ' + radiusPt + ' "/></LiveEffect>');
        }, getLabel("log.applyRoundCorners"));
    }

    // =========================================
    // 白フチ / White outline
    // =========================================

    /* 白フチの角の形状の並び（ラジオボタンの順）/ White outline joins in radio button order */
    var WHITE_EDGE_JOIN_TYPES = ["miter", "round"];

    /* ［パスのオフセット］の角の形状の値（jntp）/ Offset Path join codes (jntp) */
    var OFFSET_PATH_JOIN_CODES = { round: 0, miter: 2 };

    /**
     * アイテムの中のパスを集めます（グループ・複合パスの中も含む）。
     *
     * @param {PageItem} pageItem - 対象のアイテム。
     * @param {PathItem[]} foundPaths - 集めたパスの格納先。
     * @returns {PathItem[]} foundPaths。
     */
    function collectPathItems(pageItem, foundPaths) {
        if (pageItem.typename === "PathItem") {
            foundPaths.push(pageItem);
        } else if (pageItem.typename === "GroupItem") {
            for (var i = 0; i < pageItem.pageItems.length; i++) collectPathItems(pageItem.pageItems[i], foundPaths);
        } else if (pageItem.typename === "CompoundPathItem") {
            for (var j = 0; j < pageItem.pathItems.length; j++) collectPathItems(pageItem.pathItems[j], foundPaths);
        }
        return foundPaths;
    }

    /**
     * 白（グレー 0%）を返します。
     *
     * @returns {GrayColor} 白。
     */
    function createWhiteColor() {
        var whiteColor = new GrayColor();
        whiteColor.gray = 0;
        return whiteColor;
    }

    /**
     * ［パスのオフセット］効果を掛けます。
     *
     * @param {PageItem} pageItem - 対象のアイテム。
     * @param {{offset: number, joinType: string}} edgeStyle - オフセットの量（pt）と角の形状（"miter" / "round"）。
     * @returns {void}
     */
    function applyOffsetPath(pageItem, edgeStyle) {
        pageItem.applyEffect('<LiveEffect name="Adobe Offset Path"><Dict data="R mlim 4 R ofst ' + edgeStyle.offset
            + ' I jntp ' + OFFSET_PATH_JOIN_CODES[edgeStyle.joinType] + ' "/><\/LiveEffect>');
    }

    /**
     * 指定したアイテムだけを選択し、画面を更新します（効果のメニューコマンドの前に呼ぶ）。
     *
     * @param {PageItem[]} pageItems - 選択するアイテム。
     * @returns {void}
     */
    function selectOnlyForMenuCommand(pageItems) {
        app.activeDocument.selection = null;
        for (var i = 0; i < pageItems.length; i++) pageItems[i].selected = true;
        app.redraw();
    }

    /**
     * 記号の白い複製を作り、線のあるパスに1本ずつ［パスのアウトライン］効果を掛けます。
     * 部品が複数ある記号は、部品をすべてレイヤー直下へ出してから新しいグループにまとめ、［パスファインダー（合体）］で1つの輪郭にします。
     * 入れ子のグループの中で効果のメニューコマンドを実行すると一番外側のグループに付くこと、
     * グループに掛けた［パスのアウトライン］は［合体］より後に効くことから、この順で組みます（RectangleToArrow と同じ）。
     * 部品を出したあとの空のグループには戻さず、削除します（空になったグループに戻すと処理が終わらなくなる）。
     *
     * @param {PageItem} markItem - 作業レイヤー直下にある記号。
     * @returns {PageItem} 白い複製（作業レイヤー直下。部品が複数なら新しいグループ）。
     */
    function createWhiteOutlineSource(markItem) {
        var targetLayer = getTargetLayer();
        var whiteCopy = markItem.duplicate();
        var copyPaths = collectPathItems(whiteCopy, []);
        var strokedPaths = [];
        for (var i = 0; i < copyPaths.length; i++) {
            if (copyPaths[i].filled) copyPaths[i].fillColor = createWhiteColor();
            if (copyPaths[i].stroked) {
                copyPaths[i].strokeColor = createWhiteColor();
                strokedPaths.push(copyPaths[i]);
            }
        }

        if (whiteCopy.typename !== "GroupItem") {
            if (strokedPaths.length > 0) {
                selectOnlyForMenuCommand([whiteCopy]);
                app.executeMenuCommand("Live Outline Stroke");
            }
            return whiteCopy;
        }

        /* 部品をレイヤー直下へ出し、空になった複製のグループは消す / move the parts to the layer's top level and drop the emptied copy group */
        for (var j = 0; j < copyPaths.length; j++) copyPaths[j].move(targetLayer, ElementPlacement.PLACEATBEGINNING);
        removeItemSafely(whiteCopy, getLabel("log.addWhiteEdge"));
        if (strokedPaths.length > 0) {
            selectOnlyForMenuCommand(strokedPaths);
            app.executeMenuCommand("Live Outline Stroke");
        }

        var unitedGroup = targetLayer.groupItems.add();
        for (var k = 0; k < copyPaths.length; k++) copyPaths[k].move(unitedGroup, ElementPlacement.PLACEATEND);
        selectOnlyForMenuCommand([unitedGroup]);
        app.executeMenuCommand("Live Pathfinder Add");
        return unitedGroup;
    }

    /**
     * 記号の背面に白い複製を置き、［パスのアウトライン］と［パスのオフセット］効果で白フチにします。記号と白フチはグループにします。
     * 線のままでは［パスのオフセット］が線幅を含まないので、線のある記号は先に［パスのアウトライン］を掛け、
     * 部品が複数ある記号は［合体］で1つの輪郭にしてからオフセットします（部品ごとにオフセットすると先端が四角くはみ出す）。
     * ［パスのアウトライン］は XML（applyEffect）では付かないので、選択してメニューコマンドで掛けます（呼び出し側の createMarks で選択を退避・復元）。
     *
     * @param {PageItem} markItem - 作業レイヤー直下にある記号。
     * @param {{offset: number, joinType: string}} edgeStyle - 白フチのオフセット（pt）と角の形状。
     * @returns {GroupItem} 記号と白フチのグループ。
     */
    function addWhiteEdgeBehind(markItem, edgeStyle) {
        var whiteEdge = createWhiteOutlineSource(markItem);
        applyOffsetPath(whiteEdge, edgeStyle);

        var edgeGroup = getTargetLayer().groupItems.add();
        /* 後から PLACEATEND で入れたほうが背面になる / the later PLACEATEND item ends up behind */
        markItem.move(edgeGroup, ElementPlacement.PLACEATEND);
        whiteEdge.move(edgeGroup, ElementPlacement.PLACEATEND);
        return edgeGroup;
    }

    // =========================================
    // 形状の作成 / Shape creation
    // =========================================
    // 各 create…Mark() は、配置情報（computePlacementBetweenItems の戻り値）と
    // 検証済みの入力値（readMarkSettings の戻り値）を受け取ります。
    // Each create…Mark() takes the placement (from computePlacementBetweenItems)
    // and the validated settings (from readMarkSettings).

    /**
     * ▶ の角丸半径を求めます。
     *
     * @param {number} width - 幅（pt）。
     * @param {number} height - 高さ（pt）。
     * @param {number} insetPt - 凹み（pt）。
     * @returns {number} 角丸の半径（pt）。
     */
    function getTriangleCornerRadius(width, height, insetPt) {
        var radius = Math.min(width, height) * TRIANGLE_CORNER_RADIUS_RATIO;
        if (insetPt > 0) {
            radius = Math.min(radius, insetPt * 0.45);
        }
        return Math.max(1, radius);
    }

    /**
     * ▶（塗りの三角形）を作成します。凹みを指定すると左辺がへこんだ形になります。
     *
     * @param {object} placement - 配置情報。
     * @param {object} markSettings - 検証済みの入力値。
     * @returns {PathItem} 作成したパス。
     */
    function createTriangleMark(placement, markSettings) {
        var centerX = placement.centerX;
        var centerY = placement.centerY;
        var width = placement.width;
        var height = placement.height;
        var inset = Math.max(0, Math.min(markSettings.insetPt, width * MAX_INSET_RATIO));
        var leftX = centerX - width / 2;
        var rightX = centerX + width / 2;
        var halfHeight = height / 2;

        var points = (inset > 0)
            ? [[rightX, centerY], [leftX, centerY + halfHeight], [leftX + inset, centerY], [leftX, centerY - halfHeight]]
            : [[rightX, centerY], [leftX, centerY + halfHeight], [leftX, centerY - halfHeight]];

        var trianglePath = createFilledPath(points);
        if (markSettings.roundCorners) {
            applyRoundCornersEffect(trianglePath, getTriangleCornerRadius(width, height, inset));
        }
        return trianglePath;
    }

    /**
     * 矢じりの奥行き（水平方向の長さ）を求めます。
     * 高さの半分を基本としつつ、矢じりが幅からはみ出さないよう上限を設けます。
     *
     * @param {number} width - 幅（pt）。
     * @param {number} height - 高さ（pt）。
     * @returns {number} 矢じりの奥行き（pt）。
     */
    function getArrowHeadDepth(width, height) {
        var headDepth = height / 2;
        if (width > 0) headDepth = Math.min(headDepth, width * MAX_ARROW_HEAD_RATIO);
        return headDepth;
    }

    /**
     * →（線の矢印）を作成します。
     *
     * @param {object} placement - 配置情報。
     * @param {object} markSettings - 検証済みの入力値。
     * @returns {GroupItem} 作成したグループ。
     */
    function createArrowMark(placement, markSettings) {
        var centerX = placement.centerX;
        var centerY = placement.centerY;
        var width = placement.width;
        var headHalfHeight = placement.height / 2;
        var headDepth = getArrowHeadDepth(width, placement.height);
        var tipX = centerX + width / 2;

        /* 軸の端は矢じりの線に隠れる位置で止め、頂点とは重ねない / stop the shaft inside the head's stroke, short of the vertex */
        var shaftEndX = tipX - markSettings.strokeWidthPt * ARROW_SHAFT_TIP_INSET_RATIO;
        var shaft = createStrokedLine([centerX - width / 2, centerY], [shaftEndX, centerY], markSettings);

        var head = createStrokedPath([
            [tipX - headDepth, centerY + headHalfHeight],
            [tipX, centerY],
            [tipX - headDepth, centerY - headHalfHeight]
        ], markSettings.strokeWidthPt, { round: markSettings.roundEnds, join: true });

        return groupPageItems([shaft, head]);
    }

    /**
     * ➡（塗りの矢印）を作成します。
     * 高さ（％）は使わず、線幅を軸の太さとし、矢じりの天地を線幅から求めます。
     *
     * @param {object} placement - 配置情報。
     * @param {object} markSettings - 検証済みの入力値。
     * @returns {PageItem} 作成したアイテム。
     */
    function createSolidArrowMark(placement, markSettings) {
        var centerX = placement.centerX;
        var centerY = placement.centerY;
        var width = placement.width;
        var shaftWidthPt = markSettings.strokeWidthPt;
        var height = shaftWidthPt * SOLID_ARROW_HEIGHT_TO_STROKE_RATIO;
        var headHalfHeight = height / 2;
        var headDepth = getArrowHeadDepth(width, height);
        var tipX = centerX + width / 2;

        var shaft = createStrokedPath([
            [centerX - width / 2, centerY],
            [tipX - headDepth, centerY]
        ], shaftWidthPt);

        var head = createFilledPath([
            [tipX - headDepth, centerY - headHalfHeight],
            [tipX, centerY],
            [tipX - headDepth, centerY + headHalfHeight]
        ]);

        return mergeSolidArrowParts(shaft, head);
    }

    /**
     * ➡ の軸と矢じりを、アウトライン化と合体で1つのパスにまとめます。
     * 選択状態を使うメニューコマンドを呼ぶため、呼び出し側（createMarks）で選択を退避・復元します。
     * メニューコマンドは失敗しても例外の中身が読めないので、ここでは受け止めてフォールバックへ回します。
     * 合成できなかった場合も、軸と矢じりを取り残さないよう1つのグループにまとめて返します。
     *
     * @param {PathItem} shaft - 軸（線）。
     * @param {PathItem} head - 矢じり（塗り）。
     * @returns {PageItem} 合成後のアイテム。
     */
    function mergeSolidArrowParts(shaft, head) {
        var activeDoc = app.activeDocument;
        var outlinedShaft = shaft;

        try {
            activeDoc.selection = [shaft];
            app.executeMenuCommand("Live Outline Stroke");
            if (activeDoc.selection.length > 0) {
                outlinedShaft = activeDoc.selection[0];
            }

            activeDoc.selection = [outlinedShaft, head];
            app.executeMenuCommand("group");
            app.executeMenuCommand("Live Pathfinder Add");

            /* 1つにまとまったときだけ成功とみなす / Treat it as merged only when a single item is left */
            if (activeDoc.selection.length === 1) {
                return activeDoc.selection[0];
            }
        } catch (e) {
            logScriptError(getLabel("log.mergeSolidArrow"), e);
        }

        /* メニューコマンドが効かなかった場合のフォールバック / Fallback when the menu commands did not take effect */
        var fallbackGroup = null;
        runSafely(function () {
            fallbackGroup = groupPageItems([outlinedShaft, head]);
        }, getLabel("log.mergeSolidArrow"));

        return fallbackGroup || outlinedShaft;
    }

    /**
     * ＿\（横線＋斜線）を作成します。
     *
     * @param {object} placement - 配置情報。
     * @param {object} markSettings - 検証済みの入力値。
     * @returns {PathItem} 作成したパス。
     */
    function createArrowSlashMark(placement, markSettings) {
        var centerY = placement.centerY;
        var width = placement.width;
        var rise = placement.height / 2;
        var leftX = placement.centerX - width / 2;
        var tipX = placement.centerX + width / 2;

        var slashAngle = markSettings.angleDeg;
        if (isNaN(slashAngle) || slashAngle <= 0) slashAngle = SLASH_ANGLE_DEFAULT;
        if (slashAngle >= SLASH_ANGLE_MAX) slashAngle = SLASH_ANGLE_MAX;

        var slashDx = rise / Math.tan(slashAngle * Math.PI / 180);
        if (!isFinite(slashDx) || slashDx <= 0) slashDx = rise;

        var slashTopX = tipX - slashDx;
        if (slashTopX <= leftX) {
            slashTopX = leftX + Math.max(markSettings.strokeWidthPt, width * 0.15);
        }

        return createStrokedPath([
            [leftX, centerY],
            [tipX, centerY],
            [slashTopX, centerY + rise]
        ], markSettings.strokeWidthPt, { round: markSettings.roundEnds, join: true, flatWhenNotRound: true });
    }

    /**
     * 天地を水平にした > の腕を1本作成します。
     *
     * @param {number} startX - 左端の X 座標。
     * @param {number} startY - 左端の Y 座標。
     * @param {number} tipX - 先端の X 座標。
     * @param {number} tipY - 先端の Y 座標。
     * @param {number} thickness - 腕の太さ（pt）。
     * @returns {PathItem} 作成したパス。
     */
    function createFlatChevronArm(startX, startY, tipX, tipY, thickness) {
        return createFilledPath([
            [startX, startY],
            [startX + thickness, startY],
            [tipX, tipY],
            [tipX - thickness, tipY]
        ]);
    }

    /**
     * > を1つ作成します。［天地を水平に］がONなら塗りの形状、OFFなら線で描きます。
     *
     * @param {number} centerX - 中心の X 座標。
     * @param {number} centerY - 中心の Y 座標。
     * @param {number} width - 山形1つ分の幅（pt）。
     * @param {number} height - 高さ（pt）。
     * @param {object} markSettings - 検証済みの入力値。
     * @returns {PageItem} 作成したアイテム。
     */
    function createSingleChevron(centerX, centerY, width, height, markSettings) {
        var leftX = centerX - width / 2;
        var tipX = centerX + width / 2;
        var halfHeight = height / 2;

        if (markSettings.flatChevron) {
            return groupPageItems([
                createFlatChevronArm(leftX, centerY + halfHeight, tipX, centerY, markSettings.strokeWidthPt),
                createFlatChevronArm(leftX, centerY - halfHeight, tipX, centerY, markSettings.strokeWidthPt)
            ]);
        }

        return createStrokedPath([
            [leftX, centerY + halfHeight],
            [tipX, centerY],
            [leftX, centerY - halfHeight]
        ], markSettings.strokeWidthPt, { round: markSettings.roundEnds, join: true });
    }

    /**
     * >（山形）を作成します。
     *
     * @param {object} placement - 配置情報。
     * @param {object} markSettings - 検証済みの入力値。
     * @returns {PageItem} 作成したアイテム。
     */
    function createChevronMark(placement, markSettings) {
        return createSingleChevron(placement.centerX, placement.centerY, placement.width, placement.height, markSettings);
    }

    /**
     * >>（二重の山形）を作成します。幅は山形1つ分で、2つの間を［間隔］だけ空けます。
     *
     * @param {object} placement - 配置情報。
     * @param {object} markSettings - 検証済みの入力値。
     * @returns {GroupItem} 作成したグループ。
     */
    function createDoubleChevronMark(placement, markSettings) {
        var centerOffset = (placement.width + markSettings.chevronGapPt) / 2;
        return groupPageItems([
            createSingleChevron(placement.centerX - centerOffset, placement.centerY, placement.width, placement.height, markSettings),
            createSingleChevron(placement.centerX + centerOffset, placement.centerY, placement.width, placement.height, markSettings)
        ]);
    }

    /**
     * ─（横線）を作成します。
     *
     * @param {object} placement - 配置情報。
     * @param {object} markSettings - 検証済みの入力値。
     * @returns {PathItem} 作成したパス。
     */
    function createDashMark(placement, markSettings) {
        var halfWidth = placement.width / 2;
        return createStrokedLine(
            [placement.centerX - halfWidth, placement.centerY],
            [placement.centerX + halfWidth, placement.centerY],
            markSettings
        );
    }

    /**
     * ＋（十字）を作成します。
     *
     * @param {object} placement - 配置情報。
     * @param {object} markSettings - 検証済みの入力値。
     * @returns {GroupItem} 作成したグループ。
     */
    function createPlusMark(placement, markSettings) {
        var centerX = placement.centerX;
        var centerY = placement.centerY;
        var halfWidth = placement.width / 2;

        return groupPageItems([
            createStrokedLine([centerX - halfWidth, centerY], [centerX + halfWidth, centerY], markSettings),
            createStrokedLine([centerX, centerY + halfWidth], [centerX, centerY - halfWidth], markSettings)
        ]);
    }

    /**
     * ×（斜め十字）を作成します。＋ を45°回転させた形です。
     *
     * ほかの形状と違い、幅は実寸ではなく ＋ と同じ腕の長さを表します（描画幅は幅 × 0.707）。
     * 実寸で揃えると ＋ より大きく見えるため、意図的にこの基準にしています。
     *
     * Unlike the other shapes, the width here is the arm length shared with the plus sign, not the drawn width.
     * Matching the drawn width would make it look larger than the plus sign, so this is intentional.
     *
     * @param {object} placement - 配置情報。
     * @param {object} markSettings - 検証済みの入力値。
     * @returns {GroupItem} 作成したグループ。
     */
    function createMultiplyMark(placement, markSettings) {
        var centerX = placement.centerX;
        var centerY = placement.centerY;
        var diagonalOffset = (placement.width / 2) * Math.SQRT2 / 2;

        return groupPageItems([
            createStrokedLine([centerX - diagonalOffset, centerY + diagonalOffset], [centerX + diagonalOffset, centerY - diagonalOffset], markSettings),
            createStrokedLine([centerX - diagonalOffset, centerY - diagonalOffset], [centerX + diagonalOffset, centerY + diagonalOffset], markSettings)
        ]);
    }

    // =========================================
    // 記号の作成 / Creating marks
    // =========================================

    /**
     * 点を、中心のまわりに時計回りに90°回した位置を返します。
     *
     * @param {number[]} point - 元の点 [X, Y]。
     * @param {number} centerX - 回転の中心の X 座標。
     * @param {number} centerY - 回転の中心の Y 座標。
     * @returns {number[]} 回した点 [X, Y]。
     */
    function rotatePointClockwise(point, centerX, centerY) {
        return [centerX + (point[1] - centerY), centerY - (point[0] - centerX)];
    }

    /**
     * 記号を、配置の中心のまわりに時計回りに90°回します（右向きの記号が下向きになります）。
     * rotate() の中心はバウンズの中心で、＿\ のように記号の中心とずれる形状があるため、アンカーポイントとハンドルを直接書き換えます。
     *
     * @param {PageItem} markItem - 対象の記号。
     * @param {number} centerX - 回転の中心の X 座標。
     * @param {number} centerY - 回転の中心の Y 座標。
     * @returns {void}
     */
    function turnMarkClockwise(markItem, centerX, centerY) {
        var markPaths = collectPathItems(markItem, []);
        for (var i = 0; i < markPaths.length; i++) {
            var pathPoints = markPaths[i].pathPoints;
            for (var j = 0; j < pathPoints.length; j++) {
                var pathPoint = pathPoints[j];
                /* 3つとも読んでから書く / read all three before writing */
                var anchor = pathPoint.anchor;
                var leftDirection = pathPoint.leftDirection;
                var rightDirection = pathPoint.rightDirection;
                pathPoint.anchor = rotatePointClockwise(anchor, centerX, centerY);
                pathPoint.leftDirection = rotatePointClockwise(leftDirection, centerX, centerY);
                pathPoint.rightDirection = rotatePointClockwise(rightDirection, centerX, centerY);
            }
        }
    }

    /**
     * 隣り合う2つのオブジェクトの間に記号を1つ作成し、［左右逆］がONなら反転し、［白フチ］がONなら白フチを付けます。
     * 縦の並びでは、右向きに作った記号を下向きに回します（［左右逆］なら上向き）。
     *
     * @param {PageItem} firstItem - 1つ目のアイテム。
     * @param {PageItem} secondItem - 2つ目のアイテム。
     * @param {boolean} isVertical - 縦の並びなら true。
     * @param {object} markSettings - 検証済みの入力値。
     * @returns {PageItem} 作成したアイテム。アキがない場合は null。
     */
    function createMarkBetweenItems(firstItem, secondItem, isVertical, markSettings) {
        var placement = computePlacementBetweenItems(firstItem, secondItem, isVertical, markSettings.heightPercent, markSettings.widthPt, markSettings.offsetX, markSettings.offsetY);
        if (!placement) return null;

        var markItem = markSettings.shapeConfig.createMark(placement, markSettings);
        if (markSettings.mirror) {
            markItem.resize(-100, 100, true, true, true, true, 100, Transformation.CENTER);
        }
        if (isVertical) {
            turnMarkClockwise(markItem, placement.centerX, placement.centerY);
        }
        /* 反転・回転したあとの記号から複製する / copy the mark after mirroring and turning */
        if (markSettings.whiteEdge) {
            markItem = addWhiteEdgeBehind(markItem, markSettings.whiteEdgeStyle);
        }
        return markItem;
    }

    /**
     * 隣り合うすべての組に記号を作成します。
     *
     * @param {PageItem[]} sortedItems - 並びの順に並べたアイテム。
     * @param {boolean} isVertical - 縦の並びなら true。
     * @param {object} markSettings - 検証済みの入力値。
     * @returns {PageItem[]} 作成したアイテムの配列。
     */
    function createMarks(sortedItems, isVertical, markSettings) {
        var createdItems = [];

        /* ➡ と白フチは選択状態を使うメニューコマンドを呼ぶため、ここで1回だけ退避・復元する / The solid arrow and the white outline drive menu commands, so save and restore the selection once */
        var previousSelection = (markSettings.shapeConfig.changesSelection || markSettings.whiteEdge)
            ? collectionToArray(app.activeDocument.selection)
            : null;

        try {
            for (var i = 0; i < sortedItems.length - 1; i++) {
                var markItem = createMarkBetweenItems(sortedItems[i], sortedItems[i + 1], isVertical, markSettings);
                if (markItem) createdItems.push(markItem);
            }
        } finally {
            if (previousSelection) restoreSelection(previousSelection);
        }
        return createdItems;
    }

    // =========================================
    // ダイアログの構築 / Building the dialog
    // =========================================

    /* 項目名の列にそろえるコントロール（項目名と、チェックボックスの字下げ用の空欄）/ Controls aligned to the label column */
    var labelColumnItems = [];

    /**
     * 項目名の列の幅を、いちばん長い項目名に合わせてそろえます。
     * フォントや言語で項目名の幅が変わるので、固定の幅ではなく文字列を測って決めます。
     *
     * @returns {void}
     */
    function fitLabelColumn() {
        var columnWidth = LABEL_COLUMN_WIDTH;
        var i;
        for (i = 0; i < labelColumnItems.length; i++) {
            var caption = labelColumnItems[i];
            if (caption.text === "") continue;
            var textWidth = caption.graphics.measureString(caption.text, caption.graphics.font)[0] + LABEL_COLUMN_PADDING;
            if (textWidth > columnWidth) columnWidth = Math.ceil(textWidth);
        }
        for (i = 0; i < labelColumnItems.length; i++) {
            labelColumnItems[i].preferredSize = [columnWidth, -1];
        }
    }

    /**
     * 項目名・入力欄・単位を1行にまとめて追加します。
     *
     * @param {Panel} parentPanel - 追加先のパネル。
     * @param {string} labelPath - 項目名のドットパス。
     * @param {string} unitText - 入力欄の右に置く単位表記。
     * @param {object} [unitInfo] - 単位情報（表示桁数に使います）。％や度など単位のない入力欄では null。
     * @param {string} [initialText] - 入力欄の初期値。省略時は空欄。
     * @returns {EditText} 追加した入力欄。行のグループは rowGroup、∧∨は stepperGroup、増減の設定は stepOptions で参照できます
     *     （増減量・下限は setupFieldStepper() で設定します）。
     */
    function addLabeledField(parentPanel, labelPath, unitText, unitInfo, initialText) {
        var fieldRowGroup = parentPanel.add("group");
        setupRow(fieldRowGroup, "left", FIELD_ROW_SPACING);

        var fieldCaption = fieldRowGroup.add("statictext", undefined, labelText(labelPath));
        fieldCaption.preferredSize = [LABEL_COLUMN_WIDTH, -1];
        fieldCaption.justify = "right";
        labelColumnItems.push(fieldCaption);

        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var stepperInputGroup = fieldRowGroup.add("group");
        stepperInputGroup.orientation = "row";
        stepperInputGroup.alignChildren = ["left", "center"];
        stepperInputGroup.spacing = 0;
        stepperInputGroup.margins = 0;
        var stepOptions = { step: 1 };
        var inputField;
        var stepperGroup = addStepper(stepperInputGroup, function () { return inputField; }, stepOptions);
        inputField = stepperInputGroup.add("edittext", undefined, initialText || "");
        inputField.characters = FIELD_CHARACTERS;
        inputField.rowGroup = fieldRowGroup;
        inputField.stepperGroup = stepperGroup;
        inputField.stepOptions = stepOptions;
        inputField.unitText = unitText;
        inputField.unitInfo = unitInfo || null;
        bindSteppedArrowKeys(inputField, stepperGroup);

        /* 確定時の書き換えでは onChanging が来ないので、確定したら同じ後処理を通す / Rewrites on commit fire no onChanging, so rerun it */
        inputField.onChange = function () {
            commitLabeledField(inputField);
        };

        fieldRowGroup.add("statictext", undefined, unitText);

        return inputField;
    }

    /**
     * 確定した入力欄の値をそろえ、onChanging と同じ後処理（プレビューの更新など）を通します。
     * 計算式は共通部品の change リスナーが先に計算済みなので、ここでは「1in」のような単位付きの値を欄の単位へ換算します。
     *
     * @param {EditText} inputField - addLabeledField() で作った入力欄。
     * @returns {void}
     */
    function commitLabeledField(inputField) {
        var evaluatedValue = evaluateArithmetic(inputField.text, inputField.unitText);
        if (!isNaN(evaluatedValue) && evaluatedValue !== parseFloat(inputField.text)) {
            inputField.text = String(roundDisplayValueForUnit(evaluatedValue, inputField.unitInfo));
        }
        if (inputField.onChanging) inputField.onChanging();
    }

    /**
     * ［形状］パネルを作成します。
     *
     * @param {Group} parentColumn - 追加先のカラム。
     * @param {object} dialogControls - コントロールを登録するオブジェクト。
     * @param {string} arrangementKey - 並びの向き（"horizontal" / "vertical"）。向きに関わる文言を選びます。
     * @returns {void}
     */
    function buildShapePanel(parentColumn, dialogControls, arrangementKey) {
        var shapePanel = parentColumn.add("panel", undefined, getLabel("panel.shape"));
        setupPanel(shapePanel, RADIO_SPACING);

        dialogControls.shapeRadios = {};
        for (var i = 0; i < SHAPE_ORDER.length; i++) {
            var shapeConfig = SHAPE_CONFIG[SHAPE_ORDER[i]];
            var shapeRadio = shapePanel.add("radiobutton", undefined, shapeConfig.symbol);
            if (shapeConfig.helpTip) shapeRadio.helpTip = shapeConfig.helpTip;
            dialogControls.shapeRadios[SHAPE_ORDER[i]] = shapeRadio;
        }
        dialogControls.shapeRadios[SHAPE_ORDER[0]].value = true;

        var mirrorGroup = shapePanel.add("group");
        setupRow(mirrorGroup, "left");
        mirrorGroup.margins = [0, MIRROR_ROW_TOP_MARGIN, 0, 0];

        dialogControls.mirrorCheckbox = mirrorGroup.add("checkbox", undefined, getLabel("checkbox.mirror." + arrangementKey));
    }

    /**
     * ［先端］パネルを作成します。
     *
     * @param {Group} parentColumn - 追加先のカラム。
     * @param {object} dialogControls - コントロールを登録するオブジェクト。
     * @returns {void}
     */
    function buildCapStylePanel(parentColumn, dialogControls) {
        var capStylePanel = parentColumn.add("panel", undefined, getLabel("panel.capStyle"));
        setupPanel(capStylePanel, RADIO_SPACING);

        dialogControls.capStylePanel = capStylePanel;
        dialogControls.capNoneRadio = capStylePanel.add("radiobutton", undefined, getLabel("radio.capNone"));
        dialogControls.capRoundRadio = capStylePanel.add("radiobutton", undefined, getLabel("radio.capRound"));
        dialogControls.capNoneRadio.value = true;
    }

    /**
     * ［オプション］パネルを作成します。
     * 入力欄の初期値は、形状に合わせて applyShapeDefaults() で入れます。
     *
     * @param {Group} parentColumn - 追加先のカラム。
     * @param {object} dialogControls - コントロールを登録するオブジェクト。
     * @param {string} arrangementKey - 並びの向き（"horizontal" / "vertical"）。向きに関わる文言を選びます。
     * @returns {void}
     */
    function buildOptionsPanel(parentColumn, dialogControls, arrangementKey) {
        var optionsPanel = parentColumn.add("panel", undefined, getLabel("panel.options"));
        setupPanel(optionsPanel, 6);

        /* 縦の並びでは記号を下向きに回すので、高さ（％）の欄は画面上の幅、幅の欄は高さになる
           Marks are turned downward in a vertical stack, so the height (%) field sets the on-screen width and the width field the height */
        var isVerticalLabels = (arrangementKey === "vertical");
        dialogControls.heightField = addLabeledField(optionsPanel, isVerticalLabels ? "fieldLabel.width" : "fieldLabel.height", "%", null);
        dialogControls.heightField.helpTip = getLabel("tooltip.height." + arrangementKey, [MAX_HEIGHT_PERCENT]);
        dialogControls.heightField.active = true;

        dialogControls.widthField = addLabeledField(optionsPanel, isVerticalLabels ? "fieldLabel.height" : "fieldLabel.width", rulerUnit.label, rulerUnit);
        dialogControls.widthField.helpTip = getLabel("tooltip.width");

        dialogControls.insetField = addLabeledField(optionsPanel, "fieldLabel.inset", rulerUnit.label, rulerUnit);
        dialogControls.insetField.helpTip = getLabel("tooltip.inset." + arrangementKey, [roundDisplayValue(MAX_INSET_RATIO * 100)]);

        dialogControls.gapField = addLabeledField(optionsPanel, "fieldLabel.gap", rulerUnit.label, rulerUnit);
        dialogControls.gapField.helpTip = getLabel("tooltip.gap");

        dialogControls.strokeField = addLabeledField(optionsPanel, "fieldLabel.strokeWidth", strokeUnit.label, strokeUnit);

        dialogControls.angleField = addLabeledField(optionsPanel, "fieldLabel.angle", "°", null);
        dialogControls.angleField.helpTip = getLabel("tooltip.angle", [SLASH_ANGLE_MAX]);

        var optionCheckboxGroup = optionsPanel.add("group");
        optionCheckboxGroup.orientation = "column";
        optionCheckboxGroup.alignChildren = ["left", "top"];
        optionCheckboxGroup.spacing = FIELD_ROW_SPACING;
        optionCheckboxGroup.margins = [OPTION_CHECKBOX_INDENT, OPTION_CHECKBOX_TOP_MARGIN, 0, 0];

        dialogControls.flatChevronCheckbox = optionCheckboxGroup.add("checkbox", undefined, getLabel("checkbox.flatChevron." + arrangementKey));
        dialogControls.flatChevronCheckbox.helpTip = getLabel("tooltip.flatChevron." + arrangementKey);

        dialogControls.roundCornersCheckbox = optionCheckboxGroup.add("checkbox", undefined, getLabel("checkbox.roundCorners"));
        dialogControls.roundCornersCheckbox.helpTip = getLabel("tooltip.roundCorners");
    }

    /**
     * ［位置調整］パネルを作成します。
     *
     * @param {Group} parentColumn - 追加先のカラム。
     * @param {object} dialogControls - コントロールを登録するオブジェクト。
     * @returns {void}
     */
    function buildPositionPanel(parentColumn, dialogControls) {
        var positionPanel = parentColumn.add("panel", undefined, getLabel("panel.position"));
        setupPanel(positionPanel, 6);

        dialogControls.offsetXField = addLabeledField(positionPanel, "fieldLabel.offsetX", rulerUnit.label, rulerUnit, "0");
        dialogControls.offsetXField.helpTip = getLabel("tooltip.offsetX");
        dialogControls.offsetYField = addLabeledField(positionPanel, "fieldLabel.offsetY", rulerUnit.label, rulerUnit, "0");
        dialogControls.offsetYField.helpTip = getLabel("tooltip.offsetY");
    }

    /**
     * ［白フチ］パネル（白フチのチェックボックス・オフセット・角の形状）を作成します。
     * 角の形状の初期値は、形状と先端に合わせて syncWhiteEdgeJoin() で選びます。
     *
     * @param {Group} parentColumn - 追加先のカラム。
     * @param {object} dialogControls - コントロールを登録するオブジェクト。
     * @returns {void}
     */
    function buildWhiteEdgePanel(parentColumn, dialogControls) {
        var whiteEdgePanel = parentColumn.add("panel", undefined, getLabel("panel.whiteEdge"));
        setupPanel(whiteEdgePanel, 6);

        /* チェックボックスは入力欄の列にそろえる / align the checkbox with the field column */
        var checkboxRow = whiteEdgePanel.add("group");
        setupRow(checkboxRow, "left", FIELD_ROW_SPACING);
        var checkboxIndent = checkboxRow.add("statictext", undefined, "");
        checkboxIndent.preferredSize = [LABEL_COLUMN_WIDTH, -1];
        labelColumnItems.push(checkboxIndent);
        dialogControls.whiteEdgeCheckbox = checkboxRow.add("checkbox", undefined, getLabel("checkbox.whiteEdge"));
        dialogControls.whiteEdgeCheckbox.helpTip = getLabel("tooltip.whiteEdge");

        dialogControls.whiteEdgeOffsetField = addLabeledField(whiteEdgePanel, "fieldLabel.whiteEdgeOffset", rulerUnit.label, rulerUnit);
        dialogControls.whiteEdgeOffsetField.helpTip = getLabel("tooltip.whiteEdgeOffset");
        setFieldFromPt(dialogControls.whiteEdgeOffsetField, WHITE_EDGE_DEFAULT_OFFSET_PT, rulerUnit);

        /* ラジオは同じ親の中だけ排他なので、縦に並べる列に2つとも入れる / radios are exclusive only within one parent, so both go in one column */
        var joinRow = whiteEdgePanel.add("group");
        setupRow(joinRow, "left", FIELD_ROW_SPACING);
        joinRow.alignChildren = ["left", "top"];
        var joinCaption = joinRow.add("statictext", undefined, labelText("fieldLabel.whiteEdgeJoin"));
        joinCaption.preferredSize = [LABEL_COLUMN_WIDTH, -1];
        joinCaption.justify = "right";
        labelColumnItems.push(joinCaption);
        var joinRadioColumn = joinRow.add("group");
        joinRadioColumn.orientation = "column";
        joinRadioColumn.alignChildren = ["left", "top"];
        joinRadioColumn.spacing = WHITE_EDGE_JOIN_RADIO_SPACING;
        dialogControls.whiteEdgeJoinRadios = [];
        for (var i = 0; i < WHITE_EDGE_JOIN_TYPES.length; i++) {
            var joinRadio = joinRadioColumn.add("radiobutton", undefined, getLabel("radio.whiteEdgeJoin." + WHITE_EDGE_JOIN_TYPES[i]));
            joinRadio.helpTip = getLabel("tooltip.whiteEdgeJoin");
            dialogControls.whiteEdgeJoinRadios.push(joinRadio);
        }
        dialogControls.whiteEdgeJoinRadios[0].value = true;
        dialogControls.whiteEdgeJoinRow = joinRow;
    }

    /**
     * ダイアログの中身を組み立て、コントロールをまとめて返します。
     *
     * @param {Window} markDialog - 対象のダイアログ。
     * @param {boolean} isVertical - 縦の並びなら true。
     * @returns {object} すべてのコントロールを持つオブジェクト。
     */
    function buildDialogControls(markDialog, isVertical) {
        var arrangementKey = isVertical ? "vertical" : "horizontal";
        var columnsGroup = markDialog.add("group");
        setupRow(columnsGroup, "fill", COLUMN_SPACING);
        columnsGroup.alignChildren = ["fill", "top"];

        var leftColumn = columnsGroup.add("group");
        setupColumn(leftColumn, COLUMN_PANEL_SPACING);

        var rightColumn = columnsGroup.add("group");
        setupColumn(rightColumn, COLUMN_PANEL_SPACING);

        /* 向きに関わる警告の文言を readMarkSettings() で選べるよう控える / kept so readMarkSettings() can pick direction-dependent alerts */
        var dialogControls = { arrangementKey: arrangementKey };
        buildShapePanel(leftColumn, dialogControls, arrangementKey);
        buildCapStylePanel(leftColumn, dialogControls);
        buildOptionsPanel(rightColumn, dialogControls, arrangementKey);
        buildPositionPanel(rightColumn, dialogControls);
        buildWhiteEdgePanel(rightColumn, dialogControls);
        fitLabelColumn();

        /* ［画面にフィット］はボタン行の上に左揃えで置く / Fit to Window sits above the button row, aligned left */
        /* ∧∨・↑↓で増減したときも、部品が percentInput.onChange を呼ぶ / The part calls percentInput.onChange after stepping too */
        dialogControls.fitViewControls = FitViewToItems.addControls(markDialog, { lang: uiLang, value: true, stepper: true });
        dialogControls.fitViewControls.row.alignment = ["left", "center"];

        /* ボタンの行。プレビューは常に表示する。［キャンセル］は name: "cancel" の既定動作で閉じ、プレビューは onClose で片付ける
           Button row. The preview is always shown. Cancel closes via name: "cancel"; the preview is cleaned up in onClose */
        var buttonRow = addButtonRow(markDialog);
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);
        dialogControls.btnOK = btnOK;
        return dialogControls;
    }

    // =========================================
    // ダイアログの状態と入力値 / Dialog state and input values
    // =========================================

    /**
     * 選択中の形状キーを返します。
     *
     * @param {object} dialogControls - ダイアログのコントロール。
     * @returns {string} SHAPE_CONFIG のキー。
     */
    function getSelectedShapeKey(dialogControls) {
        for (var i = 0; i < SHAPE_ORDER.length; i++) {
            if (dialogControls.shapeRadios[SHAPE_ORDER[i]].value) return SHAPE_ORDER[i];
        }
        return SHAPE_ORDER[0];
    }

    /**
     * ［先端］を［丸型］か［なし］に切り替えます。
     *
     * @param {object} dialogControls - ダイアログのコントロール。
     * @param {boolean} isRound - ［丸型］にするなら true。
     * @returns {void}
     */
    function setRoundCaps(dialogControls, isRound) {
        dialogControls.capRoundRadio.value = isRound;
        dialogControls.capNoneRadio.value = !isRound;
    }

    /**
     * チェックボックスの有効・無効を切り替え、無効にしたときはOFFに戻します。
     *
     * @param {Checkbox} checkbox - 対象のチェックボックス。
     * @param {boolean} isAvailable - 有効にするなら true。
     * @returns {void}
     */
    function setCheckboxAvailability(checkbox, isAvailable) {
        checkbox.enabled = isAvailable;
        if (!isAvailable) checkbox.value = false;
    }

    /**
     * 入力欄の行（項目名・∧∨・入力欄・単位）をまとめて有効／無効にし、∧∨を描き直します。
     *
     * @param {EditText} inputField - addLabeledField() で作った入力欄。
     * @param {boolean} isEnabled - 有効にするなら true。
     * @returns {void}
     */
    function setFieldRowEnabled(inputField, isEnabled) {
        inputField.rowGroup.enabled = isEnabled;
        redrawSteppersIn(inputField.rowGroup);
    }

    /**
     * 形状に応じて、各コントロールの有効・無効を切り替えます。
     * 入力欄は、項目名と単位表記もまとめてグレーにするため行ごと切り替えます。
     *
     * @param {object} dialogControls - ダイアログのコントロール。
     * @param {object} shapeConfig - 形状の設定。
     * @returns {void}
     */
    function applyShapeEnabledStates(dialogControls, shapeConfig) {
        dialogControls.capStylePanel.enabled = shapeConfig.enableCapPanel;
        if (!shapeConfig.enableCapPanel) setRoundCaps(dialogControls, false);

        setFieldRowEnabled(dialogControls.heightField, shapeConfig.enableHeightInput);
        setFieldRowEnabled(dialogControls.strokeField, shapeConfig.enableStrokeInput);
        setFieldRowEnabled(dialogControls.gapField, shapeConfig.enableGap);
        setFieldRowEnabled(dialogControls.insetField, shapeConfig.enableInset);
        setFieldRowEnabled(dialogControls.angleField, shapeConfig.enableAngle);

        setCheckboxAvailability(dialogControls.flatChevronCheckbox, shapeConfig.enableFlatChevron);
        setCheckboxAvailability(dialogControls.mirrorCheckbox, shapeConfig.enableMirror);
        setCheckboxAvailability(dialogControls.roundCornersCheckbox, shapeConfig.enableRoundCorners);
    }

    /**
     * 白フチのオフセット・角の形状を、［白フチ］がONのときだけ有効にします。
     *
     * @param {object} dialogControls - ダイアログのコントロール。
     * @returns {void}
     */
    function applyWhiteEdgeEnabledStates(dialogControls) {
        var isWhiteEdgeOn = dialogControls.whiteEdgeCheckbox.value;
        setFieldRowEnabled(dialogControls.whiteEdgeOffsetField, isWhiteEdgeOn);
        dialogControls.whiteEdgeJoinRow.enabled = isWhiteEdgeOn;
    }

    /**
     * 白フチの角の形状を、記号の角に合わせて選び直します（［先端］が丸型か［角丸］がオンならラウンド、それ以外はマイター）。
     *
     * @param {object} dialogControls - ダイアログのコントロール。
     * @param {object} shapeConfig - 形状の設定。
     * @param {boolean} [isRoundCorners] - ［角丸］の状態。省略時はチェックボックスから読む
     *     （表示前に代入したチェックボックスの値は読み戻せないので、初期化では渡す）。
     * @returns {void}
     */
    function syncWhiteEdgeJoin(dialogControls, shapeConfig, isRoundCorners) {
        if (typeof isRoundCorners !== "boolean") isRoundCorners = dialogControls.roundCornersCheckbox.value;
        var isRoundMark = (shapeConfig.enableCapPanel && dialogControls.capRoundRadio.value)
            || (shapeConfig.enableRoundCorners && isRoundCorners);
        var joinType = isRoundMark ? "round" : "miter";
        for (var i = 0; i < WHITE_EDGE_JOIN_TYPES.length; i++) {
            dialogControls.whiteEdgeJoinRadios[i].value = (WHITE_EDGE_JOIN_TYPES[i] === joinType);
        }
    }

    /**
     * 選ばれている白フチの角の形状を返します。
     *
     * @param {object} dialogControls - ダイアログのコントロール。
     * @returns {string} "miter" または "round"。
     */
    function getCheckedWhiteEdgeJoin(dialogControls) {
        for (var i = 0; i < WHITE_EDGE_JOIN_TYPES.length; i++) {
            if (dialogControls.whiteEdgeJoinRadios[i].value) return WHITE_EDGE_JOIN_TYPES[i];
        }
        return WHITE_EDGE_JOIN_TYPES[0];
    }

    /**
     * 入力エラーを知らせ、対象の入力欄にフォーカスを移します。
     *
     * @param {EditText} invalidField - 対象の入力欄。
     * @param {string} alertPath - 表示するメッセージのドットパス。
     * @param {boolean} showAlert - 警告を表示するなら true。
     * @param {Array} [replacements] - メッセージに差し込む値。
     * @returns {null} 呼び出し元がそのまま返せるよう null を返します。
     */
    function reportInvalidValue(invalidField, alertPath, showAlert, replacements) {
        if (showAlert) {
            alert(getLabel(alertPath, replacements));
            invalidField.active = true;
        }
        return null;
    }

    /**
     * ダイアログの入力値をまとめて読み取り、検証します。
     *
     * @param {object} dialogControls - ダイアログのコントロール。
     * @param {boolean} showAlert - 不正な値のときに警告を表示するなら true。
     * @returns {object} 検証済みの入力値（寸法は pt）。不正な場合は null。
     */
    function readMarkSettings(dialogControls, showAlert) {
        var shapeConfig = SHAPE_CONFIG[getSelectedShapeKey(dialogControls)];
        var heightPercent = null;
        /* 空欄は 0 として読み、下で自動計算の幅に置き換える / An empty field reads as 0 and becomes the automatic width below */
        var widthPt = /\S/.test(dialogControls.widthField.text) ? parseFieldToPt(dialogControls.widthField, rulerUnit, false) : 0;
        var insetPt = 0;
        var offsetX = parseFieldToPt(dialogControls.offsetXField, rulerUnit, true);
        var offsetY = parseFieldToPt(dialogControls.offsetYField, rulerUnit, true);
        var strokeWidthPt = parseFieldToPt(dialogControls.strokeField, strokeUnit, false);
        var angleDeg = shapeConfig.enableAngle ? parseFloat(dialogControls.angleField.text) : 0;
        var chevronGapPt = shapeConfig.enableGap ? parseFieldToPt(dialogControls.gapField, rulerUnit, true) : 0;
        var isWhiteEdge = dialogControls.whiteEdgeCheckbox.value;
        var whiteEdgeOffsetPt = isWhiteEdge ? parseFieldToPt(dialogControls.whiteEdgeOffsetField, rulerUnit, false) : 0;

        if (shapeConfig.enableHeightInput) {
            heightPercent = parseFloat(dialogControls.heightField.text);
            if (isNaN(heightPercent) || heightPercent <= 0) {
                return reportInvalidValue(dialogControls.heightField, "alert.positiveNumber", showAlert);
            }
            if (heightPercent > MAX_HEIGHT_PERCENT) {
                return reportInvalidValue(dialogControls.heightField, "alert.maxHeight", showAlert, [MAX_HEIGHT_PERCENT]);
            }
        }

        if (isNaN(widthPt)) {
            return reportInvalidValue(dialogControls.widthField, "alert.widthPositive." + dialogControls.arrangementKey, showAlert);
        }
        /* 空欄・0 は自動計算の幅 / Empty or zero uses the automatic width */
        if (widthPt === 0) {
            widthPt = dialogControls.computeAutoWidthPt ? dialogControls.computeAutoWidthPt() : null;
            if (!(widthPt > 0)) {
                return reportInvalidValue(dialogControls.widthField, "alert.widthPositive." + dialogControls.arrangementKey, showAlert);
            }
        }

        if (shapeConfig.enableInset) {
            insetPt = parseFieldToPt(dialogControls.insetField, rulerUnit, false);
            if (isNaN(insetPt)) {
                return reportInvalidValue(dialogControls.insetField, "alert.invalidValue", showAlert);
            }
            /* 凹みは幅の割合までに抑える / Clamp the inset to a ratio of the width */
            insetPt = Math.min(insetPt, widthPt * MAX_INSET_RATIO);
        }

        if (isNaN(chevronGapPt)) {
            return reportInvalidValue(dialogControls.gapField, "alert.invalidValue", showAlert);
        }
        if (isNaN(offsetX)) {
            return reportInvalidValue(dialogControls.offsetXField, "alert.invalidValue", showAlert);
        }
        if (isNaN(offsetY)) {
            return reportInvalidValue(dialogControls.offsetYField, "alert.invalidValue", showAlert);
        }
        if (isNaN(strokeWidthPt)) {
            return reportInvalidValue(dialogControls.strokeField, "alert.invalidValue", showAlert);
        }
        /* 塗りだけの形状は線幅を使わないので、下限を求めない / Fill-only shapes ignore the stroke width, so the minimum does not apply */
        if (shapeConfig.enableStrokeInput && strokeWidthPt < MIN_STROKE_WIDTH_PT) {
            var minStrokeText = roundDisplayValueForUnit(ptToUnit(MIN_STROKE_WIDTH_PT, strokeUnit), strokeUnit);
            return reportInvalidValue(dialogControls.strokeField, "alert.strokePositive", showAlert, [minStrokeText, strokeUnit.label]);
        }
        if (shapeConfig.enableAngle && isNaN(angleDeg)) {
            return reportInvalidValue(dialogControls.angleField, "alert.invalidValue", showAlert);
        }
        if (isNaN(whiteEdgeOffsetPt)) {
            return reportInvalidValue(dialogControls.whiteEdgeOffsetField, "alert.invalidValue", showAlert);
        }

        return {
            shapeConfig: shapeConfig,
            heightPercent: heightPercent,
            widthPt: widthPt,
            insetPt: insetPt,
            offsetX: offsetX,
            offsetY: offsetY,
            strokeWidthPt: strokeWidthPt,
            angleDeg: angleDeg,
            chevronGapPt: chevronGapPt,
            roundEnds: dialogControls.capRoundRadio.value,
            roundCorners: dialogControls.roundCornersCheckbox.value,
            flatChevron: dialogControls.flatChevronCheckbox.value,
            mirror: dialogControls.mirrorCheckbox.value,
            whiteEdge: isWhiteEdge,
            whiteEdgeStyle: {
                offset: whiteEdgeOffsetPt,
                joinType: getCheckedWhiteEdgeJoin(dialogControls)
            }
        };
    }

    /**
     * 入力欄の∧∨（と↑↓キー）の増減量・下限を、単位に合わせて設定します。
     * 基本の増減量は単位に合わせて決まり（inch などは細かい刻み）、Shift は10の倍数へ、Option（Alt）は0.1ずつ増減します。
     * 増減したあとは単位の表示桁に丸め、入力欄の onChanging を呼んで手入力と同じ後処理を通します。
     *
     * @param {EditText} editText - addLabeledField() で作った入力欄。
     * @param {boolean} allowNegative - 負の値を許可するなら true。
     * @param {object} [unitInfo] - 単位情報。％や度など単位のない入力欄では省略します。
     * @param {number} [maxValue] - 上限。省略時は上限なし。
     * @returns {void}
     */
    function setupFieldStepper(editText, allowNegative, unitInfo, maxValue) {
        var stepOptions = editText.stepOptions;
        stepOptions.step = getArrowKeyStep(unitInfo);
        if (!allowNegative) stepOptions.min = 0;
        if (typeof maxValue === "number") stepOptions.max = maxValue;
        stepOptions.onStep = function (steppedField) {
            var steppedValue = parseFloat(steppedField.text);
            if (!isNaN(steppedValue)) steppedField.text = String(roundDisplayValueForUnit(steppedValue, unitInfo));
            if (steppedField.onChanging) steppedField.onChanging();
        };
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 選択を確認してダイアログを表示します。
     *
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel("alert.openDocument"));
            return;
        }

        var activeDoc = app.activeDocument;

        /* ロック・非表示のレイヤーには作成できないので、先に知らせる / Nothing can be created on a locked or hidden layer */
        if (activeDoc.activeLayer.locked || !activeDoc.activeLayer.visible) {
            alert(getLabel("alert.lockedLayer"));
            return;
        }

        /* 文字ツールで文字を選択中は TextRange が返り、length が文字数になるので、オブジェクトの選択として扱わない
           Selecting characters returns a TextRange whose length is a character count, so it is not an object selection */
        var selectedItems = activeDoc.selection;
        var sortedItems = (selectedItems && selectedItems.typename === "TextRange") ? [] : collectionToArray(selectedItems);
        if (sortedItems.length < 2) {
            alert(getLabel("alert.selectTwoObjects"));
            return;
        }
        /* 縦に並んでいれば上から下、そうでなければ左から右に見る / top to bottom when stacked, otherwise left to right */
        var isVertical = isVerticalArrangement(sortedItems);
        sortItemsAlongArrangement(sortedItems, isVertical);
        var narrowestGap = measureNarrowestGap(sortedItems, isVertical);

        /* 判定した向きにアキが無ければ、もう一方の向きで見直す（高さの大きく異なる横並びなどは、中心の散らばりだけでは縦と判定される）
           With no gap in the detected direction, try the other one (a row of items with very different heights can look vertical by center spread alone) */
        if (!narrowestGap) {
            isVertical = !isVertical;
            sortItemsAlongArrangement(sortedItems, isVertical);
            narrowestGap = measureNarrowestGap(sortedItems, isVertical);
        }

        /* どの組にもアキがなければ記号を作成できないので、ダイアログを出す前に知らせる / Fail early when no pair has a usable gap */
        if (!narrowestGap) {
            alert(getLabel("alert.noGap"));
            return;
        }

        showMarkDialog(activeDoc, sortedItems, isVertical, narrowestGap);
    }

    /**
     * ダイアログを表示し、プレビューと［OK］で記号を作成します。
     *
     * @param {Document} activeDoc - 対象のドキュメント。
     * @param {PageItem[]} sortedItems - 並びの順に並べたアイテム。
     * @param {boolean} isVertical - 縦の並びなら true。
     * @param {object} narrowestGap - measureNarrowestGap() の戻り値（幅の自動計算に使います）。
     * @returns {void}
     */
    function showMarkDialog(activeDoc, sortedItems, isVertical, narrowestGap) {
        var markDialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(markDialog);

        var dialogControls = buildDialogControls(markDialog, isVertical);

        /* 幅を手入力したかどうか（手入力後は自動計算しない）/ Whether the width was typed in (auto-calculation stops once it is) */
        var widthManuallySet = false;

        /* 線幅の組ごとに、最後に使った線幅（pt）を覚える / last stroke width (pt) per stroke width group */
        var strokeWidthByGroup = {};

        /* 今表示している形状（線幅を覚えるときに、切り替える前の形状を知るため）/ shape currently shown, to know the one being left */
        var currentShapeKey = null;

        /* プレビューで作成したアイテム / Items created for the preview */
        var previewItems = [];

        /**
         * 現在の形状と高さから、幅の自動計算値（pt）を求めます。
         *
         * @returns {number} 幅（pt）。高さが不正で求められない場合は null。
         */
        function computeAutoWidthPt() {
            var shapeConfig = SHAPE_CONFIG[getSelectedShapeKey(dialogControls)];
            var heightPercent = parseFloat(dialogControls.heightField.text);
            if (shapeConfig.enableHeightInput && (isNaN(heightPercent) || heightPercent <= 0)) return null;

            var basePt = (shapeConfig.autoWidth.basis === "gap")
                ? narrowestGap.minGapWidth
                : narrowestGap.minTotalHeight * (heightPercent / 100);
            return roundDisplayValue(basePt * shapeConfig.autoWidth.ratio);
        }
        /* 幅の欄が空欄・0 のとき、readMarkSettings() がこの値を使う / readMarkSettings() falls back to this when the width is empty or zero */
        dialogControls.computeAutoWidthPt = computeAutoWidthPt;

        /**
         * 幅の入力欄に、自動計算した値を表示します。
         *
         * @returns {void}
         */
        function applyAutoWidthToField() {
            var autoWidthPt = computeAutoWidthPt();
            if (autoWidthPt === null) return;
            setFieldFromPt(dialogControls.widthField, autoWidthPt, rulerUnit);
        }

        /**
         * 幅を自動計算に戻します。
         *
         * @returns {void}
         */
        function resetWidthToAuto() {
            widthManuallySet = false;
            applyAutoWidthToField();
        }

        /**
         * 実際に使われる幅（pt）を求めます。手入力があればその値を優先します。
         *
         * @returns {number} 幅（pt）。求められない場合は 0。
         */
        function getEffectiveWidthPt() {
            var typedWidthPt = parseFieldToPt(dialogControls.widthField, rulerUnit, false);
            if (typedWidthPt > 0) return typedWidthPt;

            var autoWidthPt = computeAutoWidthPt();
            return (autoWidthPt > 0) ? autoWidthPt : 0;
        }

        /**
         * 凹みが幅の割合を超えないよう、入力欄の値を抑えます。
         *
         * @returns {void}
         */
        function clampInsetToWidth() {
            var insetValue = parseFloat(dialogControls.insetField.text);
            if (isNaN(insetValue) || insetValue < 0) return;

            var effectiveWidthPt = getEffectiveWidthPt();
            var maxInsetPt = effectiveWidthPt * MAX_INSET_RATIO;
            if (effectiveWidthPt > 0 && unitToPt(insetValue, rulerUnit) > maxInsetPt) {
                setFieldFromPt(dialogControls.insetField, maxInsetPt, rulerUnit);
            }
        }

        /**
         * 切り替える前の形状の線幅を、線幅の組ごとに覚えます（線幅を使わない形状・不正な値は覚えません）。
         *
         * @returns {void}
         */
        function rememberStrokeWidth() {
            if (currentShapeKey === null) return;
            var previousConfig = SHAPE_CONFIG[currentShapeKey];
            if (!previousConfig.enableStrokeInput) return;
            var strokeWidthPt = parseFieldToPt(dialogControls.strokeField, strokeUnit, false);
            if (strokeWidthPt >= MIN_STROKE_WIDTH_PT) strokeWidthByGroup[previousConfig.strokeWidthGroup] = strokeWidthPt;
        }

        /**
         * 形状に合わせて線幅の欄を更新します。
         * 同じ組で覚えた線幅があればそれを、なければ形状の初期値を入れます。線幅を使わない形状では欄をそのままにします。
         *
         * @param {object} shapeConfig - 形状の設定。
         * @returns {void}
         */
        function applyStrokeWidthForShape(shapeConfig) {
            if (!shapeConfig.enableStrokeInput) {
                /* 開いた直後だけは空欄にしない / fill the field only when it is still empty */
                if (!/\S/.test(dialogControls.strokeField.text)) setFieldFromPt(dialogControls.strokeField, shapeConfig.defaultStrokePt, strokeUnit);
                return;
            }
            var rememberedPt = strokeWidthByGroup[shapeConfig.strokeWidthGroup];
            setFieldFromPt(dialogControls.strokeField, (typeof rememberedPt === "number") ? rememberedPt : shapeConfig.defaultStrokePt, strokeUnit);
        }

        /**
         * 選択中の形状に合わせて、入力欄の初期値とコントロールの有効・無効を更新します。
         * 形状ごとに適切な値が違うため、切り替えるたびにその形状の初期値へ戻します（線幅だけは同じ組の形状どうしで引き継ぎます）。
         *
         * @returns {void}
         */
        function applyShapeDefaults() {
            var shapeKey = getSelectedShapeKey(dialogControls);
            var shapeConfig = SHAPE_CONFIG[shapeKey];
            rememberStrokeWidth();
            currentShapeKey = shapeKey;

            if (shapeConfig.enableHeightInput) {
                dialogControls.heightField.text = String(shapeConfig.defaultHeightPercent);
            }
            resetWidthToAuto();
            setFieldFromPt(dialogControls.gapField, shapeConfig.defaultGap, rulerUnit);
            setFieldFromPt(dialogControls.insetField, 0, rulerUnit);
            applyStrokeWidthForShape(shapeConfig);
            dialogControls.angleField.text = String(shapeConfig.defaultAngle);

            applyShapeEnabledStates(dialogControls, shapeConfig);
            /* 使えない形状で外した［角丸］を、戻ってきたときに初期値へ戻す / Restore the default that an unsupported shape cleared */
            if (shapeConfig.enableRoundCorners) dialogControls.roundCornersCheckbox.value = shapeConfig.defaultRoundCorners;
            syncWhiteEdgeJoin(dialogControls, shapeConfig, shapeConfig.defaultRoundCorners);
        }

        /**
         * 形状を切り替えたときに、初期値と位置調整をリセットします。
         *
         * @returns {void}
         */
        function handleShapeChange() {
            dialogControls.offsetXField.text = "0";
            dialogControls.offsetYField.text = "0";
            applyShapeDefaults();
            updatePreview();
        }

        /**
         * プレビューで作成したアイテムを削除します。
         *
         * @returns {void}
         */
        function removePreview() {
            if (previewItems.length === 0) return;

            for (var i = 0; i < previewItems.length; i++) {
                removeItemSafely(previewItems[i], getLabel("log.removePreviewItem"));
            }
            previewItems = [];
            app.redraw();
        }

        /**
         * プレビューを作り直します。
         *
         * @returns {void}
         */
        function updatePreview() {
            removePreview();

            var markSettings = readMarkSettings(dialogControls, false);
            if (!markSettings) return;

            previewItems = createMarks(sortedItems, isVertical, markSettings);
            fitViewToPreview();
            app.redraw();
        }

        /**
         * ［画面にフィット］がオンなら、対象のオブジェクトとプレビューが指定の割合で収まるよう表示を合わせます。
         *
         * @returns {void}
         */
        function fitViewToPreview() {
            var fitViewControls = dialogControls.fitViewControls;
            if (!fitViewControls.checkbox.value) return;
            FitViewToItems.fit(sortedItems.concat(previewItems), { doc: activeDoc, fillRatio: fitViewControls.getFillRatio() });
        }

        /**
         * ［画面にフィット］のチェックと割合の欄を登録します。
         * 割合の∧∨・↑↓キーは部品が受け持ち、増減したあと percentInput.onChange を呼びます。
         *
         * @returns {void}
         */
        function bindFitViewEvents() {
            var fitViewControls = dialogControls.fitViewControls;
            fitViewControls.checkbox.onClick = function () {
                fitViewControls.updateEnabled();
                fitViewToPreview();
                app.redraw();
            };
            fitViewControls.percentInput.onChange = function () {
                fitViewToPreview();
                app.redraw();
            };
        }

        /**
         * ［OK］で記号を確定します。プレビューがあれば、それをそのまま結果にします。
         *
         * @returns {void}
         */
        function confirmMarks() {
            var markSettings = readMarkSettings(dialogControls, true);
            if (!markSettings) return;

            /* onClose で消されないよう、プレビューを手放してから閉じる / Take over the preview so onClose does not remove it */
            var createdItems = previewItems;
            previewItems = [];
            markDialog.close(1);

            if (createdItems.length === 0) {
                createdItems = createMarks(sortedItems, isVertical, markSettings);
                if (createdItems.length === 0) {
                    alert(getLabel("alert.noGap"));
                    return;
                }
            }
            activeDoc.selection = createdItems;
        }

        /**
         * 入力欄の変更と∧∨・矢印キーの増減を登録します。
         *
         * @returns {void}
         */
        function bindFieldEvents() {
            dialogControls.heightField.onChanging = function () {
                if (!widthManuallySet) applyAutoWidthToField();
                updatePreview();
            };

            /* 入力中に空欄にしても値は入れず（打ち直せるように）、プレビューだけ自動計算の幅で作る。確定したときに自動計算の値を表示する
               While typing, an empty field stays empty so it can be retyped; the preview uses the automatic width, shown on commit */
            dialogControls.widthField.onChanging = function () {
                widthManuallySet = /\S/.test(dialogControls.widthField.text);
                updatePreview();
            };
            dialogControls.widthField.onChange = function () {
                if (/\S/.test(dialogControls.widthField.text)) {
                    commitLabeledField(dialogControls.widthField);
                } else {
                    resetWidthToAuto();
                }
            };

            dialogControls.insetField.onChanging = function () {
                clampInsetToWidth();
                updatePreview();
            };

            var previewOnlyFields = [
                dialogControls.gapField,
                dialogControls.strokeField,
                dialogControls.angleField,
                dialogControls.offsetXField,
                dialogControls.offsetYField,
                dialogControls.whiteEdgeOffsetField
            ];
            for (var i = 0; i < previewOnlyFields.length; i++) {
                previewOnlyFields[i].onChanging = updatePreview;
            }

            /* ％と度は単位を持たないため、増減量は1固定 / Percent and degrees have no unit, so they step by one */
            setupFieldStepper(dialogControls.heightField, false, null, MAX_HEIGHT_PERCENT);
            setupFieldStepper(dialogControls.angleField, false, null, SLASH_ANGLE_MAX);
            setupFieldStepper(dialogControls.widthField, false, rulerUnit);
            setupFieldStepper(dialogControls.insetField, false, rulerUnit);
            setupFieldStepper(dialogControls.strokeField, false, strokeUnit);
            setupFieldStepper(dialogControls.gapField, true, rulerUnit);
            setupFieldStepper(dialogControls.offsetXField, true, rulerUnit);
            setupFieldStepper(dialogControls.offsetYField, true, rulerUnit);
            setupFieldStepper(dialogControls.whiteEdgeOffsetField, false, rulerUnit);
        }

        /**
         * 形状・先端・チェックボックスのクリックを登録します。
         *
         * @returns {void}
         */
        function bindOptionEvents() {
            for (var i = 0; i < SHAPE_ORDER.length; i++) {
                dialogControls.shapeRadios[SHAPE_ORDER[i]].onClick = handleShapeChange;
            }

            /* 先端・角丸を変えたら、白フチの角の形状も合わせ直す / the white outline join follows the ends and rounded corners */
            var joinSourceToggles = [
                dialogControls.capNoneRadio,
                dialogControls.capRoundRadio,
                dialogControls.roundCornersCheckbox
            ];
            for (var j = 0; j < joinSourceToggles.length; j++) {
                joinSourceToggles[j].onClick = function () {
                    syncWhiteEdgeJoin(dialogControls, SHAPE_CONFIG[getSelectedShapeKey(dialogControls)]);
                    updatePreview();
                };
            }

            var previewToggles = [
                dialogControls.mirrorCheckbox,
                dialogControls.flatChevronCheckbox
            ].concat(dialogControls.whiteEdgeJoinRadios);
            for (var k = 0; k < previewToggles.length; k++) {
                previewToggles[k].onClick = updatePreview;
            }

            dialogControls.whiteEdgeCheckbox.onClick = function () {
                applyWhiteEdgeEnabledStates(dialogControls);
                updatePreview();
            };
        }

        /**
         * キーボードショートカット（F：先端なし、R：丸型、V：左右逆／上下逆）を登録し、ツールチップにキーを表示します。
         * クリックと同じく選択してから onClick（updatePreview）を呼びます。無効なコントロールは押しません。
         *
         * @returns {void}
         */
        function bindShortcutKeys() {
            addKeyShortcuts(markDialog, {
                F: dialogControls.capNoneRadio,
                R: dialogControls.capRoundRadio,
                V: dialogControls.mirrorCheckbox
            }, {
                numericFields: [
                    dialogControls.heightField, dialogControls.widthField, dialogControls.insetField,
                    dialogControls.gapField, dialogControls.strokeField, dialogControls.angleField,
                    dialogControls.offsetXField, dialogControls.offsetYField, dialogControls.whiteEdgeOffsetField
                ],
                showInTip: true
            });
        }

        bindFieldEvents();
        bindOptionEvents();
        bindShortcutKeys();
        bindFitViewEvents();
        dialogControls.btnOK.onClick = confirmMarks;
        markDialog.onClose = removePreview;

        applyShapeDefaults();
        applyWhiteEdgeEnabledStates(dialogControls);

        /* 表示前にレイアウトを確定して描画欠けを防ぐ / Settle the layout before showing to avoid partial rendering */
        /* フッターは layout の前に足す（後だと場所が無く表示されない） / Add the footer before layout, or it has no room and does not show */
        addVersionFooter(markDialog);
        markDialog.layout.layout(true);
        markDialog.layout.resize();

        /* プレビューで選択が変わる前に選択範囲を測る / Measure the selection before the preview changes it */
        prepareDialogWindow(markDialog, SCRIPT_NAME);
        var initialViewState = FitViewToItems.captureView(activeDoc); /* キャンセルで戻す表示 / view restored on Cancel */

        /* ダイアログを開いた時点でプレビューを表示。失敗してもダイアログは開く / Show the preview as the dialog opens; open the dialog even if it fails */
        try {
            updatePreview();
        } catch (previewError) {
            removePreview();
            logScriptError(getLabel("log.initialPreview"), previewError);
        }
        if (markDialog.show() !== 1) {
            FitViewToItems.restoreView(initialViewState, activeDoc);
            app.redraw();
        }
    }

    main();

})();
