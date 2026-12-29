#target illustrator
#targetengine "ArrangeObjectsAlongPathEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.ArrangeObjectsAlongPath
Meta-Default-language=ja
Name=パスに沿ってオブジェクトを等間隔に配置
Name[en]=Distribute objects evenly along a path
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.6.14
Release-Date=2026-03-03
Tags=alignment,整列
X-com.swwwitch-Script-Name=ArrangeObjectsAlongPath
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ArrangeObjectsAlongPath.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ArrangeObjectsAlongPath.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/ndb2b7e8ec5ca
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/ArrangeObjectsAlongPath.jsx
Description-BEGIN
[ja]
複数のオブジェクトを、選択範囲内の1本のパスに沿って等間隔に自動配置します。
基準にするパスは「自動（面積最大）／最前面／最背面」から選べます。
[en]
Distributes several objects evenly along a single path taken from the selection.
The reference path is chosen automatically by largest area, or as the frontmost or backmost object.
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
    "Version": "1.6.14",
    "Name": "パスに沿ってオブジェクトを等間隔に配置",
    "X-com.swwwitch-Script-Name": "ArrangeObjectsAlongPath",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ArrangeObjectsAlongPath.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ArrangeObjectsAlongPath.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/ndb2b7e8ec5ca",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/ArrangeObjectsAlongPath.jsx"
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

    /* 配置後、さらに接線方向へ回転する（簡易）/ Also rotate along the tangent after placing (simple) */
    var ROTATE_ALONG_TANGENT = false;
    /* true: 始点〜終点を含めて等分 / false: 端を避ける（開いたパス）/ true: include both ends, false: keep off the ends (open paths) */
    var USE_ENDPOINTS = true;
    /* 曲線1区間あたりのサンプル数（増やすほど精度が上がり重くなる）/ Samples per Bezier segment (more is precise but slower) */
    var SAMPLES_PER_SEGMENT = 30;
    /* ランダム間隔の強さの初期値（ステップに対する比率、0.1〜1.0）/ Initial random spacing strength (ratio of the step, 0.1-1.0) */
    var DEFAULT_SPACING_JITTER_RATIO = 0.4;
    /* 複製数の範囲 / Duplicate count range */
    var DUPLICATE_COUNT_MIN = 2;
    var DUPLICATE_COUNT_MAX = 20;

    // =========================================
    // プレビュー / Preview
    // =========================================

    /* プレビュー用の一時レイヤー名 / Name of the temporary preview layer */
    var PREVIEW_LAYER_NAME = "__PREVIEW_ArrangeAlongPath";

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

    var SLIDER_WIDTH = 180;                         /* スライダーの幅 / Slider width */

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
        "q": { unit: "mm", amount: 0.25 },    /* 級 / Q */
        "h": { unit: "mm", amount: 0.25 },    /* 歯 / H */
        "p": { unit: "pc", amount: 1 },       /* パイカ / pica */
        "ft/in": { unit: "ft", amount: 1 },   /* Illustrator の単位コード7の表示 / Illustrator unit code 7 */
        "c": { unit: "ci", amount: 1 },       /* シセロ（InDesign の表示） / ciceros as InDesign shows them */
        "ag": { unit: "in", amount: 1 / 14 }, /* アゲート / agates */
        "ap": { unit: "tpt", amount: 1 }      /* アメリカンポイント / American points */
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
     * 数値欄の単位を差し替える（単位の設定やドロップダウンを切り替えたとき用）。
     * shouldConvert が true なら値を新しい単位へ換算し（10 mm → 28.35 pt）、false なら数値はそのままで単位だけ付け替える
     * @param {EditText} numberInput - addSteppedField() で作った入力欄、または bindSteppedArrowKeys() を呼んだ入力欄
     * @param {string} unit - 新しい単位（例 " pt"。単位なしは ""）
     * @param {boolean} [shouldConvert] - 値も換算するなら true
     * @returns {void}
     */
    function setSteppedFieldUnit(numberInput, unit, shouldConvert) {
        var stepOptions = numberInput.stepperGroup.stepOptions;
        var oldUnit = stepOptions.unit || "";
        var value = parseFloat(numberInput.text);
        stepOptions.unit = unit;
        if (isNaN(value)) return;
        if (shouldConvert) {
            var converted = evaluateArithmetic(String(value) + oldUnit, unit);
            if (!isNaN(converted)) value = converted;
        }
        numberInput.text = formatStepperNumber(value) + unit;
        numberInput.lastValidText = numberInput.text;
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
            if (!hasOperator && value === parseFloat(numberInput.text)) {
                /* 単位を省いて入れた数値には、欄の単位だけ付け足す（桁は丸めない） / append the field unit to a bare number */
                var trimmedText = numberInput.text.replace(/^\s+|\s+$/g, "");
                if (fieldUnit && /[\d.]$/.test(trimmedText)) numberInput.text = trimmedText + fieldUnit;
                return;
            }
            numberInput.text = formatStepperNumber(value) + (fieldUnit || "");
        });
        numberInput.stepperGroup = stepperGroup; /* setSteppedFieldUnit() から∧∨の設定を引けるようにする / lets setSteppedFieldUnit() find the options */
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
            var unitMatch = /^(ft\/in|[A-Za-z]+|%|°)/i.exec(source.substring(position));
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
     * タイトル付きのパネルを追加する
     * @param {Group|Panel} parentContainer - 追加先
     * @param {string} titlePath - パネルタイトルの LABELS パス
     * @param {number} [spacing] - 要素間隔（省略時は PANEL_SPACING）
     * @returns {Panel} 追加したパネル
     */
    function addOptionPanel(parentContainer, titlePath, spacing) {
        var optionPanel = parentContainer.add("panel", undefined, getLabel(titlePath));
        setupPanel(optionPanel, spacing);
        return optionPanel;
    }

    /**
     * 上揃えの縦カラムを追加する
     * @param {Group} parentGroup - 追加先
     * @returns {Group} 追加したカラム
     */
    function addColumn(parentGroup) {
        var columnGroup = parentGroup.add("group");
        columnGroup.orientation = "column";
        columnGroup.alignChildren = "fill";
        columnGroup.alignment = "top";
        return columnGroup;
    }

    /**
     * 余りの幅を吸う伸縮スペーサーを追加する
     * @param {Group} parentGroup - 追加先
     * @returns {void}
     */
    function addStretchSpacer(parentGroup) {
        var stretchSpacer = parentGroup.add("statictext", undefined, "");
        stretchSpacer.alignment = "fill";
        stretchSpacer.minimumSize.width = 10;
        stretchSpacer.maximumSize.width = 10000;
    }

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
            title: { ja: "パスに沿って配置", en: "Arrange Objects Along Path" }
        },
        panel: {
            basePath: { ja: "基準パス", en: "Base Path" },
            basePathPick: { ja: "選び方", en: "Choose By" },
            basePathHandling: { ja: "配置後", en: "After Arranging" },
            placeObjects: { ja: "配置するオブジェクト", en: "Objects to Arrange" },
            duplicate: { ja: "複製", en: "Duplicate" },
            rotation: { ja: "回転", en: "Rotation" },
            order: { ja: "順番", en: "Order" },
            spacing: { ja: "間隔", en: "Spacing" }
        },
        fieldLabel: {
            duplicateCount: { ja: "複製数", en: "Count" }
        },
        checkbox: {
            rotationFlip180: { ja: "180°回転", en: "Rotate 180°" },
            groupPlaced: { ja: "グループ化", en: "Group placed objects" },
            allRandom: { ja: "一括ランダム", en: "Randomize All" },
            preview: { ja: "プレビュー", en: "Preview" }
        },
        radio: {
            autoLargest: { ja: "自動（面積最大）", en: "Auto (Largest)" },
            frontmost: { ja: "最前面", en: "Frontmost" },
            backmost: { ja: "最背面", en: "Backmost" },
            basePathModeNone: { ja: "何もしない", en: "Do nothing" },
            basePathModeHide: { ja: "「塗り／線」なし", en: "No fill / no stroke" },
            basePathModeDelete: { ja: "削除", en: "Delete" },
            rotationNone: { ja: "正立", en: "Upright" },
            rotationRadial: { ja: "放射状", en: "Radial" },
            rotationTangent: { ja: "パスに沿う（接線）", en: "Follow Path (Tangent)" },
            rotationRandom: { ja: "ランダム", en: "Random" },
            rotationAngle: { ja: "角度指定", en: "Angle" },
            orderForward: { ja: "正順", en: "Forward" },
            orderReverse: { ja: "逆順", en: "Reverse" },
            orderRandom: { ja: "ランダム", en: "Random" },
            spacingEven: { ja: "均等", en: "Even" },
            spacingRandom: { ja: "ランダム", en: "Random" }
        },
        tooltip: {
            basePathPick: { ja: "選択の中から、どれを基準のパス（B）とみなすかを決めます。", en: "Which of the selected paths is treated as the base path (B)." },
            autoLargest: {
                ja: "面積が最も大きいパスを基準にします。開いたパスは外接矩形の面積で比べます。",
                en: "Uses the path with the largest area. Open paths are compared by their bounding box."
            },
            basePathHandling: { ja: "基準にしたパス（B）を、配置後にどう扱うかを決めます。", en: "What to do with the base path (B) once the objects are placed." },
            duplicateEnabled: {
                ja: "オンにすると、それぞれのオブジェクトを「複製数」の数まで増やしてから配置します。選択が2つのときは最初からオンです。",
                en: "When on, each object is multiplied up to the Count before arranging. Starts on when exactly two objects are selected."
            },
            duplicateCount: {
                ja: "それぞれのオブジェクトを、元を含めてこの数（%1〜%2）にしてから配置します。",
                en: "Each object is multiplied to this many, original included (%1-%2), before arranging."
            },
            rotation: { ja: "配置したオブジェクトの向きの決め方です。", en: "How each placed object is rotated." },
            rotationNone: {
                ja: "オブジェクトの向きを変えません（［180°回転］がオンなら 180° 回転します）。",
                en: "Keeps each object's current rotation (turns it 180° when Rotate 180° is on)."
            },
            rotationRadial: {
                ja: "基準パスの中心から放射状に、外向きに立つよう回転します。",
                en: "Rotates each object to stand outward, radiating from the center of the base path."
            },
            rotationTangent: {
                ja: "パスの進む向き（接線）に合わせて回転します。",
                en: "Rotates each object to follow the direction of the path (its tangent)."
            },
            rotationRandom: {
                ja: "オブジェクトごとに −180°〜180° のランダムな角度だけ回転します。",
                en: "Rotates each object by a random angle between -180° and 180°."
            },
            rotationAngle: { ja: "「角度指定」を選んだときに適用する角度です。", en: "The angle applied when Angle is selected." },
            rotationFlip180: { ja: "回転に 180° を加えて、向きを反対にします。", en: "Adds 180° to the rotation to turn each object around." },
            order: { ja: "オブジェクトをパスに沿って並べる順序です。", en: "The order the objects are laid along the path." },
            orderForward: {
                ja: "重ね順で前面にあるものから、パスの始点側に並べます。",
                en: "Lays the objects from the start of the path in stacking order, frontmost first."
            },
            orderReverse: {
                ja: "重ね順で背面にあるものから、パスの始点側に並べます。",
                en: "Lays the objects from the start of the path in stacking order, backmost first."
            },
            orderRandom: {
                ja: "ランダムな順に並べます。［OK］では、最後のプレビューと同じ順で配置します。",
                en: "Lays the objects in random order. OK keeps the order of the latest preview."
            },
            spacing: { ja: "パス上に配置する間隔の決め方です。", en: "How the objects are spaced along the path." },
            spacingEven: { ja: "パスに沿って等間隔に配置します。", en: "Places the objects at equal intervals along the path." },
            spacingRandom: {
                ja: "等間隔の位置から、下のスライダーの強さでランダムにずらします。",
                en: "Shifts each position randomly away from even spacing, by the strength set with the slider below."
            },
            spacingJitter: {
                ja: "ランダム間隔のばらつきの強さです。右ほど均等な位置から大きくずれます。「ランダム」のときだけ使えます。",
                en: "How far the random spacing strays from even spacing; further right strays more. Available only with Random."
            },
            groupPlaced: { ja: "配置したオブジェクトを1つのグループにまとめます。", en: "Groups the placed objects into a single group." },
            allRandom: { ja: "順番・間隔・回転をまとめてランダムに設定します。", en: "Sets order, spacing and rotation all to random at once." },
            preview: {
                ja: "結果を画面で確認します。キャンセルすると元に戻ります。",
                en: "Shows the result on the canvas. Cancel restores the original state."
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
        },
        button: {
            cancel: { ja: "キャンセル", en: "Cancel" },
            ok: { ja: "OK", en: "OK" }
        },
        alert: {
            noDocument: { ja: "ドキュメントがありません。", en: "No document is open." },
            needSelection: {
                ja: "A（複数オブジェクト）とB（基準パス）を選択してください。基準パス（B）は「自動（面積最大）/ 最前面 / 最背面」で指定できます。",
                en: "Select A (objects) and B (a path). Choose the base path by Auto (largest), Frontmost, or Backmost."
            },
            noBasePath: {
                ja: "選択範囲に基準となるパス（B）が見つかりません。基準パスにしたいパス（PathItem）を含めて選択してください。",
                en: "No base path (B) was found. Include a PathItem to be used as the base path."
            },
            noItems: { ja: "配置対象（A）が見つかりません。", en: "No placeable objects (A) were found." },
            pathTooShort: { ja: "パスが短すぎます。", en: "The path is too short." },
            pathAnalyzeFailed: { ja: "パスの解析に失敗しました。", en: "Failed to analyze the path." },
            pathLengthZero: { ja: "パス長が0です。", en: "The path length is zero." }
        }
    };

    // =========================================
    // 配列と乱数 / Arrays and random numbers
    // =========================================

    /**
     * 配列の浅いコピーを返す
     * @param {Array} sourceList - 元の配列
     * @returns {Array} コピー
     */
    function copyArray(sourceList) {
        var copiedList = [];
        for (var i = 0; i < sourceList.length; i++) copiedList.push(sourceList[i]);
        return copiedList;
    }

    /**
     * シード付きの乱数関数を作る（xorshift32）
     * @param {number} seed - シード
     * @returns {Function} 0 以上 1 未満の数を返す関数
     */
    function createSeededRandom(seed) {
        var state = (seed | 0);
        if (state === 0) state = 123456789;
        return function () {
            state ^= (state << 13);
            state ^= (state >>> 17);
            state ^= (state << 5);
            return (state >>> 0) / 4294967296;
        };
    }

    /**
     * 現在時刻から並べ替え用のシードを作る
     * @returns {number} シード
     */
    function createShuffleSeed() {
        return (new Date().getTime() & 0x7fffffff) >>> 0;
    }

    /**
     * 配列をその場で並べ替える（Fisher-Yates）
     * @param {Array} targetList - 並べ替える配列
     * @param {Function} [randomFn] - 乱数関数（省略時は Math.random）
     * @returns {void}
     */
    function shuffleInPlace(targetList, randomFn) {
        for (var i = targetList.length - 1; i > 0; i--) {
            var randomValue = randomFn ? randomFn() : Math.random();
            var j = Math.floor(randomValue * (i + 1));
            var swappedItem = targetList[i];
            targetList[i] = targetList[j];
            targetList[j] = swappedItem;
        }
    }

    /**
     * 複製数を範囲内の整数にそろえる
     * @param {number|string} value - 入力値
     * @returns {number} DUPLICATE_COUNT_MIN〜DUPLICATE_COUNT_MAX の整数
     */
    function clampDuplicateCount(value) {
        var count = Math.round(Number(value));
        if (isNaN(count)) count = DUPLICATE_COUNT_MIN;
        if (count < DUPLICATE_COUNT_MIN) count = DUPLICATE_COUNT_MIN;
        if (count > DUPLICATE_COUNT_MAX) count = DUPLICATE_COUNT_MAX;
        return count;
    }

    /**
     * ランダム間隔の強さを 0.1〜1.0 にそろえる
     * @param {number} value - スライダーの値
     * @returns {number} 強さ
     */
    function clampJitterRatio(value) {
        var ratio = Number(value);
        if (isNaN(ratio)) ratio = DEFAULT_SPACING_JITTER_RATIO;
        if (ratio < 0.1) ratio = 0.1;
        if (ratio > 1.0) ratio = 1.0;
        return ratio;
    }

    // =========================================
    // 選択と重ね順 / Selection and stacking order
    // =========================================

    /**
     * 2点以上あるパスか
     * @param {PageItem} candidate - 調べるオブジェクト
     * @returns {boolean} パスなら true
     */
    function isPathItem(candidate) {
        return candidate && candidate.typename === "PathItem" && candidate.pathPoints && candidate.pathPoints.length >= 2;
    }

    /**
     * パスに沿って配置できる種類のオブジェクトか
     * @param {PageItem} candidate - 調べるオブジェクト
     * @returns {boolean} 配置できるなら true
     */
    function isPlaceableItem(candidate) {
        if (!candidate) return false;
        var typeName = candidate.typename;
        return (
            typeName === "PathItem" ||
            typeName === "CompoundPathItem" ||
            typeName === "GroupItem" ||
            typeName === "TextFrame" ||
            typeName === "PlacedItem" ||
            typeName === "RasterItem" ||
            typeName === "SymbolItem" ||
            typeName === "MeshItem"
        );
    }

    /**
     * 選択から、基準パス以外の配置できるオブジェクトを集める
     * @param {PageItem[]} selectionItems - 選択
     * @param {PathItem} basePath - 基準パス
     * @returns {PageItem[]} 配置するオブジェクト
     */
    function collectPlaceableItems(selectionItems, basePath) {
        var placeableItems = [];
        for (var i = 0; i < selectionItems.length; i++) {
            if (selectionItems[i] === basePath) continue;
            if (isPlaceableItem(selectionItems[i])) placeableItems.push(selectionItems[i]);
        }
        return placeableItems;
    }

    /**
     * 重ね順の位置を返す
     * @param {PageItem} pageItem - 対象
     * @returns {number|null} zOrderPosition。取れなければ null
     */
    function getZOrderPosition(pageItem) {
        var zOrder = null;
        try { zOrder = pageItem.zOrderPosition; } catch (e) { /* 取れないオブジェクトがある / not available for some items */ }
        if (zOrder === null || zOrder === undefined) return null;
        return zOrder;
    }

    /**
     * 重ね順（最前面→最背面）に並べた配列を返す。重ね順が取れないものは後ろに元の順で並べる
     * @param {PageItem[]} sourceItems - 並べるオブジェクト
     * @returns {PageItem[]} 並べ替えた配列
     */
    function sortByStackingOrder(sourceItems) {
        var decoratedItems = [];
        for (var i = 0; i < sourceItems.length; i++) {
            var zOrder = getZOrderPosition(sourceItems[i]);
            decoratedItems.push({ item: sourceItems[i], zOrder: zOrder, hasZOrder: (zOrder !== null), index: i });
        }

        decoratedItems.sort(function (a, b) {
            if (a.hasZOrder && b.hasZOrder) {
                if (a.zOrder === b.zOrder) return a.index - b.index;
                return b.zOrder - a.zOrder; /* 大きいほど前面 / larger is frontmost */
            }
            if (a.hasZOrder) return -1;
            if (b.hasZOrder) return 1;
            return a.index - b.index;
        });

        var sortedItems = [];
        for (var j = 0; j < decoratedItems.length; j++) sortedItems.push(decoratedItems[j].item);
        return sortedItems;
    }

    /**
     * 控えておいた順に並べ直す。控えに無いものは後ろに付ける
     * @param {PageItem[]} baseItems - 並べ直すオブジェクト
     * @param {PageItem[]|null} storedOrder - 控えておいた順
     * @returns {PageItem[]|null} 並べ直した配列。1つも一致しなければ null（別の選択とみなす）
     */
    function reorderByStoredOrder(baseItems, storedOrder) {
        if (!storedOrder || !storedOrder.length) return null;

        var usedFlags = [];
        for (var i = 0; i < baseItems.length; i++) usedFlags[i] = false;

        var reorderedItems = [];
        var matchedCount = 0;

        for (var s = 0; s < storedOrder.length; s++) {
            for (var j = 0; j < baseItems.length; j++) {
                if (!usedFlags[j] && baseItems[j] === storedOrder[s]) {
                    usedFlags[j] = true;
                    reorderedItems.push(baseItems[j]);
                    matchedCount++;
                    break;
                }
            }
        }

        /* 残りを後ろに付ける / Append the leftovers */
        for (var k = 0; k < baseItems.length; k++) {
            if (!usedFlags[k]) reorderedItems.push(baseItems[k]);
        }

        if (matchedCount === 0) return null;
        return reorderedItems;
    }

    /**
     * 外接矩形の面積を返す（線幅を含む visibleBounds で測る）
     * @param {PathItem} pathItem - 対象のパス
     * @returns {number} 面積
     */
    function getBoundsArea(pathItem) {
        var bounds = pathItem.visibleBounds;
        var width = Math.abs(bounds[2] - bounds[0]);
        var height = Math.abs(bounds[1] - bounds[3]);
        return width * height;
    }

    /**
     * 面積が最も大きいパスを返す。開いたパスは外接矩形の面積で比べる
     * @param {PageItem[]} selectionItems - 選択
     * @returns {PathItem|null} パス。無ければ null
     */
    function getLargestPathItem(selectionItems) {
        var largestPath = null;
        var largestArea = null;

        for (var i = 0; i < selectionItems.length; i++) {
            var candidate = selectionItems[i];
            if (!isPathItem(candidate)) continue;

            /* 閉じたパスは area（向きで負になる）を使い、0 なら開いたパスと同じく外接矩形で比べる
               Closed paths use area (negative by direction); zero falls back to the bounding box like open paths */
            var area = candidate.closed ? Math.abs(candidate.area) : 0;
            if (!(area > 0)) area = getBoundsArea(candidate);

            if (largestArea === null || area > largestArea) {
                largestArea = area;
                largestPath = candidate;
            }
        }
        return largestPath;
    }

    /**
     * 重ね順で最前面または最背面のパスを返す
     * 重ね順が取れないときは、最前面なら選択の最後、最背面なら選択の最初のパスを返す
     * @param {PageItem[]} selectionItems - 選択
     * @param {boolean} wantFrontmost - 最前面なら true、最背面なら false
     * @returns {PathItem|null} パス。無ければ null
     */
    function findPathItemByStacking(selectionItems, wantFrontmost) {
        var foundPath = null;
        var foundZOrder = null;

        for (var i = 0; i < selectionItems.length; i++) {
            var candidate = selectionItems[i];
            if (!isPathItem(candidate)) continue;

            var zOrder = getZOrderPosition(candidate);
            if (zOrder === null) continue;

            if (foundZOrder === null || (wantFrontmost ? zOrder > foundZOrder : zOrder < foundZOrder)) {
                foundZOrder = zOrder;
                foundPath = candidate;
            }
        }
        if (foundPath) return foundPath;

        if (wantFrontmost) {
            for (var j = selectionItems.length - 1; j >= 0; j--) {
                if (isPathItem(selectionItems[j])) return selectionItems[j];
            }
        } else {
            for (var k = 0; k < selectionItems.length; k++) {
                if (isPathItem(selectionItems[k])) return selectionItems[k];
            }
        }
        return null;
    }

    // =========================================
    // パスの形状 / Path geometry
    // =========================================

    /**
     * 2点間の距離を返す
     * @param {{x: number, y: number}} pointA - 点A
     * @param {{x: number, y: number}} pointB - 点B
     * @returns {number} 距離
     */
    function getDistance(pointA, pointB) {
        var dx = pointB.x - pointA.x;
        var dy = pointB.y - pointA.y;
        return Math.sqrt(dx * dx + dy * dy);
    }

    /**
     * 3次ベジェ曲線上の点を返す
     * @param {{x: number, y: number}} startPoint - 始点
     * @param {{x: number, y: number}} control1 - 制御点1
     * @param {{x: number, y: number}} control2 - 制御点2
     * @param {{x: number, y: number}} endPoint - 終点
     * @param {number} t - 媒介変数（0〜1）
     * @returns {{x: number, y: number}} 曲線上の点
     */
    function pointOnCubicBezier(startPoint, control1, control2, endPoint, t) {
        var mt = 1 - t;
        var mt2 = mt * mt;
        var t2 = t * t;

        var x =
            startPoint.x * mt2 * mt +
            3 * control1.x * mt2 * t +
            3 * control2.x * mt * t2 +
            endPoint.x * t2 * t;
        var y =
            startPoint.y * mt2 * mt +
            3 * control1.y * mt2 * t +
            3 * control2.y * mt * t2 +
            endPoint.y * t2 * t;

        return { x: x, y: y };
    }

    /**
     * ベジェパスを折れ線に分割する
     * @param {PathItem} pathItem - パス
     * @param {number} samplesPerSegment - 1区間あたりのサンプル数
     * @returns {Array<{x: number, y: number}>} 折れ線の点
     */
    function buildPolylineFromBezierPath(pathItem, samplesPerSegment) {
        var pathPoints = pathItem.pathPoints;
        var isClosed = pathItem.closed;

        var polyline = [];
        var segmentCount = isClosed ? pathPoints.length : (pathPoints.length - 1);

        for (var i = 0; i < segmentCount; i++) {
            var startAnchor = pathPoints[i];
            var endAnchor = pathPoints[(i + 1) % pathPoints.length];

            var startPoint = { x: startAnchor.anchor[0], y: startAnchor.anchor[1] };
            var control1 = { x: startAnchor.rightDirection[0], y: startAnchor.rightDirection[1] };
            var control2 = { x: endAnchor.leftDirection[0], y: endAnchor.leftDirection[1] };
            var endPoint = { x: endAnchor.anchor[0], y: endAnchor.anchor[1] };

            for (var s = 0; s <= samplesPerSegment; s++) {
                /* 区間のつなぎ目は重複させない / Do not repeat the joint between segments */
                if (i > 0 && s === 0) continue;
                polyline.push(pointOnCubicBezier(startPoint, control1, control2, endPoint, s / samplesPerSegment));
            }
        }
        return polyline;
    }

    /**
     * 折れ線の各点までの累積長を返す
     * @param {Array<{x: number, y: number}>} polyline - 折れ線
     * @returns {number[]} 累積長（先頭は 0）
     */
    function getCumulativeLengths(polyline) {
        var cumulativeLengths = [0];
        for (var i = 1; i < polyline.length; i++) {
            cumulativeLengths[i] = cumulativeLengths[i - 1] + getDistance(polyline[i - 1], polyline[i]);
        }
        return cumulativeLengths;
    }

    /**
     * 始点からの距離にある折れ線上の点を返す
     * @param {Array<{x: number, y: number}>} polyline - 折れ線
     * @param {number[]} cumulativeLengths - 累積長
     * @param {number} distance - 始点からの距離
     * @returns {{x: number, y: number}} 点
     */
    function pointAtDistance(polyline, cumulativeLengths, distance) {
        if (distance <= 0) return { x: polyline[0].x, y: polyline[0].y };
        var totalLength = cumulativeLengths[cumulativeLengths.length - 1];
        if (distance >= totalLength) return { x: polyline[polyline.length - 1].x, y: polyline[polyline.length - 1].y };

        var index = 1;
        while (index < cumulativeLengths.length && cumulativeLengths[index] < distance) index++;

        var startLength = cumulativeLengths[index - 1];
        var endLength = cumulativeLengths[index];
        var ratio = (distance - startLength) / (endLength - startLength);

        var startPoint = polyline[index - 1];
        var endPoint = polyline[index];

        return {
            x: startPoint.x + (endPoint.x - startPoint.x) * ratio,
            y: startPoint.y + (endPoint.y - startPoint.y) * ratio
        };
    }

    /**
     * 始点からの距離にある接線の角度を返す（端でも安定させる）
     * @param {Array<{x: number, y: number}>} polyline - 折れ線
     * @param {number[]} cumulativeLengths - 累積長
     * @param {number} distance - 始点からの距離
     * @param {boolean} isClosed - 閉じたパスか
     * @returns {number} 角度（度）
     */
    function tangentDegAtDistance(polyline, cumulativeLengths, distance, isClosed) {
        var totalLength = cumulativeLengths[cumulativeLengths.length - 1];
        if (totalLength <= 0) return 0;

        if (distance < 0) distance = 0;
        if (distance > totalLength) distance = totalLength;

        /* cumulativeLengths[index] >= distance となる区間を探す（distance は全長以下なので index は末尾を超えない）
           Find the segment where the length reaches the distance; index never passes the last point */
        var index = 1;
        while (index < cumulativeLengths.length && cumulativeLengths[index] < distance) index++;

        var startPoint = polyline[index - 1];
        var endPoint = polyline[index];

        /* 長さ 0 の区間なら隣を使う（尖った点・重なった点で有効）/ Use a neighbor for a zero-length segment */
        if ((endPoint.x === startPoint.x) && (endPoint.y === startPoint.y)) {
            if (index + 1 < polyline.length) {
                endPoint = polyline[index + 1];
            } else if (isClosed && polyline.length > 2) {
                endPoint = polyline[1];
            }
        }

        return Math.atan2(endPoint.y - startPoint.y, endPoint.x - startPoint.x) * 180 / Math.PI;
    }

    /**
     * 均等配置の位置（始点からの距離）を返す
     * @param {number} totalLength - パスの長さ
     * @param {number} itemCount - 配置する数
     * @param {boolean} isClosed - 閉じたパスか
     * @param {boolean} useEndpoints - 開いたパスで始点・終点を含めるか
     * @returns {number[]} 距離の配列
     */
    function computeEvenDistances(totalLength, itemCount, isClosed, useEndpoints) {
        var distances = [];
        if (itemCount === 1) {
            distances.push(totalLength / 2);
        } else if (isClosed) {
            for (var i = 0; i < itemCount; i++) distances.push((totalLength * i) / itemCount);
        } else if (useEndpoints) {
            for (var j = 0; j < itemCount; j++) distances.push((totalLength * j) / (itemCount - 1));
        } else {
            for (var k = 0; k < itemCount; k++) distances.push(totalLength * (k + 0.5) / itemCount);
        }
        return distances;
    }

    /**
     * 均等配置の位置にばらつきを加えた位置を返す（始点から昇順）
     * @param {number} totalLength - パスの長さ
     * @param {number} itemCount - 配置する数
     * @param {boolean} isClosed - 閉じたパスか
     * @param {boolean} useEndpoints - 開いたパスで始点・終点を含めるか
     * @param {number} jitterRatio - ばらつきの強さ（間隔に対する比率）
     * @returns {number[]} 距離の配列
     */
    function computeJitteredDistances(totalLength, itemCount, isClosed, useEndpoints, jitterRatio) {
        /* 取りうる範囲 / Allowed range */
        var minDistance = 0;
        var maxDistance = totalLength;
        if (!isClosed && !useEndpoints) {
            var padding = totalLength * 0.02;
            if (padding > 0) {
                minDistance = padding;
                maxDistance = Math.max(padding, totalLength - padding);
            }
        }

        /* 均等配置から少しだけずらす / Start from even spacing and add a little jitter */
        var evenDistances = computeEvenDistances(totalLength, itemCount, isClosed, useEndpoints);
        var step = totalLength / itemCount;
        if (itemCount <= 1) step = totalLength;
        else if (!isClosed && useEndpoints) step = totalLength / (itemCount - 1);
        var jitter = step * jitterRatio;

        var distances = [];
        for (var i = 0; i < itemCount; i++) {
            var distance = evenDistances[i];
            /* 開いたパスで端を含めるときは両端を動かさない / Keep both ends fixed on an open path with endpoints */
            var isFixedEnd = !isClosed && useEndpoints && itemCount > 1 && (i === 0 || i === itemCount - 1);
            if (!isFixedEnd) distance += (Math.random() * 2 - 1) * jitter;

            if (distance < minDistance) distance = minDistance;
            if (distance > maxDistance) distance = maxDistance;
            distances.push(distance);
        }

        /* 間隔はばらつくが、並びはパスに沿って昇順 / Random gaps, but monotonic along the path */
        distances.sort(function (a, b) { return a - b; });
        return distances;
    }

    // =========================================
    // オブジェクトの操作 / Object operations
    // =========================================

    /**
     * 外接矩形の中心を返す
     * @param {PageItem} pageItem - 対象
     * @returns {{x: number, y: number}} 中心
     */
    function getItemCenter(pageItem) {
        var bounds = pageItem.geometricBounds; /* [left, top, right, bottom] */
        return { x: (bounds[0] + bounds[2]) / 2, y: (bounds[1] + bounds[3]) / 2 };
    }

    /**
     * 現在の回転角を返す
     * @param {PageItem} pageItem - 対象
     * @returns {number} 角度（度）。matrix を持たないオブジェクトは 0
     */
    function getItemRotationDeg(pageItem) {
        /* matrix を持つのは配置画像・ラスター・テキストなどだけ。ほかは例外にならず undefined
           Only placed images, rasters, text and the like have a matrix; others return undefined */
        var itemMatrix = pageItem.matrix;
        if (!itemMatrix) return 0;
        return Math.atan2(itemMatrix.mValueB, itemMatrix.mValueA) * 180 / Math.PI;
    }

    /**
     * 中心を基準に回転する（失敗しても続行）
     * @param {PageItem} pageItem - 対象
     * @param {number} angle - 回転角（度）
     * @returns {void}
     */
    function rotateItemSafely(pageItem, angle) {
        try {
            pageItem.rotate(angle, true, true, true, true, Transformation.CENTER);
        } catch (e) { }
    }

    /**
     * 指定の角度になるよう回転する
     * @param {PageItem} pageItem - 対象
     * @param {number} desiredDeg - 目標の角度（度）
     * @returns {void}
     */
    function rotateItemToDeg(pageItem, desiredDeg) {
        var delta = desiredDeg - getItemRotationDeg(pageItem);
        while (delta > 180) delta -= 360;
        while (delta < -180) delta += 360;
        rotateItemSafely(pageItem, delta);
    }

    /**
     * 塗りと線をなしにする
     * @param {PathItem} pathItem - 対象
     * @returns {void}
     */
    function clearFillAndStroke(pathItem) {
        pathItem.filled = false;
        pathItem.stroked = false;
    }

    /**
     * 回転の設定に従って、配置したオブジェクトを回転する
     * @param {PageItem} pageItem - 配置したオブジェクト
     * @param {{mode: string, angle: number, flip180: boolean}} rotationSettings - 回転の設定
     * @param {{x: number, y: number}} baseCenter - 基準パスの中心
     * @param {{polyline: Array, cumulativeLengths: number[], isClosed: boolean}} pathGeometry - パスの形状
     * @param {number} distance - 始点からの距離
     * @returns {void}
     */
    function rotatePlacedItem(pageItem, rotationSettings, baseCenter, pathGeometry, distance) {
        var flipAngle = rotationSettings.flip180 ? 180 : 0;
        var mode = rotationSettings.mode;

        if (mode === "angle") {
            rotateItemSafely(pageItem, (rotationSettings.angle || 0) + flipAngle);
        } else if (mode === "random") {
            rotateItemSafely(pageItem, (Math.random() * 360) - 180 + flipAngle);
        } else if (mode === "radial") {
            /* 基準パスの中心から外向きに立てる / Stand outward from the center of the base path */
            var itemCenter = getItemCenter(pageItem);
            var outwardDeg = Math.atan2(itemCenter.y - baseCenter.y, itemCenter.x - baseCenter.x) * 180 / Math.PI + 270;
            rotateItemToDeg(pageItem, outwardDeg + flipAngle);
        } else if (mode === "tangent") {
            /* パスの接線方向に合わせる / Follow the path tangent */
            var tangentDeg = tangentDegAtDistance(pathGeometry.polyline, pathGeometry.cumulativeLengths, distance, pathGeometry.isClosed);
            rotateItemToDeg(pageItem, tangentDeg + flipAngle);
        } else if (flipAngle !== 0) {
            /* 「正立」でも［180°回転］は効かせる / Rotate 180° still applies in Upright mode */
            rotateItemSafely(pageItem, flipAngle);
        }
    }

    /**
     * ［境界線を隠す／表示］を切り替える
     * @returns {boolean} 切り替えたら true
     */
    function toggleEdges() {
        /* メニューコマンドが使えない状態がある / The menu command may be unavailable */
        try {
            app.executeMenuCommand("edge");
            return true;
        } catch (e) {
            return false;
        }
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * ダイアログを出し、OK なら選択したオブジェクトをパスに沿って配置する
     * @returns {void}
     */
    function main() {
        /* 同じ警告の出し直しを防ぐ。最初の確認より前に用意する / Prevent repeated alerts; set up before the first check */
        var alertLastTimeByKey = {};
        var alertLastSignatureByKey = {};

        if (app.documents.length === 0) {
            showDedupedAlert("alert.noDocument");
            return;
        }

        var doc = app.activeDocument;
        var initialSelection = doc.selection;

        /* 選択が0または1ならダイアログを出さずに終了 / Exit without the dialog when fewer than two objects are selected */
        if (!initialSelection || initialSelection.length < 2) {
            showDedupedAlert("alert.needSelection");
            return;
        }

        /* ランダム間隔の強さ（スライダーで変わる）/ Random spacing strength, changed by the slider */
        var spacingJitterRatio = DEFAULT_SPACING_JITTER_RATIO;

        /* プレビューの状態 / Preview state */
        var previewLayer = null;
        var previewSelectionSnapshot = null;   /* 最初のプレビューの時点の選択。モーダルの間は選択が変わらないので、作り直しにも使う / selection at the first preview; it cannot change while the dialog is modal */
        var previewHiddenEntries = [];         /* { item, wasHidden } */

        /* ランダムの結果を控え、OK でプレビューと同じ結果にする / Keep random results so OK matches the latest preview */
        var lastRandomOrder = null;            /* PageItem[] */
        var lastRandomSpacing = null;          /* { totalLength: number, distances: number[] } */
        var lastShuffleSeed = null;            /* { seed: number, itemCount: number, duplicateCount: number } 複製込みのランダム順 */

        /* ダイアログのコントロール（buildDialog で作る）/ Dialog controls, created in buildDialog() */
        var autoLargestRadio, frontmostRadio, backmostRadio;
        var keepBasePathRadio, hideBasePathRadio, deleteBasePathRadio;
        var duplicateCheckbox, duplicateCountInput, duplicateCountSlider;
        var rotationUprightRadio, rotationRadialRadio, rotationTangentRadio, rotationRandomRadio, rotationAngleRadio, rotationAngleInput, rotationFlipCheckbox;
        var orderForwardRadio, orderReverseRadio, orderRandomRadio;
        var spacingEvenRadio, spacingRandomRadio, spacingJitterSlider;
        var groupPlacedCheckbox, allRandomCheckbox, previewCheckbox;

        /* 実行中は境界線を隠し、終わったら（キャンセル・エラーでも）元に戻す / Hide edges while running and restore them afterwards, even on Cancel or an error */
        var isEdgeToggled = toggleEdges();
        try {
            var arrangeDialog = buildDialog();
            bindDialogEvents();
            updateDuplicateUI();
            updateRotationUI();
            updateSpacingUI();

            addVersionFooter(arrangeDialog);
            prepareDialogWindow(arrangeDialog, SCRIPT_NAME);
            var dialogResult = arrangeDialog.show();

            /* 閉じたらプレビューを片付ける / Clean up the preview on close */
            clearPreview();

            if (dialogResult === 1) applyArrangement();
        } finally {
            if (isEdgeToggled) toggleEdges();
        }

        // -----------------------------------------
        // 警告 / Alerts
        // -----------------------------------------

        /**
         * 警告の重複判定に使う、選択と基準パスの規則の要約を返す
         * @returns {string} 要約
         */
        function getSelectionSignature() {
            if (!doc) return "doc:0"; /* ドキュメントが無いときの警告では doc がまだ無い / doc is unset for the no-document alert */
            var selectionItems = doc.selection;
            if (!selectionItems || selectionItems.length === 0) return "sel:0";
            var countsByType = {};
            for (var i = 0; i < selectionItems.length; i++) {
                /* 文字の選択（TextRange）は [i] が無い / a TextRange selection has no [i] */
                var typeName = (selectionItems[i] && selectionItems[i].typename) ? selectionItems[i].typename : "?";
                countsByType[typeName] = (countsByType[typeName] || 0) + 1;
            }
            var signatureParts = ["sel:" + selectionItems.length];
            for (var typeKey in countsByType) {
                if (countsByType.hasOwnProperty(typeKey)) signatureParts.push(typeKey + ":" + countsByType[typeKey]);
            }
            /* 基準パスの選び方も含める。ダイアログを作る前はまだ無い / Include how the base path is picked; absent before the dialog exists */
            var pickName = "back";
            if (!autoLargestRadio) pickName = "none";
            else if (autoLargestRadio.value) pickName = "auto";
            else if (frontmostRadio.value) pickName = "front";
            signatureParts.push("pick:" + pickName);
            return signatureParts.join("|");
        }

        /**
         * 警告を出す。同じ選択で同じ警告は 15 秒間出し直さない
         * @param {string} labelPath - 警告文の LABELS パス
         * @returns {void}
         */
        function showDedupedAlert(labelPath) {
            var now = new Date().getTime();
            var lastTime = alertLastTimeByKey[labelPath] || 0;
            var signature = getSelectionSignature();
            var lastSignature = alertLastSignatureByKey[labelPath] || "";

            if (signature === lastSignature && (now - lastTime) < 15000) return;

            alertLastTimeByKey[labelPath] = now;
            alertLastSignatureByKey[labelPath] = signature;

            alert(getLabel(labelPath));
        }

        // -----------------------------------------
        // ダイアログ / Dialog
        // -----------------------------------------

        /**
         * ダイアログを組み立てる
         * @returns {Window} ダイアログ
         */
        function buildDialog() {
            var arrangeDialog = new Window("dialog", getLabel("dialog.title"));
            setupWindow(arrangeDialog);

            /* 2カラム / Two columns */
            var columnsGroup = arrangeDialog.add("group");
            columnsGroup.orientation = "row";
            columnsGroup.alignChildren = ["fill", "top"];
            columnsGroup.spacing = COLUMN_SPACING;

            var leftColumn = addColumn(columnsGroup);
            var rightColumn = addColumn(columnsGroup);

            addBasePathPanel(leftColumn);

            var placeObjectsPanel = addOptionPanel(rightColumn, "panel.placeObjects");
            addDuplicatePanel(placeObjectsPanel);
            addRotationPanel(placeObjectsPanel);
            addOrderPanel(placeObjectsPanel);
            addSpacingPanel(placeObjectsPanel);
            addGroupOptionsRow(placeObjectsPanel);

            /* 下部のボタンエリア（左：プレビュー、右：キャンセル／OK）/ Button row (left: Preview, right: Cancel / OK) */
            var buttonRow = addButtonRow(arrangeDialog);
            previewCheckbox = buttonRow.leftGroup.add("checkbox", undefined, getLabel("checkbox.preview"));
            previewCheckbox.helpTip = getLabel("tooltip.preview");
            previewCheckbox.value = false;

            var cancelButton = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
            var okButton = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });

            alignRightOnlyButtonRow(buttonRow);
            /* キャンセルで必ず閉じる / Always close on Cancel */
            cancelButton.onClick = function () {
                arrangeDialog.close(0);
            };
            return arrangeDialog;
        }

        /**
         * 「対象パス」パネル（基準にするパスとその扱い）を作る
         * @param {Group} parentColumn - 追加先のカラム
         * @returns {void}
         */
        function addBasePathPanel(parentColumn) {
            var basePathPanel = addOptionPanel(parentColumn, "panel.basePath");

            /* 基準にするパス / Which path is the base */
            var basePathPickPanel = addOptionPanel(basePathPanel, "panel.basePathPick", 6);
            basePathPickPanel.helpTip = getLabel("tooltip.basePathPick");
            autoLargestRadio = basePathPickPanel.add("radiobutton", undefined, getLabel("radio.autoLargest"));
            autoLargestRadio.helpTip = getLabel("tooltip.autoLargest");
            frontmostRadio = basePathPickPanel.add("radiobutton", undefined, getLabel("radio.frontmost"));
            backmostRadio = basePathPickPanel.add("radiobutton", undefined, getLabel("radio.backmost"));
            autoLargestRadio.value = true;

            /* 基準パスの扱い / What to do with the base path */
            var basePathHandlingPanel = addOptionPanel(basePathPanel, "panel.basePathHandling", 6);
            basePathHandlingPanel.helpTip = getLabel("tooltip.basePathHandling");
            keepBasePathRadio = basePathHandlingPanel.add("radiobutton", undefined, getLabel("radio.basePathModeNone"));
            hideBasePathRadio = basePathHandlingPanel.add("radiobutton", undefined, getLabel("radio.basePathModeHide"));
            deleteBasePathRadio = basePathHandlingPanel.add("radiobutton", undefined, getLabel("radio.basePathModeDelete"));
            hideBasePathRadio.value = true;
        }

        /**
         * 「複製」パネルを作る
         * @param {Panel} parentPanel - 追加先
         * @returns {void}
         */
        function addDuplicatePanel(parentPanel) {
            var duplicateCountTip = getLabel("tooltip.duplicateCount", [DUPLICATE_COUNT_MIN, DUPLICATE_COUNT_MAX]);
            var duplicatePanel = addOptionPanel(parentPanel, "panel.duplicate");
            duplicatePanel.helpTip = duplicateCountTip;

            var duplicateCountRow = duplicatePanel.add("group");
            duplicateCountRow.orientation = "row";
            duplicateCountRow.alignChildren = ["left", "center"];
            duplicateCountRow.spacing = 10;

            duplicateCheckbox = duplicateCountRow.add("checkbox", undefined, "");
            /* 選択がちょうど2つのときだけ最初からオン / On by default only when exactly two objects are selected */
            duplicateCheckbox.value = (initialSelection.length === 2);
            duplicateCheckbox.preferredSize.width = 18;
            duplicateCheckbox.helpTip = getLabel("tooltip.duplicateEnabled");

            /* 増減後は onChange で範囲に収めてスライダーとプレビューをそろえる / onChange syncs the slider and preview */
            duplicateCountInput = addSteppedField(duplicateCountRow, {
                label: labelText("fieldLabel.duplicateCount"),
                text: String(DUPLICATE_COUNT_MIN), characters: 4,
                integer: true, min: DUPLICATE_COUNT_MIN, max: DUPLICATE_COUNT_MAX,
                onStep: function (numberInput) { numberInput.onChange(); }
            });
            duplicateCountInput.helpTip = duplicateCountTip;

            var duplicateSliderRow = duplicatePanel.add("group");
            duplicateSliderRow.orientation = "row";
            duplicateSliderRow.alignChildren = ["left", "center"];

            duplicateCountSlider = duplicateSliderRow.add("slider", undefined, DUPLICATE_COUNT_MIN, DUPLICATE_COUNT_MIN, DUPLICATE_COUNT_MAX);
            duplicateCountSlider.preferredSize.width = SLIDER_WIDTH;
            duplicateCountSlider.helpTip = duplicateCountTip;
        }

        /**
         * 「回転」パネルを作る
         * @param {Panel} parentPanel - 追加先
         * @returns {void}
         */
        function addRotationPanel(parentPanel) {
            var rotationPanel = addOptionPanel(parentPanel, "panel.rotation", 6);
            rotationPanel.helpTip = getLabel("tooltip.rotation");

            /* 回転のラジオは1つのグループにまとめる（排他は setRotationMode で管理）/ One group for the rotation radios; exclusivity is handled in setRotationMode() */
            var rotationRadioGroup = rotationPanel.add("group");
            rotationRadioGroup.orientation = "column";
            rotationRadioGroup.alignChildren = "left";

            rotationUprightRadio = rotationRadioGroup.add("radiobutton", undefined, getLabel("radio.rotationNone"));
            rotationRadialRadio = rotationRadioGroup.add("radiobutton", undefined, getLabel("radio.rotationRadial"));
            rotationRadialRadio.helpTip = getLabel("tooltip.rotationRadial");
            rotationTangentRadio = rotationRadioGroup.add("radiobutton", undefined, getLabel("radio.rotationTangent"));
            rotationTangentRadio.helpTip = getLabel("tooltip.rotationTangent");
            rotationRandomRadio = rotationRadioGroup.add("radiobutton", undefined, getLabel("radio.rotationRandom"));
            rotationRandomRadio.helpTip = getLabel("tooltip.rotationRandom");
            rotationUprightRadio.helpTip = getLabel("tooltip.rotationNone");
            rotationUprightRadio.value = true;

            /* 角度指定（1行）/ Angle on one row */
            var rotationAngleRow = rotationRadioGroup.add("group");
            rotationAngleRow.orientation = "row";
            rotationAngleRow.alignChildren = ["left", "center"];
            rotationAngleRow.spacing = 6;

            rotationAngleRadio = rotationAngleRow.add("radiobutton", undefined, getLabel("radio.rotationAngle"));
            /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
            var rotationAngleFieldGroup = rotationAngleRow.add("group");
            rotationAngleFieldGroup.orientation = "row";
            rotationAngleFieldGroup.alignChildren = ["left", "center"];
            rotationAngleFieldGroup.spacing = 0;
            rotationAngleFieldGroup.margins = 0;
            /* 増減後は onChange で「角度指定」にしてプレビューを作り直す / onChange selects Angle mode and rebuilds the preview */
            var rotationAngleStepper = addStepper(rotationAngleFieldGroup, function () { return rotationAngleInput; }, {
                onStep: function (numberInput) { numberInput.onChange(); }
            });
            rotationAngleInput = rotationAngleFieldGroup.add("edittext", undefined, "0");
            rotationAngleInput.helpTip = getLabel("tooltip.rotationAngle");
            rotationAngleInput.characters = 3;
            bindSteppedArrowKeys(rotationAngleInput, rotationAngleStepper);
            rotationAngleRow.add("statictext", undefined, "°");

            rotationFlipCheckbox = rotationPanel.add("checkbox", undefined, getLabel("checkbox.rotationFlip180"));
            rotationFlipCheckbox.helpTip = getLabel("tooltip.rotationFlip180");
            rotationFlipCheckbox.value = false;
        }

        /**
         * 「順番」パネルを作る
         * @param {Panel} parentPanel - 追加先
         * @returns {void}
         */
        function addOrderPanel(parentPanel) {
            var orderPanel = addOptionPanel(parentPanel, "panel.order");
            orderPanel.helpTip = getLabel("tooltip.order");
            /* ラジオボタンを横に並べる / Radio buttons side by side */
            orderPanel.orientation = "row";
            orderPanel.alignChildren = ["left", "center"];

            orderForwardRadio = orderPanel.add("radiobutton", undefined, getLabel("radio.orderForward"));
            orderForwardRadio.helpTip = getLabel("tooltip.orderForward");
            orderReverseRadio = orderPanel.add("radiobutton", undefined, getLabel("radio.orderReverse"));
            orderReverseRadio.helpTip = getLabel("tooltip.orderReverse");
            orderRandomRadio = orderPanel.add("radiobutton", undefined, getLabel("radio.orderRandom"));
            orderRandomRadio.helpTip = getLabel("tooltip.orderRandom");
            orderForwardRadio.value = true;
        }

        /**
         * 「間隔」パネルを作る
         * @param {Panel} parentPanel - 追加先
         * @returns {void}
         */
        function addSpacingPanel(parentPanel) {
            var spacingPanel = addOptionPanel(parentPanel, "panel.spacing");
            spacingPanel.helpTip = getLabel("tooltip.spacing");

            var spacingRadioGroup = spacingPanel.add("group");
            spacingRadioGroup.orientation = "row";
            spacingRadioGroup.alignChildren = ["left", "center"];
            spacingRadioGroup.spacing = 12;

            spacingEvenRadio = spacingRadioGroup.add("radiobutton", undefined, getLabel("radio.spacingEven"));
            spacingRandomRadio = spacingRadioGroup.add("radiobutton", undefined, getLabel("radio.spacingRandom"));
            spacingEvenRadio.helpTip = getLabel("tooltip.spacingEven");
            spacingRandomRadio.helpTip = getLabel("tooltip.spacingRandom");
            spacingEvenRadio.value = true;

            /* ばらつきの強さ（「ランダム」のときだけ有効）/ Jitter strength, enabled only with Random */
            var spacingSliderRow = spacingPanel.add("group");
            spacingSliderRow.orientation = "row";
            spacingSliderRow.alignChildren = ["left", "center"];

            spacingJitterSlider = spacingSliderRow.add("slider", undefined, spacingJitterRatio, 0.1, 1.0);
            spacingJitterSlider.preferredSize.width = SLIDER_WIDTH;
            spacingJitterSlider.helpTip = getLabel("tooltip.spacingJitter");
        }

        /**
         * 「グループ化」「一括ランダム」の行を中央寄せで作る
         * @param {Panel} parentPanel - 追加先
         * @returns {void}
         */
        function addGroupOptionsRow(parentPanel) {
            var groupOptionsRow = parentPanel.add("group");
            groupOptionsRow.orientation = "row";
            groupOptionsRow.alignment = "fill";
            groupOptionsRow.alignChildren = ["center", "center"];

            addStretchSpacer(groupOptionsRow);

            var groupOptionsInner = groupOptionsRow.add("group");
            groupOptionsInner.orientation = "row";
            groupOptionsInner.alignChildren = ["center", "center"];
            groupOptionsInner.spacing = 12;

            groupPlacedCheckbox = groupOptionsInner.add("checkbox", undefined, getLabel("checkbox.groupPlaced"));
            groupPlacedCheckbox.helpTip = getLabel("tooltip.groupPlaced");
            groupPlacedCheckbox.value = true;

            allRandomCheckbox = groupOptionsInner.add("checkbox", undefined, getLabel("checkbox.allRandom"));
            allRandomCheckbox.helpTip = getLabel("tooltip.allRandom");
            allRandomCheckbox.value = false;

            addStretchSpacer(groupOptionsRow);
        }

        /**
         * ダイアログのイベントを結び付ける
         * @returns {void}
         */
        function bindDialogEvents() {
            /* プレビューを作り直すだけのコントロール / Controls that only rebuild the preview */
            var previewTriggers = [
                autoLargestRadio, frontmostRadio, backmostRadio,
                keepBasePathRadio, hideBasePathRadio, deleteBasePathRadio,
                rotationFlipCheckbox,
                orderForwardRadio, orderReverseRadio, orderRandomRadio
            ];
            for (var i = 0; i < previewTriggers.length; i++) {
                previewTriggers[i].onClick = function () { rebuildPreviewIfNeeded(); };
            }

            duplicateCheckbox.onClick = function () {
                if (duplicateCheckbox.value) {
                    /* オンにしたら複製数を最小値に戻す / Reset the count when turned on */
                    duplicateCountInput.text = String(DUPLICATE_COUNT_MIN);
                    duplicateCountSlider.value = DUPLICATE_COUNT_MIN;
                }
                updateDuplicateUI();
                rebuildPreviewIfNeeded();
            };
            duplicateCountSlider.onChanging = function () {
                /* ドラッグ中は数字だけ更新 / Update only the text while dragging */
                duplicateCountInput.text = String(clampDuplicateCount(duplicateCountSlider.value));
            };
            duplicateCountSlider.onChange = function () { syncDuplicateCountFromText(); };
            duplicateCountInput.onChange = function () { syncDuplicateCountFromText(); };

            rotationUprightRadio.onClick = function () { onRotationModeClicked("none"); };
            rotationRadialRadio.onClick = function () { onRotationModeClicked("radial"); };
            rotationTangentRadio.onClick = function () { onRotationModeClicked("tangent"); };
            rotationAngleRadio.onClick = function () { onRotationModeClicked("angle"); };
            rotationRandomRadio.onClick = function () { onRotationModeClicked("random"); };
            rotationAngleInput.onChange = function () {
                /* 数値でなければ 0 に戻す / Reset non-numbers to 0 */
                if (isNaN(parseFloat(rotationAngleInput.text))) rotationAngleInput.text = "0";
                /* 角度を編集したら「角度指定」にする / Editing the angle selects Angle mode */
                setRotationMode("angle");
                rebuildPreviewIfNeeded();
            };

            spacingEvenRadio.onClick = function () {
                lastRandomSpacing = null;
                updateSpacingUI();
                rebuildPreviewIfNeeded();
            };
            spacingRandomRadio.onClick = function () {
                updateSpacingUI();
                rebuildPreviewIfNeeded();
            };
            spacingJitterSlider.onChanging = function () {
                /* ドラッグ中は値だけ更新し、プレビューは作り直さない / Update the value only; no rebuild while dragging */
                spacingJitterRatio = clampJitterRatio(spacingJitterSlider.value);
            };
            spacingJitterSlider.onChange = function () {
                spacingJitterRatio = clampJitterRatio(spacingJitterSlider.value);
                /* 新しい強さでランダム間隔を作り直す / Regenerate the random spacing with the new strength */
                lastRandomSpacing = null;
                rebuildPreviewIfNeeded();
            };

            allRandomCheckbox.onClick = function () { onAllRandomClicked(); };
            previewCheckbox.onClick = function () { onPreviewClicked(); };
        }

        // -----------------------------------------
        // ダイアログの状態 / Dialog state
        // -----------------------------------------

        /**
         * 複製の欄を、チェックボックスに合わせて有効／無効にする（値はそのまま）
         * @returns {void}
         */
        function updateDuplicateUI() {
            var isEnabled = !!duplicateCheckbox.value;
            setSteppedFieldEnabled(duplicateCountInput, isEnabled);
            duplicateCountSlider.enabled = isEnabled;
        }

        /**
         * 複製数の欄の値を範囲内に直してスライダーにそろえ、プレビューを作り直す
         * @returns {void}
         */
        function syncDuplicateCountFromText() {
            var count = clampDuplicateCount(duplicateCountInput.text);
            duplicateCountInput.text = String(count);
            duplicateCountSlider.value = count;
            rebuildPreviewIfNeeded();
        }

        /**
         * 複製数を返す（複製しないときは 1）
         * @returns {number} 複製数
         */
        function getDuplicateCount() {
            if (!duplicateCheckbox.value) return 1;
            return clampDuplicateCount(duplicateCountInput.text);
        }

        /**
         * 回転モードのラジオを設定する（別グループのラジオも含めて排他にする）
         * @param {string} mode - "none" / "angle" / "radial" / "tangent" / "random"
         * @returns {void}
         */
        function setRotationMode(mode) {
            rotationUprightRadio.value = (mode === "none");
            rotationAngleRadio.value = (mode === "angle");
            rotationRadialRadio.value = (mode === "radial");
            rotationTangentRadio.value = (mode === "tangent");
            rotationRandomRadio.value = (mode === "random");
            updateRotationUI();
        }

        /**
         * 角度の欄を「角度指定」のときだけ有効にする
         * @returns {void}
         */
        function updateRotationUI() {
            rotationAngleInput.enabled = !!rotationAngleRadio.value;
            rotationAngleInput.stepperGroup.enabled = rotationAngleInput.enabled;
            redrawSteppersIn(rotationAngleInput.stepperGroup);
        }

        /**
         * ばらつきのスライダーを「ランダム」のときだけ有効にする
         * @returns {void}
         */
        function updateSpacingUI() {
            spacingJitterSlider.enabled = !!spacingRandomRadio.value;
        }

        /**
         * 回転の設定を読み取る
         * @returns {{mode: string, angle: number, flip180: boolean}} 回転の設定
         */
        function getRotationSettings() {
            var mode = "none";
            if (rotationAngleRadio.value) mode = "angle";
            else if (rotationRadialRadio.value) mode = "radial";
            else if (rotationTangentRadio.value) mode = "tangent";
            else if (rotationRandomRadio.value) mode = "random";

            var angle = parseFloat(rotationAngleInput.text);
            if (isNaN(angle)) angle = 0;

            return { mode: mode, angle: angle, flip180: !!rotationFlipCheckbox.value };
        }

        /**
         * 並べる順番のモードを返す
         * @returns {string} "current" / "reverse" / "random"
         */
        function getOrderMode() {
            if (orderReverseRadio.value) return "reverse";
            if (orderRandomRadio.value) return "random";
            return "current";
        }

        /**
         * 間隔のモードを返す
         * @returns {string} "even" / "random"
         */
        function getSpacingMode() {
            return spacingRandomRadio.value ? "random" : "even";
        }

        /**
         * 回転のラジオをクリックしたときの処理
         * @param {string} mode - 回転モード
         * @returns {void}
         */
        function onRotationModeClicked(mode) {
            setRotationMode(mode);

            if (mode === "angle") {
                /* 角度指定にしたら 10° を入れ、すぐ ↑↓ で変えられるようにする / Default to 10° and focus the field so ↑↓ works right away */
                rotationAngleInput.text = "10";
                focusNumberInput(rotationAngleInput);
            }

            rebuildPreviewIfNeeded();
        }

        /**
         * 「一括ランダム」：オンで順番・間隔・回転をランダムに、オフで既定に戻す
         * @returns {void}
         */
        function onAllRandomClicked() {
            var isAllRandom = !!allRandomCheckbox.value;

            setRotationMode(isAllRandom ? "random" : "none");
            if (isAllRandom) {
                orderRandomRadio.value = true;
                spacingRandomRadio.value = true;
            } else {
                orderForwardRadio.value = true;
                spacingEvenRadio.value = true;
            }
            updateSpacingUI();

            /* ランダムの結果を作り直させる / Force new random results */
            lastRandomOrder = null;
            lastRandomSpacing = null;
            if (isAllRandom) lastShuffleSeed = null;

            rebuildPreviewIfNeeded();
        }

        // -----------------------------------------
        // 基準パスと配置対象 / Base path and objects
        // -----------------------------------------

        /**
         * 選択されている規則で基準パス（B）を探す
         * @param {PageItem[]} selectionItems - 選択
         * @returns {PathItem|null} 基準パス
         */
        function findBasePath(selectionItems) {
            if (autoLargestRadio.value) return getLargestPathItem(selectionItems);
            return findPathItemByStacking(selectionItems, !!frontmostRadio.value);
        }

        /**
         * プレビューに使う選択を返す。一度控えたら、選択の状態にかかわらず控えを使う
         * （元を隠すと選択が外れたり、隠したグループの子だけが選択に残ったりするため）
         * @returns {Array|null} 2つ以上の選択。足りなければ null
         */
        function getPreviewSourceSelection() {
            var sourceSelection = previewSelectionSnapshot || doc.selection;
            if (!sourceSelection || sourceSelection.length < 2) return null;
            return sourceSelection;
        }

        /**
         * 選択から基準パス（B）と配置するオブジェクト（A）を決める
         * @param {Array|null} selectionItems - 選択
         * @returns {{problem: string, basePath: PathItem|null, placeItems: PageItem[]}} problem は決められない理由の LABELS パス（決まれば空文字）
         */
        function resolveArrangeTargets(selectionItems) {
            var targets = { problem: "", basePath: null, placeItems: [] };
            if (!selectionItems || selectionItems.length < 2) {
                targets.problem = "alert.needSelection";
                return targets;
            }
            targets.basePath = findBasePath(selectionItems);
            if (!targets.basePath) {
                targets.problem = "alert.noBasePath";
                return targets;
            }
            targets.placeItems = collectPlaceableItems(selectionItems, targets.basePath);
            if (targets.placeItems.length === 0) targets.problem = "alert.noItems";
            return targets;
        }

        /**
         * 並べる順番を適用した配列を返す。ランダムは OK のときにプレビューの順を使い回す
         * @param {PageItem[]} sourceItems - 並べるオブジェクト
         * @param {string} orderMode - "current" / "reverse" / "random"
         * @param {boolean} isPreview - プレビューか
         * @returns {PageItem[]} 並べた配列
         */
        function orderArrangeItems(sourceItems, orderMode, isPreview) {
            var orderedItems = sortByStackingOrder(sourceItems);

            if (orderMode !== "random") {
                lastRandomOrder = null;
                if (orderMode === "reverse") orderedItems.reverse();
                return orderedItems;
            }

            if (!isPreview) {
                var reusedItems = reorderByStoredOrder(orderedItems, lastRandomOrder);
                if (reusedItems) return reusedItems;
            }

            /* 新しく混ぜる（最新の順はプレビューが作る）/ New shuffle; the preview produces the latest order */
            var shuffledItems = copyArray(orderedItems);
            shuffleInPlace(shuffledItems);
            lastRandomOrder = copyArray(shuffledItems);
            return shuffledItems;
        }

        /**
         * 各オブジェクトを複製して、元を含めて duplicateCount 個ずつにする
         * @param {PageItem[]} sourceItems - 元のオブジェクト
         * @param {number} duplicateCount - 1つあたりの個数
         * @returns {PageItem[]} 元と複製を並べた配列
         */
        function expandWithDuplicates(sourceItems, duplicateCount) {
            var expandedItems = [];
            for (var i = 0; i < sourceItems.length; i++) {
                expandedItems.push(sourceItems[i]);
                for (var copyIndex = 1; copyIndex < duplicateCount; copyIndex++) {
                    var duplicatedItem = duplicateBeside(sourceItems[i]);
                    if (duplicatedItem) expandedItems.push(duplicatedItem);
                }
            }
            return expandedItems;
        }

        /**
         * オブジェクトを複製する。親の後ろに置けないときは現在のレイヤーの末尾に置く
         * @param {PageItem} sourceItem - 元のオブジェクト
         * @returns {PageItem|null} 複製。できなければ null
         */
        function duplicateBeside(sourceItem) {
            try {
                return sourceItem.duplicate(sourceItem.parent, ElementPlacement.PLACEAFTER);
            } catch (e) {
                try {
                    return sourceItem.duplicate(doc.activeLayer, ElementPlacement.PLACEATEND);
                } catch (err) {
                    return null;
                }
            }
        }

        // -----------------------------------------
        // 配置 / Arrange
        // -----------------------------------------

        /**
         * ランダム間隔の位置を返す。OK ではプレビューと同じ位置を使い回す
         * @param {number} totalLength - パスの長さ
         * @param {number} itemCount - 配置する数
         * @param {boolean} isClosed - 閉じたパスか
         * @param {boolean} isPreview - プレビューか
         * @returns {number[]} 距離の配列
         */
        function getRandomDistances(totalLength, itemCount, isClosed, isPreview) {
            if (!isPreview && lastRandomSpacing && lastRandomSpacing.distances && lastRandomSpacing.distances.length === itemCount &&
                Math.abs(Number(lastRandomSpacing.totalLength) - Number(totalLength)) < 0.01) {
                return copyArray(lastRandomSpacing.distances);
            }
            var distances = computeJitteredDistances(totalLength, itemCount, isClosed, USE_ENDPOINTS, clampJitterRatio(spacingJitterRatio));
            lastRandomSpacing = { totalLength: totalLength, distances: copyArray(distances) };
            return distances;
        }

        /**
         * オブジェクトをパスに沿って配置し、回転する
         * @param {PathItem} pathItem - 基準パス
         * @param {PageItem[]} targetItems - 配置するオブジェクト（この順に始点から並べる）
         * @param {{mode: string, angle: number, flip180: boolean}} rotationSettings - 回転の設定
         * @param {string} spacingMode - "even" / "random"
         * @param {boolean} isPreview - プレビューか
         * @returns {boolean} 配置できたら true
         */
        function arrangeAlongPath(pathItem, targetItems, rotationSettings, spacingMode, isPreview) {
            var pathPoints = pathItem.pathPoints;
            if (!pathPoints || pathPoints.length < 2) {
                showDedupedAlert("alert.pathTooShort");
                return false;
            }

            var polyline = buildPolylineFromBezierPath(pathItem, SAMPLES_PER_SEGMENT);
            if (polyline.length < 2) {
                showDedupedAlert("alert.pathAnalyzeFailed");
                return false;
            }

            var cumulativeLengths = getCumulativeLengths(polyline);
            var totalLength = cumulativeLengths[cumulativeLengths.length - 1];
            if (totalLength <= 0) {
                showDedupedAlert("alert.pathLengthZero");
                return false;
            }

            var itemCount = targetItems.length;
            var isClosedPath = !!pathItem.closed;
            var pathGeometry = { polyline: polyline, cumulativeLengths: cumulativeLengths, isClosed: isClosedPath };

            /* 「放射状」の中心 / Center for the Radial mode */
            var baseCenter = getItemCenter(pathItem);

            var distances;
            if (spacingMode === "random") {
                distances = getRandomDistances(totalLength, itemCount, isClosedPath, isPreview);
            } else {
                lastRandomSpacing = null;
                distances = computeEvenDistances(totalLength, itemCount, isClosedPath, USE_ENDPOINTS);
            }

            for (var j = 0; j < itemCount; j++) {
                var distance = distances[j];
                var position = pointAtDistance(polyline, cumulativeLengths, distance);

                var itemCenter = getItemCenter(targetItems[j]);
                var dx = position.x - itemCenter.x;
                var dy = position.y - itemCenter.y;
                targetItems[j].translate(dx, dy);

                rotatePlacedItem(targetItems[j], rotationSettings, baseCenter, pathGeometry, distance);

                if (ROTATE_ALONG_TANGENT) {
                    var aheadPosition = pointAtDistance(polyline, cumulativeLengths, Math.min(totalLength, distance + totalLength * 0.001));
                    var tangentAngle = Math.atan2(aheadPosition.y - position.y, aheadPosition.x - position.x) * 180 / Math.PI;
                    targetItems[j].rotate(tangentAngle, true, true, true, true, Transformation.CENTER);
                }
            }
            return true;
        }

        // -----------------------------------------
        // プレビュー / Preview
        // -----------------------------------------

        /**
         * プレビュー中に隠したオブジェクトの表示状態を戻す
         * @returns {void}
         */
        function restoreHiddenItems() {
            for (var i = 0; i < previewHiddenEntries.length; i++) {
                previewHiddenEntries[i].item.hidden = previewHiddenEntries[i].wasHidden;
            }
            previewHiddenEntries = [];
        }

        /**
         * プレビュー中だけ元のオブジェクトを隠す（元の表示状態を控える）
         * @param {PageItem} pageItem - 隠すオブジェクト
         * @returns {void}
         */
        function hideForPreview(pageItem) {
            if (!pageItem) return;
            for (var i = 0; i < previewHiddenEntries.length; i++) {
                if (previewHiddenEntries[i].item === pageItem) return;
            }
            previewHiddenEntries.push({ item: pageItem, wasHidden: !!pageItem.hidden });
            pageItem.hidden = true;
        }

        /**
         * プレビューを消し、隠したオブジェクトと選択を戻す
         * @returns {void}
         */
        function clearPreview() {
            if (previewLayer) previewLayer.remove();
            previewLayer = null;
            restoreHiddenItems();

            /* 元を表示に戻してから、控えた選択に戻す（隠している間は選択できない） / Restore the saved selection once the originals are visible again */
            if (previewSelectionSnapshot) doc.selection = previewSelectionSnapshot;

            app.redraw();
        }

        /**
         * 各オブジェクトを duplicateCount 個ずつ、グループの末尾に複製する
         * @param {PageItem[]} sourceItems - 元のオブジェクト
         * @param {GroupItem} targetGroup - 複製先のグループ
         * @param {number} duplicateCount - 1つあたりの複製数
         * @returns {PageItem[]} 複製
         */
        function duplicateIntoGroup(sourceItems, targetGroup, duplicateCount) {
            var duplicatedItems = [];
            for (var i = 0; i < sourceItems.length; i++) {
                for (var copyIndex = 0; copyIndex < duplicateCount; copyIndex++) {
                    duplicatedItems.push(sourceItems[i].duplicate(targetGroup, ElementPlacement.PLACEATEND));
                }
            }
            return duplicatedItems;
        }

        /**
         * プレビューを作り直す（複製を最前面の一時レイヤーに並べ、元は隠す）
         * @returns {boolean} 作れたら true
         */
        function buildPreview() {
            clearPreview();

            var sourceSelection = getPreviewSourceSelection();
            if (!sourceSelection) return false;
            previewSelectionSnapshot = copyArray(sourceSelection);

            var targets = resolveArrangeTargets(sourceSelection);
            if (targets.problem) return false;
            var basePath = targets.basePath;
            var sourceItems = targets.placeItems;

            var orderMode = getOrderMode();
            var orderedSourceItems = orderArrangeItems(sourceItems, orderMode, true);
            var duplicateCount = getDuplicateCount();

            /* プレビュー用レイヤーを最前面に作る / Create the preview layer on top */
            previewLayer = doc.layers.add();
            previewLayer.name = PREVIEW_LAYER_NAME;

            /* 形状の計算用に基準パスを複製 / Duplicate the base path for the geometry */
            var previewGroup = previewLayer.groupItems.add();
            previewGroup.name = "Preview_ArrangedAlongPath";
            var previewPath = basePath.duplicate(previewGroup, ElementPlacement.PLACEATBEGINNING);

            /* 「塗り／線」なしはプレビュー側だけに反映 / Apply "no fill / no stroke" to the preview copy only */
            if (hideBasePathRadio.value) clearFillAndStroke(previewPath);

            var previewItems = duplicateIntoGroup(orderedSourceItems, previewGroup, duplicateCount);
            if (previewItems.length === 0) {
                clearPreview();
                return false;
            }

            /* ランダム順で複製ありなら、複製も含めてまとめて混ぜ、OK 用にシードを控える / Shuffle all copies together and keep the seed for OK */
            if (orderMode === "random" && duplicateCount > 1) {
                lastShuffleSeed = { seed: createShuffleSeed(), itemCount: previewItems.length, duplicateCount: duplicateCount };
                shuffleInPlace(previewItems, createSeededRandom(lastShuffleSeed.seed));
            } else {
                lastShuffleSeed = null;
            }

            if (!arrangeAlongPath(previewPath, previewItems, getRotationSettings(), getSpacingMode(), true)) {
                clearPreview();
                return false;
            }

            /* 「削除」なら配置後にプレビューのパスを消す / With Delete, remove the preview path after arranging */
            if (deleteBasePathRadio.value) previewPath.remove();

            /* プレビュー中は元のオブジェクトを隠す / Hide the originals while previewing */
            hideForPreview(basePath);
            for (var h = 0; h < sourceItems.length; h++) hideForPreview(sourceItems[h]);

            /* 選択は戻さない。隠したオブジェクトは選択できず、隠したグループの子だけが選択に残ることがある。clearPreview() で戻す
               Leave the selection alone: hidden art cannot be selected and may leave a hidden group's children selected; clearPreview() restores it */
            app.redraw();

            return true;
        }

        /**
         * プレビューがオンなら作り直す。作れなければプレビューをオフにする
         * @returns {void}
         */
        function rebuildPreviewIfNeeded() {
            if (!previewCheckbox.value) return;
            var isBuilt = false;
            try {
                isBuilt = buildPreview();
            } catch (e) { /* 想定外の DOM エラーでもダイアログは閉じない / keep the dialog alive on unexpected DOM errors */ }
            if (!isBuilt) {
                previewCheckbox.value = false;
                clearPreview();
            }
        }

        /**
         * 「プレビュー」をクリックしたときの処理。作る前に選択を確かめ、警告が重ならないようにする
         * @returns {void}
         */
        function onPreviewClicked() {
            if (!previewCheckbox.value) {
                clearPreview();
                return;
            }

            var problemPath = resolveArrangeTargets(getPreviewSourceSelection()).problem;
            if (problemPath) {
                showDedupedAlert(problemPath);
                previewCheckbox.value = false;
                clearPreview();
                return;
            }

            rebuildPreviewIfNeeded();
        }

        // -----------------------------------------
        // 実行 / Apply
        // -----------------------------------------

        /**
         * OK で閉じたあと、選択したオブジェクトをパスに沿って配置する
         * @returns {void}
         */
        function applyArrangement() {
            /* プレビューを片付けたあとの選択（プレビューを作っていれば控えに戻してある） / Selection after the preview is cleared; restored from the snapshot if a preview was built */
            var currentSelection = doc.selection;

            /* B = 選び方で決まる基準パス、A = それ以外で配置できるもの / B = base path by the chosen rule, A = the other placeable items */
            var targets = resolveArrangeTargets(currentSelection);
            if (targets.problem) {
                showDedupedAlert(targets.problem);
                return;
            }
            var basePath = targets.basePath;
            var arrangeItems = targets.placeItems;

            if (hideBasePathRadio.value) clearFillAndStroke(basePath);

            var orderMode = getOrderMode();
            arrangeItems = orderArrangeItems(arrangeItems, orderMode, false);

            var duplicateCount = getDuplicateCount();
            if (duplicateCount > 1) {
                arrangeItems = expandWithDuplicates(arrangeItems, duplicateCount);

                /* ランダム順なら複製も含めて混ぜる。数が同じならプレビューのシードを使う / Shuffle all copies; reuse the preview seed when the counts match */
                if (orderMode === "random") {
                    var canReuseSeed = (lastShuffleSeed !== null && lastShuffleSeed.itemCount === arrangeItems.length && lastShuffleSeed.duplicateCount === duplicateCount);
                    var shuffleSeed = canReuseSeed ? lastShuffleSeed.seed : createShuffleSeed();
                    shuffleInPlace(arrangeItems, createSeededRandom(shuffleSeed));
                }
            }

            if (!arrangeAlongPath(basePath, arrangeItems, getRotationSettings(), getSpacingMode(), false)) return;

            /* 配置したオブジェクトをグループ化（基準パスは含めない）/ Group the placed objects, excluding the base path */
            if (groupPlacedCheckbox.value) {
                var arrangedGroup = doc.groupItems.add();
                arrangedGroup.name = "ArrangedAlongPath";
                for (var i = 0; i < arrangeItems.length; i++) {
                    arrangeItems[i].move(arrangedGroup, ElementPlacement.PLACEATEND);
                }
            }

            /* 基準パスを削除 / Remove the base path */
            if (deleteBasePathRadio.value) basePath.remove();
        }
    }

    main();

})();
