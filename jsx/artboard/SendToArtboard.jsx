#target illustrator
#targetengine "SendToArtboardEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.SendToArtboard
Meta-Default-language=ja
Name=選択したオブジェクトを別のアートボードに複製・移動
Name[en]=Duplicate or move selected objects to another artboard
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.7.0
Release-Date=2027-01-03
Tags=artboard,アートボード
X-com.swwwitch-Script-Name=SendToArtboard
X-com.swwwitch-Updated=2027-01-03
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SendToArtboard.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SendToArtboard.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n82696afa0acd
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/SendToArtboard.jsx
Description-BEGIN
[ja]
選択したオブジェクトを、次・前・指定したアートボード、ほかのすべてのアートボード、または新規アートボードの同じ位置に複製、または移動します。
[en]
Duplicates or moves the selected objects to the same position on the next, previous or specified artboards, all other artboards, or a new one.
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
    "Version": "1.7.0",
    "Name": "選択したオブジェクトを別のアートボードに複製・移動",
    "X-com.swwwitch-Script-Name": "SendToArtboard",
    "X-com.swwwitch-Updated": "2027-01-03",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SendToArtboard.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SendToArtboard.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n82696afa0acd",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/SendToArtboard.jsx"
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

    /* ダイアログの初期値（2回目からは前回の値）/ Initial dialog value; the last used value is kept */
    var DEFAULT_SETTINGS = {
        transferMode: "duplicate",  /* "duplicate"（複製）/ "move"（移動） */
        anchorName: "topLeft",      /* アートボードの基準点（ANCHOR_WIDGET_NAMES の名前）/ reference point for the position */
        destination: "next",        /* "next"（次）/ "previous"（前）/ "specified"（指定）/ "all"（ほかのすべてのアートボード）/ "newLast"（新規、最後）/ "newRight"（新規、オブジェクトのあるアートボードの右）/ "newBelow"（新規、オブジェクトのあるアートボードの下） */
        showsCanvasFrame: true      /* カンバスの送り先のアートボードに赤枠を表示する / show red frames around the destination artboards on the canvas */
    };

    /* 送り先の分け方。ダイアログに並べる順 / destinations by group, in the order shown in the dialog */
    var DESTINATION_GROUPS = {
        existingArtboard: ["next", "previous", "all", "specified"],
        newArtboard: ["newLast", "newRight", "newBelow"]
    };

    var NEW_ARTBOARD_GAP = 20;      /* 新規アートボードとの間隔（pt）。アートボードが2つ以上あるときは、いまの並びの間隔に合わせる / gap before the new artboard (pt); with two or more artboards the current spacing is used */

    /* カンバスに表示する赤枠 / red frames shown on the canvas */
    var CANVAS_FRAME = {
        layerName: "SendToArtboard Preview",  /* 枠を描く一時レイヤーの名前 / name of the temporary layer */
        strokeWidth: 10,                      /* 線幅（pt）/ stroke width (pt) */
        opacity: 50,                          /* 不透明度（%）/ opacity (%) */
        rgb: [255, 0, 0],
        cmyk: [0, 100, 100, 0]
    };

    // =========================================
    // レイアウト / Layout
    // =========================================

    var ARTBOARD_DROPDOWN_WIDTH = 180;  /* アートボードの一覧の幅（長い名前でダイアログを広げない）/ fixed width, so a long name cannot widen the dialog */
    var MAP_SIZE = [320, 240];          /* アートボードの配置図の最小の幅と高さ（px）。高さは左の列に合わせて伸びる / minimum size of the artboard map; it stretches to the height of the left column */
    var ANCHOR_PANEL_WIDTH = { ja: 130, en: 170 };  /* ［アートボード基準］の最小幅（見出しが切れないように）/ minimum width, so that the panel title is not cut off */
    var MAP_INSET = 10;                 /* 配置図の枠とアートボードの間（px）/ gap between the map edge and the artboards */
    var MAP_MAX_ITEMS = 500;            /* 配置図に描くオブジェクトの上限（多いと描き直しが遅い）/ max objects drawn in the map, to keep redraws fast */
    var MAP_NUMBER_SIZE = 11;           /* 配置図の番号の文字サイズ / font size of the numbers in the map */
    var TARGET_FRAME_WIDTH = 2;         /* 送り先の赤枠の太さ（px）/ width of the red frame */
    var MAP_COLORS = {
        backdrop: [0.55, 0.55, 0.55, 1],
        artboard: [1, 1, 1, 1],
        newArtboard: [0.82, 0.82, 0.82, 1],  /* これから作るアートボード / the artboard to be created */
        outline: [0.35, 0.35, 0.35, 1],
        object: [0.72, 0.78, 0.88, 1],  /* 選択したオブジェクト / selected objects */
        number: [0.35, 0.35, 0.35, 1],
        target: [0.9, 0.1, 0.1, 1]      /* 送り先 / destination */
    };
    var DESTINATION_RADIO_SPACING = 14;  /* 送り先の詳細のラジオボタンの間隔（px）/ gap between the destination radio buttons */
    var ARTBOARD_DROPDOWN_INDENT = 18;  /* ラジオボタンの文字にそろえる字下げ / indent matching the radio button text */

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
    // 設定の保存 / Settings store
    // =========================================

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
            title: { ja: "別のアートボードに複製・移動", en: "Send to Another Artboard" }
        },
        panel: {
            transferMode: { ja: "オブジェクト", en: "Objects" },
            destination: { ja: "送り先", en: "Destination" },
            anchor: { ja: "アートボード基準", en: "Artboard Reference Point" }
        },
        radio: {
            duplicate: { ja: "複製", en: "Duplicate" },
            move: { ja: "移動", en: "Move" },
            existingArtboard: { ja: "既存のアートボード", en: "Existing artboard" },
            newArtboard: { ja: "新規アートボード", en: "New artboard" },
            next: { ja: "次", en: "Next" },
            previous: { ja: "前", en: "Previous" },
            specified: { ja: "指定", en: "Specified" },
            all: { ja: "ほかのすべて", en: "All others" },
            newLast: { ja: "最後", en: "Last" },
            newRight: { ja: "右", en: "Right" },
            newBelow: { ja: "下", en: "Below" }
        },
        checkbox: {
            wholeArtboard: { ja: "すべて", en: "All" },
            canvasFrame: { ja: "カンバスに赤枠を表示", en: "Show red frames on canvas" }
        },
        tooltip: {
            canvasFrame: { ja: "送り先のアートボードを、カンバス上でも赤枠で囲みます。枠はダイアログボックスを閉じると消えます", en: "Also frame the destination artboards in red on the canvas. The frames go away when the dialog box closes" },
            wholeArtboard: { ja: "選択にかかわらず、現在のアートボードにあるすべてのオブジェクトを対象にします（ロック・非表示のもの、ガイドは除く）", en: "Send every object on the active artboard, whatever is selected (except locked or hidden objects and guides)" },
            duplicate: { ja: "元のオブジェクトを残し、送り先のアートボードの同じ位置に複製します", en: "Keep the originals and place copies at the same position on the destination artboard" },
            move: { ja: "送り先のアートボードの同じ位置に移動します", en: "Move the objects to the same position on the destination artboard" },
            existingArtboard: { ja: "いまあるアートボードに送ります", en: "Send the objects to artboards that already exist" },
            newArtboard: { ja: "オブジェクトのあるアートボードと同じ大きさのアートボードを作り、そこに送ります", en: "Create an artboard of the same size as the one the objects are on and send the objects to it" },
            next: { ja: "オブジェクトのあるアートボードの、1つ次に送ります（［アートボード］パネルの並び順）", en: "Send each object to the artboard after its own, in the order of the Artboards panel" },
            previous: { ja: "オブジェクトのあるアートボードの、1つ前に送ります（［アートボード］パネルの並び順）", en: "Send each object to the artboard before its own, in the order of the Artboards panel" },
            specified: { ja: "一覧、または配置図で選んだアートボードに送ります", en: "Send the objects to the artboards chosen in the list or in the map" },
            all: { ja: "オブジェクトのあるアートボード以外の、すべてのアートボードに複製します", en: "Duplicate the objects to every artboard other than their own" },
            newLast: { ja: "オブジェクトのあるアートボードと同じ大きさのアートボードを、並びの最後に作り、そこに送ります", en: "Create an artboard of the same size at the end of the layout and send the objects to it" },
            newRight: { ja: "オブジェクトのあるアートボードの右に新規アートボードを作り、そこに送ります。場所が空いていなければ、右にあるアートボードをアートワークと一緒にずらします", en: "Create an artboard to the right of the one the objects are on and send the objects to it. If there is no room, the artboards on the right move over together with their artwork" },
            newBelow: { ja: "オブジェクトのあるアートボードの真下に新規アートボードを作り、そこに送ります。場所が空いていなければ、下にあるアートボードをアートワークと一緒にずらします", en: "Create an artboard directly below the one the objects are on and send the objects to it. If there is no room, the artboards below move down together with their artwork" },
            map: { ja: "アートボードの配置です。送り先を赤枠で、対象のオブジェクトを青みのグレーで示します。新規アートボードはグレーで塗ります。クリックで送り先を指定、shift＋クリックで追加・解除", en: "The artboard layout. Destinations are framed in red and the objects to send are shown in blue-gray. A new artboard is filled with gray. Click to choose the destination; Shift-click to add or remove one" },
            anchor: { ja: "大きさの異なるアートボードに送るとき、アートボードのどこからの距離を保つか", en: "Which point of the artboard to keep the distance from when the artboards differ in size" }
        },
        button: {
            cancel: { ja: "キャンセル", en: "Cancel" },
            ok: { ja: "OK", en: "OK" }
        },
        alert: {
            noDocument: { ja: "ドキュメントを開いてください。", en: "Please open a document." },
            noSelection: { ja: "オブジェクトを選択してください。", en: "Please select one or more objects." },
            emptyArtboard: { ja: "現在のアートボードに、対象のオブジェクトがありません。", en: "There are no objects to send on the active artboard." },
            noDestination: { ja: "送り先のアートボードがなく、新規アートボードを作るスペースもありません。", en: "There is no other artboard, and no room for a new one." },
            alreadyThere: { ja: "選択したオブジェクトは、すでに指定したアートボードにあります。", en: "The selected objects are already on the specified artboard." },
            skippedEdge: {
                ja: "送り先のアートボードがないため、{count}個のオブジェクトはそのままにしました。",
                en: "Objects left as they were because there is no destination artboard: {count}"
            },
            skippedSame: {
                ja: "すでに指定したアートボードにあるため、{count}個のオブジェクトはそのままにしました。",
                en: "Objects left as they were because they are already on the specified artboard: {count}"
            }
        }
    };

    // =========================================
    // 移動量の計算 / Offset planning
    // =========================================

    var MAX_ARTBOARD_COUNT = 1000;  /* Illustrator の上限 / Illustrator's limit */

    /**
     * 1つのオブジェクトの送り先
     * @typedef {Object} TransferEntry
     * @property {PageItem} item - 対象のオブジェクト
     * @property {number} itemIndex - 選択の中での番号
     * @property {number} targetIndex - 送り先のアートボードの番号
     * @property {number} dx - 横の移動量（pt）
     * @property {number} dy - 縦の移動量（pt）
     */

    /**
     * ダイアログの設定
     * @typedef {Object} TransferSettings
     * @property {string} transferMode - "duplicate"（複製）/ "move"（移動）
     * @property {string} destination - "next"（次）/ "previous"（前）/ "specified"（指定）/ "all"（ほかのすべてのアートボード）/ "newLast"（新規、最後）/ "newRight"（新規、オブジェクトのあるアートボードの右）/ "newBelow"（新規、オブジェクトのあるアートボードの下）
     * @property {number[]} specifiedIndexes - 指定したアートボードの番号（1つ以上）
     * @property {string} anchorName - アートボードの基準点（"topLeft" など）
     */

    /**
     * ダイアログと配置図で使う、選択とアートボードの情報
     * @typedef {Object} TransferContext
     * @property {PageItem[]} items - 対象のオブジェクト
     * @property {Object} availability - findAvailableDestinations() の結果
     * @property {number[][]} artboardRects - いまあるアートボードの範囲
     * @property {Object} insertPlans - 新規アートボードの計画（newLast / newRight / newBelow）。作れないものは null
     * @property {number[]} sourceIndexes - オブジェクトごとの、いまあるアートボードの番号
     * @property {number[][]} itemBounds - オブジェクトごとの境界
     */

    /**
     * オブジェクトの境界を返す（クリップグループはマスクの境界）
     * @param {PageItem} item - 対象のオブジェクト
     * @returns {number[]} 境界 [左, 上, 右, 下]
     */
    function getItemBounds(item) {
        /* クリップグループのマスクは最前面の子 / the mask of a clip group is its frontmost child */
        if (item.typename === "GroupItem" && item.clipped && item.pageItems.length > 0) {
            return item.pageItems[0].geometricBounds;
        }
        return item.geometricBounds;
    }

    /**
     * オブジェクトのあるアートボードを探す（中心を含むもの、なければ重なりが最も大きいもの）
     * @param {number[]} bounds - オブジェクトの境界 [左, 上, 右, 下]
     * @param {number[][]} artboardRects - アートボードの範囲
     * @param {number} fallbackIndex - どのアートボードにも重ならないときの番号
     * @returns {number} アートボードの番号
     */
    function findArtboardIndex(bounds, artboardRects, fallbackIndex) {
        var centerX = (bounds[0] + bounds[2]) / 2;
        var centerY = (bounds[1] + bounds[3]) / 2;
        var bestIndex = fallbackIndex;
        var bestArea = -1;
        for (var i = 0; i < artboardRects.length; i++) {
            var rect = artboardRects[i];
            if (centerX >= rect[0] && centerX <= rect[2] && centerY <= rect[1] && centerY >= rect[3]) return i;
            var overlapWidth = Math.min(bounds[2], rect[2]) - Math.max(bounds[0], rect[0]);
            var overlapHeight = Math.min(bounds[1], rect[1]) - Math.max(bounds[3], rect[3]);
            /* 水平・垂直の線は面積が0なので、0も重なりとみなす / straight lines have no area, so zero still counts */
            if (overlapWidth < 0 || overlapHeight < 0) continue;
            if (overlapWidth * overlapHeight > bestArea) {
                bestArea = overlapWidth * overlapHeight;
                bestIndex = i;
            }
        }
        return bestIndex;
    }

    /**
     * すべてのアートボードの範囲を返す
     * @param {Document} doc - 対象ドキュメント
     * @returns {number[][]} アートボードの範囲 [左, 上, 右, 下]
     */
    function readArtboardRects(doc) {
        var artboardRects = [];
        for (var i = 0; i < doc.artboards.length; i++) artboardRects.push(doc.artboards[i].artboardRect);
        return artboardRects;
    }

    /**
     * オブジェクトごとに、いまあるアートボードの番号を求める
     * @param {number[][]} itemBounds - オブジェクトごとの境界
     * @param {number[][]} artboardRects - アートボードの範囲
     * @param {number} activeIndex - 現在のアートボードの番号
     * @returns {number[]} itemBounds と同じ順の番号
     */
    function findSourceIndexes(itemBounds, artboardRects, activeIndex) {
        var sourceIndexes = [];
        for (var i = 0; i < itemBounds.length; i++) {
            sourceIndexes.push(findArtboardIndex(itemBounds[i], artboardRects, activeIndex));
        }
        return sourceIndexes;
    }

    /**
     * 送り先のアートボードの番号をすべて求める（2つ以上になるのは、ほかのすべてのアートボードか、複数を指定したとき）
     * @param {number} sourceIndex - いまあるアートボードの番号
     * @param {TransferSettings} transferSettings - ダイアログの設定
     * @param {ArtboardView} artboardView - buildArtboardView() の結果
     * @returns {number[]} 番号の一覧。送り先がない、またはいまと同じなら空
     */
    function getTargetIndexes(sourceIndex, transferSettings, artboardView) {
        var artboardCount = artboardView.artboardRects.length;
        var candidates = [];
        var i;
        if (transferSettings.destination === "next") candidates = [sourceIndex + 1];
        if (transferSettings.destination === "previous") candidates = [sourceIndex - 1];
        if (transferSettings.destination === "specified") candidates = transferSettings.specifiedIndexes;
        if (artboardView.newIndex >= 0) candidates = [artboardView.newIndex];
        if (transferSettings.destination === "all") {
            for (i = 0; i < artboardCount; i++) candidates.push(i);
        }
        var targetIndexes = [];
        for (i = 0; i < candidates.length; i++) {
            if (candidates[i] >= 0 && candidates[i] < artboardCount && candidates[i] !== sourceIndex) targetIndexes.push(candidates[i]);
        }
        return targetIndexes;
    }

    /**
     * 複数のアートボードに送る設定かを返す（1つのオブジェクトを複数の場所へは移動できないので、複製だけにする）
     * @param {TransferSettings} transferSettings - ダイアログの設定
     * @returns {boolean} 複数に送るなら true
     */
    function isMultipleDestination(transferSettings) {
        return transferSettings.destination === "all" ||
            (transferSettings.destination === "specified" && transferSettings.specifiedIndexes.length > 1);
    }

    /**
     * すべてのアートボードの外側の範囲を求める（元のアートボードと同じ大きさ。右、入らなければ下）
     * @param {number[][]} artboardRects - いまあるアートボードの範囲
     * @param {number[]} sourceRect - 大きさと位置の元にするアートボードの範囲
     * @param {number[]} canvasRect - カンバスの範囲
     * @returns {number[]|null} 範囲。カンバスに入らなければ null
     */
    function findOuterArtboardRect(artboardRects, sourceRect, canvasRect) {
        var rightEdge = artboardRects[0][2];
        var bottomEdge = artboardRects[0][3];
        for (var i = 1; i < artboardRects.length; i++) {
            rightEdge = Math.max(rightEdge, artboardRects[i][2]);
            bottomEdge = Math.min(bottomEdge, artboardRects[i][3]);
        }
        var artboardWidth = sourceRect[2] - sourceRect[0];
        var artboardHeight = sourceRect[1] - sourceRect[3];
        var newLeft = rightEdge + NEW_ARTBOARD_GAP;
        if (newLeft + artboardWidth <= canvasRect[2]) {
            return [newLeft, sourceRect[1], newLeft + artboardWidth, sourceRect[3]];
        }
        var newTop = bottomEdge - NEW_ARTBOARD_GAP;
        if (newTop - artboardHeight >= canvasRect[3]) {
            return [sourceRect[0], newTop, sourceRect[2], newTop - artboardHeight];
        }
        return null;
    }

    /**
     * 送る直前のアートボードの様子（新規アートボードに送るときは、それを足して、ほかをずらしたあと）
     * @typedef {Object} ArtboardView
     * @property {number[][]} artboardRects - アートボードの範囲
     * @property {number[]} sourceIndexes - オブジェクトごとの、いまあるアートボードの番号
     * @property {number[][]} itemBounds - オブジェクトごとの境界
     * @property {number} newIndex - 新規アートボードの番号。なければ -1
     */

    /**
     * 送り先に合わせて、送る直前のアートボードの様子を求める
     * @param {TransferContext} context - 選択とアートボードの情報
     * @param {string} destination - 送り先
     * @returns {ArtboardView} アートボードの様子
     */
    function buildArtboardView(context, destination) {
        var insertPlan = context.insertPlans[destination];
        if (!insertPlan) {
            return { artboardRects: context.artboardRects, sourceIndexes: context.sourceIndexes, itemBounds: context.itemBounds, newIndex: -1 };
        }
        var finalRects = insertPlan.finalLayout.existingRects;
        var insertIndex = insertPlan.insertIndex;
        var sourceIndexes = [];
        var itemBounds = [];
        for (var i = 0; i < context.sourceIndexes.length; i++) {
            var sourceIndex = context.sourceIndexes[i];
            var dx = finalRects[sourceIndex][0] - context.artboardRects[sourceIndex][0];
            var dy = finalRects[sourceIndex][1] - context.artboardRects[sourceIndex][1];
            var bounds = context.itemBounds[i];
            sourceIndexes.push(sourceIndex < insertIndex ? sourceIndex : sourceIndex + 1);
            itemBounds.push([bounds[0] + dx, bounds[1] + dy, bounds[2] + dx, bounds[3] + dy]);
        }
        return {
            artboardRects: finalRects.slice(0, insertIndex).concat(insertPlan.finalLayout.newRects, finalRects.slice(insertIndex)),
            sourceIndexes: sourceIndexes,
            itemBounds: itemBounds,
            newIndex: insertIndex
        };
    }

    /**
     * 選択したオブジェクトの送り先と移動量を求める（送り先のないものは除く）
     * @param {PageItem[]} selectedItems - 選択したオブジェクト
     * @param {ArtboardView} artboardView - buildArtboardView() の結果
     * @param {TransferSettings} transferSettings - ダイアログの設定
     * @returns {TransferEntry[]} 送り先の一覧
     */
    function planTransfer(selectedItems, artboardView, transferSettings) {
        var artboardRects = artboardView.artboardRects;
        var sourceIndexes = artboardView.sourceIndexes;
        var transferEntries = [];
        for (var i = 0; i < selectedItems.length; i++) {
            var sourcePoint = getAnchorPointOnBounds(artboardRects[sourceIndexes[i]], transferSettings.anchorName);
            var targetIndexes = getTargetIndexes(sourceIndexes[i], transferSettings, artboardView);
            for (var j = 0; j < targetIndexes.length; j++) {
                /* アートボードの基準の点からの位置を保つ / keep the distance from the reference point of the artboard */
                var targetPoint = getAnchorPointOnBounds(artboardRects[targetIndexes[j]], transferSettings.anchorName);
                transferEntries.push({
                    item: selectedItems[i],
                    itemIndex: i,
                    targetIndex: targetIndexes[j],
                    dx: targetPoint[0] - sourcePoint[0],
                    dy: targetPoint[1] - sourcePoint[1]
                });
            }
        }
        return transferEntries;
    }

    // =========================================
    // アートボードの並びの解析 / Artboard grid analysis
    // =========================================

    /* この節と次の節は AddArtboardPlus.jsx の挿入処理がもと / this section and the next are based on the insertion in AddArtboardPlus.jsx */

    /* 座標が同じとみなす許容値（pt）/ tolerance for treating coordinates as equal */
    var COORDINATE_TOLERANCE_PT = 0.001;
    /* 既存の並びが等間隔のグリッドとみなせる、位置・サイズのずれの許容値（pt）/ tolerance for treating the arrangement as an even grid */
    var GRID_MATCH_TOLERANCE_PT = 0.5;

    /**
     * 2つの座標を許容値つきで同じとみなすか判定する
     * @param {number} coordA - 比較する座標
     * @param {number} coordB - 比較する座標
     * @returns {boolean} 同じとみなせるなら true
     */
    function isSameCoordinate(coordA, coordB) {
        return Math.abs(coordA - coordB) <= COORDINATE_TOLERANCE_PT;
    }

    /**
     * 軸方向のアートボードサイズを返す
     * @param {number[]} artboardRect - アートボードの範囲 [左, 上, 右, 下]
     * @param {number} axisIndex - 0=幅 / 1=高さ
     * @returns {number} 幅または高さ（pt）
     */
    function getArtboardSizeOnAxis(artboardRect, axisIndex) {
        return (axisIndex === 0)
            ? (artboardRect[2] - artboardRect[0])           // 幅 / width
            : Math.abs(artboardRect[3] - artboardRect[1]);  // 高さ / height
    }

    /**
     * 隣り合う2枚から並びの軸を判定する（左端が同じ＝縦並び→1 / 違う＝横並び→0）
     * Detect the layout axis from two neighbors (same left edge ⇒ vertical → 1, otherwise horizontal → 0)
     * @param {number[]} firstRect - 1枚目のアートボードの範囲
     * @param {number[]} secondRect - 2枚目のアートボードの範囲
     * @returns {number} 0=横並び / 1=縦並び
     */
    function detectLayoutAxisIndex(firstRect, secondRect) {
        return isSameCoordinate(firstRect[0], secondRect[0]) ? 1 : 0;
    }

    /**
     * 先頭のアートボードを原点に、グリッド1セルあたりの移動量と列数を求める。
     * アートボードが2つ以上あれば、並びを引き継ぐ（canInheritLayout）。
     * サイズや間隔が混在する並びはグリッドで表せないので、isEvenGrid を false にする
     * Build the grid anchored on the first artboard: step per cell and column count.
     * The layout is inherited when there are two or more artboards (canInheritLayout).
     * Mixed sizes or gaps don't fit a grid, so isEvenGrid is false for them
     * @param {number[][]} existingRects - 既存のアートボードの範囲
     * @param {number} spacingPt - アートボードの間隔（pt）
     * @param {number[]} canvasRect - カンバスの範囲
     * @returns {object} originRect / primaryAxis / secondaryAxis / primarySign / gridStep / columnCount / canInheritLayout / isEvenGrid
     */
    function analyzeArtboardGrid(existingRects, spacingPt, canvasRect) {
        var originRect = existingRects[0];
        /* 並びの向きは、最初の2枚から決める。1枚だけなら右へ / the direction comes from the first two artboards; to the right when there is only one */
        var primaryAxis = (existingRects.length >= 2) ? detectLayoutAxisIndex(originRect, existingRects[1]) : 0;
        var secondaryAxis = 1 - primaryAxis;

        // 既定の移動量：幅＋間隔、高さは上→下で Y が減るので負方向
        // Default step: width + spacing; the height step is negative because Y decreases downward
        var gridStep = [
            getArtboardSizeOnAxis(originRect, 0) + spacingPt,
            -(getArtboardSizeOnAxis(originRect, 1) + spacingPt)
        ];
        var columnCount = 0;
        var isEvenGrid = false;
        var canInheritLayout = (existingRects.length >= 2);

        if (canInheritLayout) {
            var existingPitch = existingRects[1][primaryAxis] - originRect[primaryAxis];
            /* 同じ位置に重なっているときは、既定の移動量のまま使う / Keep the default step when the two coincide */
            var hasPitch = !isSameCoordinate(existingPitch, 0);
            if (hasPitch) gridStep[primaryAxis] = existingPitch;

            // 副軸の座標が先頭と変わる最初のアートボードが次の行の先頭。そのインデックスが列数
            // The first artboard whose secondary coordinate differs starts the next row; its index is the column count
            for (var i = 2; i < existingRects.length; i++) {
                if (!isSameCoordinate(originRect[secondaryAxis], existingRects[i][secondaryAxis])) {
                    gridStep[secondaryAxis] = existingRects[i][secondaryAxis] - originRect[secondaryAxis];
                    columnCount = i;
                    break;
                }
            }
            isEvenGrid = hasPitch && matchesEvenGrid(existingRects, gridStep, columnCount || existingRects.length, primaryAxis);
        }

        return {
            originRect: originRect,
            primaryAxis: primaryAxis,
            secondaryAxis: secondaryAxis,
            primarySign: (gridStep[primaryAxis] < 0) ? -1 : 1,
            secondarySign: (gridStep[secondaryAxis] < 0) ? -1 : 1,
            gridStep: gridStep,
            columnCount: columnCount || countCellsToCanvasEdge(originRect, gridStep[primaryAxis], primaryAxis, canvasRect),
            canInheritLayout: canInheritLayout,
            isEvenGrid: isEvenGrid
        };
    }

    /**
     * すべてのアートボードが同じサイズで、等間隔のグリッドに載っているかを返す
     * @param {number[][]} existingRects - 既存のアートボードの範囲
     * @param {number[]} gridStep - 1セルあたりの移動量 [x, y]
     * @param {number} columnCount - 1行の枚数
     * @param {number} primaryAxis - 0=横並び / 1=縦並び
     * @returns {boolean} グリッドに載っていれば true
     */
    function matchesEvenGrid(existingRects, gridStep, columnCount, primaryAxis) {
        var originRect = existingRects[0];
        for (var i = 1; i < existingRects.length; i++) {
            var cellIndexes = [];
            cellIndexes[primaryAxis] = i % columnCount;
            cellIndexes[1 - primaryAxis] = Math.floor(i / columnCount);
            for (var axisIndex = 0; axisIndex < 2; axisIndex++) {
                var cellOffset = cellIndexes[axisIndex] * gridStep[axisIndex];
                if (Math.abs(existingRects[i][axisIndex] - originRect[axisIndex] - cellOffset) > GRID_MATCH_TOLERANCE_PT) return false;
                if (Math.abs(existingRects[i][axisIndex + 2] - originRect[axisIndex + 2] - cellOffset) > GRID_MATCH_TOLERANCE_PT) return false;
            }
        }
        return true;
    }

    /**
     * 進む向きの側のキャンバス端までに入るセル数を返す（1以上）
     * Number of cells (at least 1) that fit up to the canvas edge in the step direction
     * @param {number[]} originRect - 先頭のアートボードの範囲
     * @param {number} cellStep - 1セルあたりの移動量（向き付き）
     * @param {number} targetAxis - 0=横 / 1=縦
     * @param {number[]} canvasRect - カンバスの範囲
     * @returns {number} セル数
     */
    function countCellsToCanvasEdge(originRect, cellStep, targetAxis, canvasRect) {
        var flowSign = (cellStep < 0) ? -1 : 1;
        var availableLength = getFlowSpan(canvasRect, targetAxis, flowSign).end - getFlowSpan(originRect, targetAxis, flowSign).start;
        return Math.max(1, Math.floor(availableLength / Math.abs(cellStep)));
    }

    /**
     * グリッド上のインデックスの位置を計算する / Calculate the position of a grid index
     * @param {object} artboardGrid - analyzeArtboardGrid() の戻り値
     * @param {number} gridIndex - グリッド上の通し番号
     * @returns {number[]} セルの左上 [x, y]
     */
    function getGridCellPosition(artboardGrid, gridIndex) {
        var cellOffset = [];
        cellOffset[artboardGrid.primaryAxis] = (gridIndex % artboardGrid.columnCount) * artboardGrid.gridStep[artboardGrid.primaryAxis];
        cellOffset[artboardGrid.secondaryAxis] = Math.floor(gridIndex / artboardGrid.columnCount) * artboardGrid.gridStep[artboardGrid.secondaryAxis];
        return [artboardGrid.originRect[0] + cellOffset[0], artboardGrid.originRect[1] + cellOffset[1]];
    }

    /**
     * 並びの進む向きを正とした座標で、範囲の始まりと終わりを返す
     * Start and end of a rect in coordinates that increase along the flow direction
     * @param {number[]} rect - 範囲 [左, 上, 右, 下]
     * @param {number} axisIndex - 0=横 / 1=縦
     * @param {number} flowSign - 座標が増える向きに進むなら 1、減る向きなら -1
     * @returns {{start: number, end: number}} 始まりと終わり
     */
    function getFlowSpan(rect, axisIndex, flowSign) {
        var edgeA = flowSign * rect[axisIndex];
        var edgeB = flowSign * rect[axisIndex + 2];
        return { start: Math.min(edgeA, edgeB), end: Math.max(edgeA, edgeB) };
    }

    /**
     * 範囲をずらした写しを返す
     * @param {number[]} rect - 範囲 [左, 上, 右, 下]
     * @param {number} axisIndex - 0=横 / 1=縦
     * @param {number} distance - ずらす量（pt、座標の向き）
     * @returns {number[]} ずらした範囲
     */
    function offsetRectOnAxis(rect, axisIndex, distance) {
        var movedRect = [rect[0], rect[1], rect[2], rect[3]];
        movedRect[axisIndex] += distance;
        movedRect[axisIndex + 2] += distance;
        return movedRect;
    }

    /**
     * 範囲の始まり（進む向きで見た手前の辺）を、指定の位置に合わせた写しを返す
     * @param {number[]} rect - 範囲
     * @param {number} axisIndex - 0=横 / 1=縦
     * @param {number} flowSign - 進む向き（1 / -1）
     * @param {number} flowStart - 合わせる位置（getFlowSpan() の座標）
     * @returns {number[]} 動かした範囲
     */
    function moveRectToFlowStart(rect, axisIndex, flowSign, flowStart) {
        return offsetRectOnAxis(rect, axisIndex, flowSign * (flowStart - getFlowSpan(rect, axisIndex, flowSign).start));
    }

    /**
     * 2つの区間が重なるか（接するだけなら false）
     * @param {{start: number, end: number}} spanA - 区間
     * @param {{start: number, end: number}} spanB - 区間
     * @returns {boolean} 重なるなら true
     */
    function spansOverlap(spanA, spanB) {
        return Math.min(spanA.end, spanB.end) - Math.max(spanA.start, spanB.start) > COORDINATE_TOLERANCE_PT;
    }

    /**
     * 2つの範囲が重なるか（接するだけなら false）
     * @param {number[]} rectA - 範囲
     * @param {number[]} rectB - 範囲
     * @returns {boolean} 重なるなら true
     */
    function rectsOverlap(rectA, rectB) {
        return spansOverlap(getFlowSpan(rectA, 0, 1), getFlowSpan(rectB, 0, 1)) &&
            spansOverlap(getFlowSpan(rectA, 1, 1), getFlowSpan(rectB, 1, 1));
    }

    /**
     * 範囲がカンバスに収まるか
     * @param {number[]} rect - 範囲
     * @param {number[]} canvasRect - カンバスの範囲
     * @returns {boolean} 収まるなら true
     */
    function isInsideCanvas(rect, canvasRect) {
        return rect[0] >= canvasRect[0] - COORDINATE_TOLERANCE_PT && rect[1] <= canvasRect[1] + COORDINATE_TOLERANCE_PT &&
            rect[2] <= canvasRect[2] + COORDINATE_TOLERANCE_PT && rect[3] >= canvasRect[3] - COORDINATE_TOLERANCE_PT;
    }

    // =========================================
    // 新規アートボードの配置 / Placing the new artboard
    // =========================================

    /**
     * 新規アートボードの挿入の計画
     * @typedef {Object} InsertPlan
     * @property {number[][]} existingRects - いまあるアートボードの範囲（動かす前）
     * @property {number} originalCount - いまあるアートボードの数
     * @property {number} addCount - 追加する数（1）
     * @property {number} insertIndex - 新規アートボードの番号
     * @property {number[]} referenceRect - 大きさの元にするアートボードの範囲
     * @property {number} spacingPt - アートボードの間隔（pt）
     * @property {Object} artboardGrid - analyzeArtboardGrid() の結果
     * @property {{existingRects: number[][], newRects: number[][]}} finalLayout - 追加したあとの範囲
     */

    /**
     * 並びの続きに新規アートボードを足す計画を立てる（ドキュメントは変更しない）
     * @param {number[][]} artboardRects - いまあるアートボードの範囲
     * @param {number[]} referenceRect - 大きさの元にするアートボードの範囲
     * @param {number[]} canvasRect - カンバスの範囲
     * @returns {InsertPlan|null} 計画。カンバスに入らなければ null
     */
    function planNextInLayout(artboardRects, referenceRect, canvasRect) {
        if (artboardRects.length >= MAX_ARTBOARD_COUNT) return null;
        var spacingPt = measureArtboardSpacing(artboardRects);
        var insertPlan = {
            existingRects: artboardRects,
            originalCount: artboardRects.length,
            addCount: 1,
            insertIndex: artboardRects.length,
            referenceRect: referenceRect,
            spacingPt: spacingPt,
            artboardGrid: analyzeArtboardGrid(artboardRects, spacingPt, canvasRect)
        };
        if (!insertPlan.artboardGrid.canInheritLayout) {
            insertPlan.finalLayout = { existingRects: artboardRects, newRects: placeNewRectsInLine(insertPlan, artboardRects) };
        } else if (insertPlan.artboardGrid.isEvenGrid) {
            insertPlan.finalLayout = planEvenGridLayout(insertPlan);
        } else {
            insertPlan.finalLayout = planMixedLayout(insertPlan);
        }

        return isLayoutInsideCanvas(insertPlan.finalLayout, canvasRect) ? insertPlan : null;
    }

    /**
     * 追加したあとのアートボードが、すべてカンバスに入るかを返す
     * カンバスの外に置くと Illustrator が落ちることがあるので、先に確かめる / check first: going off the canvas can crash Illustrator
     * @param {{existingRects: number[][], newRects: number[][]}} finalLayout - 追加したあとの範囲
     * @param {number[]} canvasRect - カンバスの範囲
     * @returns {boolean} すべて入るなら true
     */
    function isLayoutInsideCanvas(finalLayout, canvasRect) {
        var plannedRects = finalLayout.existingRects.concat(finalLayout.newRects);
        for (var i = 0; i < plannedRects.length; i++) {
            if (!isInsideCanvas(plannedRects[i], canvasRect)) return false;
        }
        return true;
    }

    /**
     * オブジェクトのあるアートボードの右か下に新規アートボードを入れる計画を立てる。場所がなければ、その先にあるものをずらす
     * @param {number[][]} artboardRects - いまあるアートボードの範囲
     * @param {number} sourceIndex - オブジェクトのあるアートボードの番号
     * @param {number} axisIndex - 0=右 / 1=下
     * @param {number[]} referenceRect - 大きさの元にするアートボードの範囲
     * @param {number[]} canvasRect - カンバスの範囲
     * @returns {InsertPlan|null} 計画。カンバスに入らなければ null
     */
    function planAdjacentArtboard(artboardRects, sourceIndex, axisIndex, referenceRect, canvasRect) {
        if (artboardRects.length >= MAX_ARTBOARD_COUNT) return null;
        var insertPlan = {
            existingRects: artboardRects,
            originalCount: artboardRects.length,
            addCount: 1,
            insertIndex: sourceIndex + 1,
            referenceRect: referenceRect,
            spacingPt: measureAdjacentSpacing(artboardRects, sourceIndex, axisIndex, getArtboardSizeOnAxis(referenceRect, axisIndex)),
            /* 右は x が増える向き、下は y が減る向き / right is +x, below is -y */
            artboardGrid: {
                primaryAxis: axisIndex,
                secondaryAxis: 1 - axisIndex,
                primarySign: (axisIndex === 0) ? 1 : -1,
                secondarySign: (axisIndex === 0) ? -1 : 1
            }
        };
        var shiftedRects = shiftRowAfterAnchor(insertPlan);
        insertPlan.finalLayout = { existingRects: shiftedRects, newRects: placeNewRectsInLine(insertPlan, shiftedRects) };
        return isLayoutInsideCanvas(insertPlan.finalLayout, canvasRect) ? insertPlan : null;
    }

    /**
     * 右か下に入れるときの間隔を求める。オブジェクトのあるアートボードの隣との間隔、なければ先頭のアートボードの隣との間隔、それもなければ並び全体の間隔
     * 新規アートボードが入るほど離れているものは、間隔ではなく空きとみなす（離れた位置に作らず、すぐ隣に置く）
     * @param {number[][]} artboardRects - いまあるアートボードの範囲
     * @param {number} sourceIndex - オブジェクトのあるアートボードの番号
     * @param {number} axisIndex - 0=左右 / 1=上下
     * @param {number} newLength - 新規アートボードの幅か高さ（pt）
     * @returns {number} 間隔（pt、0以上）
     */
    function measureAdjacentSpacing(artboardRects, sourceIndex, axisIndex, newLength) {
        var candidateGaps = [
            findNearestGap(artboardRects, sourceIndex, axisIndex),
            findNearestGap(artboardRects, 0, axisIndex),
            measureArtboardSpacing(artboardRects)
        ];
        for (var i = 0; i < candidateGaps.length; i++) {
            if (candidateGaps[i] !== null && candidateGaps[i] < newLength) return candidateGaps[i];
        }
        return NEW_ARTBOARD_GAP;
    }

    /**
     * アートボードと、左右（上下）の最も近いアートボードとの間隔を求める
     * @param {number[][]} artboardRects - いまあるアートボードの範囲
     * @param {number} artboardIndex - 調べるアートボードの番号
     * @param {number} axisIndex - 0=左右 / 1=上下
     * @returns {number|null} 間隔（pt、0以上）。隣がなければ null
     */
    function findNearestGap(artboardRects, artboardIndex, axisIndex) {
        var baseSpan = getFlowSpan(artboardRects[artboardIndex], axisIndex, 1);
        var baseBand = getFlowSpan(artboardRects[artboardIndex], 1 - axisIndex, 1);
        var nearestGap = null;
        for (var i = 0; i < artboardRects.length; i++) {
            if (i === artboardIndex || !spansOverlap(getFlowSpan(artboardRects[i], 1 - axisIndex, 1), baseBand)) continue;
            var neighborSpan = getFlowSpan(artboardRects[i], axisIndex, 1);
            var gap = Math.max(neighborSpan.start - baseSpan.end, baseSpan.start - neighborSpan.end);
            if (gap >= 0 && (nearestGap === null || gap < nearestGap)) nearestGap = gap;
        }
        return nearestGap;
    }

    /**
     * 最後に足す計画を立てる。並びの続きに入らなければ、すべてのアートボードの右か下に置く
     * @param {number[][]} artboardRects - いまあるアートボードの範囲
     * @param {number[]} referenceRect - 大きさの元にするアートボードの範囲
     * @param {number[]} canvasRect - カンバスの範囲
     * @returns {InsertPlan|null} 計画。カンバスに入らなければ null
     */
    function planLastArtboard(artboardRects, referenceRect, canvasRect) {
        var insertPlan = planNextInLayout(artboardRects, referenceRect, canvasRect);
        if (insertPlan) return insertPlan;
        var outerRect = findOuterArtboardRect(artboardRects, referenceRect, canvasRect);
        if (!outerRect) return null;
        return {
            existingRects: artboardRects,
            originalCount: artboardRects.length,
            insertIndex: artboardRects.length,
            finalLayout: { existingRects: artboardRects, newRects: [outerRect] }
        };
    }

    /**
     * いまの並びから、アートボードの間隔を求める（最初の2枚の間。1枚だけなら NEW_ARTBOARD_GAP）
     * @param {number[][]} artboardRects - いまあるアートボードの範囲
     * @returns {number} 間隔（pt、0以上）
     */
    function measureArtboardSpacing(artboardRects) {
        if (artboardRects.length < 2) return NEW_ARTBOARD_GAP;
        var axisIndex = detectLayoutAxisIndex(artboardRects[0], artboardRects[1]);
        var spanA = getFlowSpan(artboardRects[0], axisIndex, 1);
        var spanB = getFlowSpan(artboardRects[1], axisIndex, 1);
        return Math.max(0, Math.max(spanA.start, spanB.start) - Math.min(spanA.end, spanB.end));
    }

    /**
     * 等間隔のグリッドの配置。続きのセルに新規を置く
     * Even grid: put the new ones in the next cells
     * @param {object} insertPlan - 挿入の計画
     * @returns {{existingRects: number[][], newRects: number[][]}} 最終位置
     */
    function planEvenGridLayout(insertPlan) {
        /**
         * 範囲を、グリッドのセルの位置へ動かした写しを返す
         * @param {number[]} rect - 範囲
         * @param {number} gridIndex - グリッド上の通し番号
         * @returns {number[]} 動かした範囲
         */
        function moveRectToCell(rect, gridIndex) {
            var cellPosition = getGridCellPosition(insertPlan.artboardGrid, gridIndex);
            return offsetRectOnAxis(offsetRectOnAxis(rect, 0, cellPosition[0] - rect[0]), 1, cellPosition[1] - rect[1]);
        }

        var newRects = [];
        for (var j = 0; j < insertPlan.addCount; j++) {
            newRects.push(moveRectToCell(insertPlan.referenceRect, insertPlan.insertIndex + j));
        }
        return { existingRects: insertPlan.existingRects, newRects: newRects };
    }

    /**
     * 基準の範囲の次に、間隔をあけて置く。すでにアートボードがあるときは、空いている位置まで進める
     * Place a rect after the anchor with the spacing, moving on until the spot is free
     * @param {object} insertPlan - 挿入の計画
     * @param {number[]} anchorRect - 直前のアートボードの範囲
     * @param {number[][]} occupiedRects - すでに使われている範囲
     * @returns {number[]} 新規アートボードの範囲
     */
    function placeRectAfter(insertPlan, anchorRect, occupiedRects) {
        var artboardGrid = insertPlan.artboardGrid;
        var anchorEnd = getFlowSpan(anchorRect, artboardGrid.primaryAxis, artboardGrid.primarySign).end;
        var alignedRect = offsetRectOnAxis(insertPlan.referenceRect, artboardGrid.secondaryAxis,
            anchorRect[artboardGrid.secondaryAxis] - insertPlan.referenceRect[artboardGrid.secondaryAxis]);
        return advanceRectToFreeSpot(insertPlan,
            moveRectToFlowStart(alignedRect, artboardGrid.primaryAxis, artboardGrid.primarySign, anchorEnd + insertPlan.spacingPt),
            occupiedRects);
    }

    /**
     * ほかの範囲と重なるあいだ、重なった相手の次へ進める
     * @param {object} insertPlan - 挿入の計画
     * @param {number[]} rect - 置きたい範囲
     * @param {number[][]} occupiedRects - すでに使われている範囲
     * @returns {number[]} 重ならない範囲
     */
    function advanceRectToFreeSpot(insertPlan, rect, occupiedRects) {
        var artboardGrid = insertPlan.artboardGrid;
        var freeRect = rect;
        var hasMoved = true;
        while (hasMoved) {
            hasMoved = false;
            for (var i = 0; i < occupiedRects.length; i++) {
                if (!rectsOverlap(freeRect, occupiedRects[i])) continue;
                var blockerEnd = getFlowSpan(occupiedRects[i], artboardGrid.primaryAxis, artboardGrid.primarySign).end;
                freeRect = moveRectToFlowStart(freeRect, artboardGrid.primaryAxis, artboardGrid.primarySign, blockerEnd + insertPlan.spacingPt);
                hasMoved = true;
            }
        }
        return freeRect;
    }

    /**
     * 挿入位置の直前から、指定方向へ新規を順に並べる
     * @param {object} insertPlan - 挿入の計画
     * @param {number[][]} existingRects - 既存のアートボードの最終位置
     * @returns {number[][]} 新規アートボードの範囲
     */
    function placeNewRectsInLine(insertPlan, existingRects) {
        var occupiedRects = existingRects.slice(0);
        var newRects = [];
        var previousRect = existingRects[insertPlan.insertIndex - 1];
        for (var i = 0; i < insertPlan.addCount; i++) {
            previousRect = placeRectAfter(insertPlan, previousRect, occupiedRects);
            newRects.push(previousRect);
            occupiedRects.push(previousRect);
        }
        return newRects;
    }

    /**
     * サイズや間隔が混在する並びの配置。実際のサイズから、並びの続きに置く
     * Mixed sizes or gaps: continue the layout from the real sizes
     * @param {object} insertPlan - 挿入の計画
     * @returns {{existingRects: number[][], newRects: number[][]}} 最終位置
     */
    function planMixedLayout(insertPlan) {
        /* 複数行なら、1行目の枚数に達したところで折り返す / Wrap at the first row's count when there are several rows */
        var artboardGrid = insertPlan.artboardGrid;
        var artboardRows = groupRectsIntoRows(insertPlan, insertPlan.existingRects);
        var canWrap = (artboardRows.length > 1);
        var lastRow = artboardRows[artboardRows.length - 1];
        var rowLength = lastRow.rects.length;
        var rowEnd = lastRow.secondarySpan.end;
        var rowGap = canWrap ? Math.max(0, lastRow.secondarySpan.start - artboardRows[artboardRows.length - 2].secondarySpan.end) : 0;
        var firstRowStart = getFlowSpan(insertPlan.existingRects[0], artboardGrid.primaryAxis, artboardGrid.primarySign).start;
        var occupiedRects = insertPlan.existingRects.slice(0);
        var previousRect = occupiedRects[occupiedRects.length - 1];
        var newRects = [];
        for (var i = 0; i < insertPlan.addCount; i++) {
            if (canWrap && rowLength >= artboardRows[0].rects.length) {
                var rowHeadRect = moveRectToFlowStart(insertPlan.referenceRect, artboardGrid.secondaryAxis, artboardGrid.secondarySign, rowEnd + rowGap);
                rowHeadRect = moveRectToFlowStart(rowHeadRect, artboardGrid.primaryAxis, artboardGrid.primarySign, firstRowStart);
                previousRect = advanceRectToFreeSpot(insertPlan, rowHeadRect, occupiedRects);
                rowLength = 0;
            } else {
                previousRect = placeRectAfter(insertPlan, previousRect, occupiedRects);
            }
            rowLength++;
            rowEnd = Math.max(rowEnd, getFlowSpan(previousRect, artboardGrid.secondaryAxis, artboardGrid.secondarySign).end);
            newRects.push(previousRect);
            occupiedRects.push(previousRect);
        }
        return { existingRects: insertPlan.existingRects.slice(0), newRects: newRects };
    }

    /**
     * 挿入位置の直前より先にある同じ行のアートボードを、新規が入る分だけまとめてずらす
     * Shift the artboards further along the anchor's row, together, to make room for the new ones
     * @param {object} insertPlan - 挿入の計画
     * @returns {number[][]} 既存のアートボードの最終位置
     */
    function shiftRowAfterAnchor(insertPlan) {
        var primaryAxis = insertPlan.artboardGrid.primaryAxis;
        var primarySign = insertPlan.artboardGrid.primarySign;
        var secondaryAxis = insertPlan.artboardGrid.secondaryAxis;
        var shiftedRects = insertPlan.existingRects.slice(0);
        var anchorRect = shiftedRects[insertPlan.insertIndex - 1];
        var anchorSpan = getFlowSpan(anchorRect, primaryAxis, primarySign);
        /* 新規のほうが幅・高さが大きいこともあるので、帯は新規が占める範囲まで広げる / the new artboard may be larger than the anchor, so the band covers it too */
        var rowBand = getFlowSpan(anchorRect, secondaryAxis, 1);
        var newBand = getFlowSpan(offsetRectOnAxis(insertPlan.referenceRect, secondaryAxis,
            anchorRect[secondaryAxis] - insertPlan.referenceRect[secondaryAxis]), secondaryAxis, 1);
        rowBand = { start: Math.min(rowBand.start, newBand.start), end: Math.max(rowBand.end, newBand.end) };
        var isInRow = [];
        var nextStart = Infinity;

        /* 帯に掛かるものを加えるたびに帯が広がるので、増えなくなるまで調べる（動かしたものが残りに重ならないようにする）
           The band grows with each member, so repeat until nothing is added; moved ones then never hit the rest */
        var hasGrown = true;
        while (hasGrown) {
            hasGrown = false;
            for (var i = 0; i < shiftedRects.length; i++) {
                if (isInRow[i]) continue;
                var candidateSpan = getFlowSpan(shiftedRects[i], primaryAxis, primarySign);
                var candidateBand = getFlowSpan(shiftedRects[i], secondaryAxis, 1);
                if (candidateSpan.start <= anchorSpan.start + COORDINATE_TOLERANCE_PT || !spansOverlap(candidateBand, rowBand)) continue;
                isInRow[i] = true;
                hasGrown = true;
                nextStart = Math.min(nextStart, candidateSpan.start);
                rowBand = { start: Math.min(rowBand.start, candidateBand.start), end: Math.max(rowBand.end, candidateBand.end) };
            }
        }

        var newLength = getArtboardSizeOnAxis(insertPlan.referenceRect, primaryAxis) + insertPlan.spacingPt;
        var shiftDistance = anchorSpan.end + insertPlan.spacingPt + insertPlan.addCount * newLength - nextStart;
        if (shiftDistance <= 0) return shiftedRects; /* すでに入る広さがある・後続がない / enough room already, or nothing follows */
        for (var j = 0; j < shiftedRects.length; j++) {
            if (isInRow[j]) shiftedRects[j] = offsetRectOnAxis(shiftedRects[j], primaryAxis, primarySign * shiftDistance);
        }
        return shiftedRects;
    }

    /**
     * 番号順に見て、アートボードを行に分ける。副軸方向で行の帯に掛かり、直前より先にあるものを同じ行とみなす
     * Split the rects, in index order, into rows
     * @param {object} insertPlan - 挿入の計画
     * @param {number[][]} rects - アートボードの範囲
     * @returns {Array<{rects: number[][], indexes: number[], secondarySpan: {start: number, end: number}}>} 行
     */
    function groupRectsIntoRows(insertPlan, rects) {
        var artboardGrid = insertPlan.artboardGrid;
        var artboardRows = [];
        var currentRow = null;
        var previousStart = 0;
        for (var i = 0; i < rects.length; i++) {
            var primaryStart = getFlowSpan(rects[i], artboardGrid.primaryAxis, artboardGrid.primarySign).start;
            var secondarySpan = getFlowSpan(rects[i], artboardGrid.secondaryAxis, artboardGrid.secondarySign);
            if (currentRow && primaryStart > previousStart + COORDINATE_TOLERANCE_PT && spansOverlap(secondarySpan, currentRow.secondarySpan)) {
                currentRow.secondarySpan = {
                    start: Math.min(currentRow.secondarySpan.start, secondarySpan.start),
                    end: Math.max(currentRow.secondarySpan.end, secondarySpan.end)
                };
            } else {
                currentRow = { rects: [], indexes: [], secondarySpan: secondarySpan };
                artboardRows.push(currentRow);
            }
            currentRow.rects.push(rects[i]);
            currentRow.indexes.push(i);
            previousStart = primaryStart;
        }
        return artboardRows;
    }

    // =========================================
    // 新規アートボードの追加 / Adding the new artboard
    // =========================================

    /**
     * 計画に合わせてアートボードをアートワークごとずらし、新規アートボードを追加して番号を並べ替える
     * @param {Document} doc - 対象ドキュメント
     * @param {InsertPlan} insertPlan - planNextInLayout() / planAdjacentArtboard() の結果
     * @returns {void}
     */
    function insertNewArtboard(doc, insertPlan) {
        moveExistingArtboards(doc, insertPlan);
        var artboards = doc.artboards;
        var addedArtboard = artboards.add(insertPlan.finalLayout.newRects[0]);
        var addedState = { artboardRect: insertPlan.finalLayout.newRects[0], name: addedArtboard.name };
        if (insertPlan.insertIndex >= insertPlan.originalCount) return;
        /* 追加は必ず最後になるので、後ろから範囲と名前を1つずつ送る / new artboards go last, so pass the rects and names back one by one */
        for (var i = insertPlan.originalCount - 1; i >= insertPlan.insertIndex; i--) copyRectAndName(artboards[i], artboards[i + 1]);
        copyRectAndName(addedState, artboards[insertPlan.insertIndex]);
    }

    /**
     * いまあるアートボードを計画の位置へ、載っているアートワークと一緒に動かす
     * @param {Document} doc - 対象ドキュメント
     * @param {InsertPlan} insertPlan - planNextInLayout() / planAdjacentArtboard() の結果
     * @returns {void}
     */
    function moveExistingArtboards(doc, insertPlan) {
        var itemsByArtboard = null;
        for (var i = 0; i < insertPlan.originalCount; i++) {
            var finalRect = insertPlan.finalLayout.existingRects[i];
            var dx = finalRect[0] - insertPlan.existingRects[i][0];
            var dy = finalRect[1] - insertPlan.existingRects[i][1];
            if (isSameCoordinate(dx, 0) && isSameCoordinate(dy, 0)) continue;
            /* どこに載っているかは、動かす前の位置でまとめて調べる / find where everything sits before moving anything */
            if (!itemsByArtboard) itemsByArtboard = groupItemsByArtboard(doc, insertPlan.existingRects);
            for (var j = 0; j < itemsByArtboard[i].length; j++) translateLockedItem(itemsByArtboard[i][j], dx, dy);
            doc.artboards[i].artboardRect = finalRect;
        }
    }

    /**
     * ロック・非表示のものも含めて、オブジェクトを動かす（パターンやグラデーションも一緒に）
     * @param {PageItem} item - 動かすオブジェクト
     * @param {number} dx - 横の移動量（pt）
     * @param {number} dy - 縦の移動量（pt）
     * @returns {void}
     */
    function translateLockedItem(item, dx, dy) {
        runWithItemUnlocked(item, function () { item.translate(dx, dy, true, true, true, true); });
    }

    /**
     * 枠と名前を写す / Copy the rect and name
     * @param {Artboard|object} sourceState - 写し元（Artboard でも、退避した { artboardRect, name } でもよい）
     * @param {Artboard} targetArtboard - 写し先のアートボード
     * @returns {void}
     */
    function copyRectAndName(sourceState, targetArtboard) {
        targetArtboard.artboardRect = sourceState.artboardRect;
        targetArtboard.name = sourceState.name;
    }

    /**
     * 最上位のアイテムを、中心が載っているアートボードごとに分ける。
     * 中心が境界線上にあるとき（間隔0の見開きなど）に2回動かさないよう、番号の小さい1枚だけに入れる
     * Group top-level items by the artboard their center is on. An item centered on a shared edge
     * goes to the lower-numbered artboard only, so it is never moved twice
     * @param {Document} doc - 対象ドキュメント
     * @param {number[][]} artboardRects - アートボードの範囲
     * @returns {PageItem[][]} アートボードの番号 → アイテム
     */
    function groupItemsByArtboard(doc, artboardRects) {
        var itemsByArtboard = [];
        for (var i = 0; i < artboardRects.length; i++) itemsByArtboard.push([]);
        var pageItems = doc.pageItems;
        for (var j = 0; j < pageItems.length; j++) {
            var pageItem = pageItems[j];
            if (pageItem.parent.typename !== 'Layer') continue;
            var itemBounds = pageItem.geometricBounds;
            for (var k = 0; k < artboardRects.length; k++) {
                if (!isCenterOnArtboard(itemBounds, artboardRects[k])) continue;
                itemsByArtboard[k].push(pageItem);
                break;
            }
        }
        return itemsByArtboard;
    }

    /**
     * 範囲の中心がアートボードの上（境界線を含む）にあるかを返す
     * @param {number[]} itemBounds - アイテムの範囲 [左, 上, 右, 下]
     * @param {number[]} artboardRect - アートボードの範囲
     * @returns {boolean} 載っていれば true
     */
    function isCenterOnArtboard(itemBounds, artboardRect) {
        var centerX = (itemBounds[0] + itemBounds[2]) / 2;
        var centerY = (itemBounds[1] + itemBounds[3]) / 2;
        return centerX >= artboardRect[0] && centerX <= artboardRect[2] &&
            centerY <= artboardRect[1] && centerY >= artboardRect[3];
    }

    /**
     * ロック／非表示のアイテムは translate() や duplicate() が例外になる。
     * 途中で例外になると、そこまで動かしたアートボードだけが残って崩れるため、
     * 対象アイテムと祖先レイヤーのロック／表示状態を一時解除して action を実行し、終わったら元へ戻す。
     * translate() and duplicate() throw on locked/hidden items. An exception partway through
     * would leave the already-moved artboards in a broken state, so temporarily clear the
     * lock/visibility of the item and its ancestor layers, run the action, then restore them.
     * @param {PageItem} pageItem - 対象のアイテム
     * @param {Function} action - ロック・非表示を解除した状態で実行する処理
     * @returns {void}
     */
    function runWithItemUnlocked(pageItem, action) {
        var savedStates = [];

        /**
         * 値が違うときだけ元の値を控えてから書き換える / Record and overwrite only when the value differs
         * @param {object} targetObject - 書き換えるアイテムまたはレイヤー
         * @param {string} propertyName - プロパティ名
         * @param {boolean} temporaryValue - 一時的に設定する値
         * @returns {void}
         */
        function overrideState(targetObject, propertyName, temporaryValue) {
            if (targetObject[propertyName] === temporaryValue) return;
            savedStates.push({ targetObject: targetObject, propertyName: propertyName, originalValue: targetObject[propertyName] });
            targetObject[propertyName] = temporaryValue;
        }

        for (var ancestorLayer = pageItem.parent; ancestorLayer && ancestorLayer.typename === 'Layer'; ancestorLayer = ancestorLayer.parent) {
            overrideState(ancestorLayer, 'locked', false);
            overrideState(ancestorLayer, 'visible', true);
        }
        overrideState(pageItem, 'locked', false);
        overrideState(pageItem, 'hidden', false);

        try {
            action();
        } finally {
            // 書き換えと逆順に戻す / Restore in reverse order
            for (var i = savedStates.length - 1; i >= 0; i--) {
                savedStates[i].targetObject[savedStates[i].propertyName] = savedStates[i].originalValue;
            }
        }
    }

    // =========================================
    // 複製と移動 / Duplicate and move
    // =========================================

    /**
     * オブジェクトを複製、または移動し、結果を選択する
     * @param {Document} doc - 対象ドキュメント
     * @param {TransferEntry[]} transferEntries - 送り先の一覧
     * @param {TransferSettings} transferSettings - ダイアログの設定
     * @returns {void}
     */
    function applyTransfer(doc, transferEntries, transferSettings) {
        var isDuplicate = (transferSettings.transferMode === "duplicate");
        var transferredItems = [];
        for (var i = 0; i < transferEntries.length; i++) {
            var entry = transferEntries[i];
            var targetItem = isDuplicate ? entry.item.duplicate() : entry.item;
            /* パターンやグラデーションも一緒に動かす / move pattern and gradient fills along with the object */
            targetItem.translate(entry.dx, entry.dy, true, true, true, true);
            transferredItems.push(targetItem);
        }
        /* 続けて実行すると、さらに次（前）のアートボードへ進む / running again continues to the following (or preceding) artboard */
        if (!isMultipleDestination(transferSettings)) doc.artboards.setActiveArtboardIndex(transferEntries[0].targetIndex);
        doc.selection = transferredItems;
    }

    // =========================================
    // カンバスの範囲 / Canvas bounds
    // =========================================

    var MAX_CANVAS_SIZE = 16383;   /* カンバスの一辺（pt）/ canvas side length */

    /**
     * カンバスの範囲を測る（作った直後のテキストはカンバスの左上にあるので、一時レイヤーに作って位置を読む）
     * @param {Document} doc - 対象ドキュメント
     * @returns {number[]} カンバスの範囲 [左, 上, 右, 下]
     */
    function measureCanvasRect(doc) {
        var savedActiveLayer = doc.activeLayer;
        var tempLayer = doc.layers.add();
        try {
            var probeMatrix = tempLayer.textFrames.add().matrix;
            var canvasLeft = probeMatrix.mValueTX;
            var canvasTop = probeMatrix.mValueTY;
        } finally {
            tempLayer.remove();
            doc.activeLayer = savedActiveLayer;
        }
        return [canvasLeft, canvasTop, canvasLeft + MAX_CANVAS_SIZE, canvasTop - MAX_CANVAS_SIZE];
    }

    // =========================================
    // アートボードの配置図 / Artboard map
    // =========================================

    /**
     * 配置図の縮尺と位置を求める（すべてのアートボードが中央に収まるように）
     * @param {number[][]} mapRects - 描くアートボードの範囲（pt）
     * @param {number} canvasWidth - 描画域の幅（px）
     * @param {number} canvasHeight - 描画域の高さ（px）
     * @returns {function(number[]): number[]} pt の範囲 [左, 上, 右, 下] を px の [左, 上, 幅, 高さ] に直す関数
     */
    function createMapTransform(mapRects, canvasWidth, canvasHeight) {
        var bounds = mapRects[0].slice(0);
        for (var i = 1; i < mapRects.length; i++) {
            bounds[0] = Math.min(bounds[0], mapRects[i][0]);
            bounds[1] = Math.max(bounds[1], mapRects[i][1]);
            bounds[2] = Math.max(bounds[2], mapRects[i][2]);
            bounds[3] = Math.min(bounds[3], mapRects[i][3]);
        }
        var boundsWidth = bounds[2] - bounds[0];
        var boundsHeight = bounds[1] - bounds[3];
        var scale = Math.min((canvasWidth - MAP_INSET * 2) / boundsWidth, (canvasHeight - MAP_INSET * 2) / boundsHeight);
        var originX = (canvasWidth - boundsWidth * scale) / 2;
        var originY = (canvasHeight - boundsHeight * scale) / 2;
        return function (rect) {
            var left = Math.round(originX + (rect[0] - bounds[0]) * scale);
            var top = Math.round(originY + (bounds[1] - rect[1]) * scale);
            return [
                left,
                top,
                Math.max(1, Math.round(originX + (rect[2] - bounds[0]) * scale) - left),
                Math.max(1, Math.round(originY + (bounds[1] - rect[3]) * scale) - top)
            ];
        };
    }

    /**
     * アートボードの配置図を描く。送り先のアートボードは赤枠で囲み、これから作るアートボードはグレーで塗る
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {number} canvasWidth - 幅（px）
     * @param {number} canvasHeight - 高さ（px）
     * @param {{artboardRects: number[][], itemBounds: number[][], targetIndexes: Object, newIndex: number}} mapData - アートボードの範囲、対象のオブジェクトの境界、送り先の番号（キー）、新規アートボードの番号（なければ -1）
     * @returns {void}
     */
    function drawArtboardMap(canvasGraphics, canvasWidth, canvasHeight, mapData) {
        var toMapRect = createMapTransform(mapData.artboardRects, canvasWidth, canvasHeight);
        var mapRect;
        var i;
        fillThumbnailRect(canvasGraphics, 0, 0, canvasWidth, canvasHeight, MAP_COLORS.backdrop);
        for (i = 0; i < mapData.artboardRects.length; i++) {
            mapRect = toMapRect(mapData.artboardRects[i]);
            fillThumbnailRect(canvasGraphics, mapRect[0], mapRect[1], mapRect[2], mapRect[3],
                i === mapData.newIndex ? MAP_COLORS.newArtboard : MAP_COLORS.artboard);
        }
        var drawnItemCount = Math.min(mapData.itemBounds.length, MAP_MAX_ITEMS);
        for (i = 0; i < drawnItemCount; i++) {
            mapRect = toMapRect(mapData.itemBounds[i]);
            /* アートボードの外にあるオブジェクトが、配置図からはみ出さないように切り詰める / clip objects that reach beyond the map */
            var clippedLeft = Math.max(0, mapRect[0]);
            var clippedTop = Math.max(0, mapRect[1]);
            var clippedWidth = Math.min(canvasWidth, mapRect[0] + mapRect[2]) - clippedLeft;
            var clippedHeight = Math.min(canvasHeight, mapRect[1] + mapRect[3]) - clippedTop;
            if (clippedWidth <= 0 || clippedHeight <= 0) continue;
            fillThumbnailRect(canvasGraphics, clippedLeft, clippedTop, clippedWidth, clippedHeight, MAP_COLORS.object);
        }
        var numberFont = getThumbnailFont(canvasGraphics, MAP_NUMBER_SIZE);
        var numberPen = canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, MAP_COLORS.number, 1);
        for (i = 0; i < mapData.artboardRects.length; i++) {
            mapRect = toMapRect(mapData.artboardRects[i]);
            strokeThumbnailRect(canvasGraphics, mapRect[0], mapRect[1], mapRect[2], mapRect[3], MAP_COLORS.outline);
            /* 番号が収まらない小さなアートボードには書かない / skip the number when the artboard is too small for it */
            var numberText = String(i + 1);
            var numberSize = measureThumbnailText(canvasGraphics, numberText, numberFont);
            if (numberSize[0] + 4 > mapRect[2] || numberSize[1] + 2 > mapRect[3]) continue;
            canvasGraphics.drawString(numberText, numberPen,
                mapRect[0] + (mapRect[2] - numberSize[0]) / 2, mapRect[1] + (mapRect[3] - numberSize[1]) / 2, numberFont);
        }
        /* 隣のアートボードに隠れないよう、赤枠は最後に描く / red frames go last so that neighbors cannot cover them */
        for (i = 0; i < mapData.artboardRects.length; i++) {
            if (!mapData.targetIndexes[i]) continue;
            mapRect = toMapRect(mapData.artboardRects[i]);
            for (var j = 0; j < TARGET_FRAME_WIDTH; j++) {
                strokeThumbnailRect(canvasGraphics, mapRect[0] - j, mapRect[1] - j, mapRect[2] + j * 2, mapRect[3] + j * 2, MAP_COLORS.target);
            }
        }
    }

    /**
     * 配置図のクリックした位置にあるアートボードの番号を返す（重なっているときは、上に描いたもの）
     * @param {number} clickX - 配置図の左からの位置（px）
     * @param {number} clickY - 配置図の上からの位置（px）
     * @param {number[]} canvasSize - 配置図の [幅, 高さ]（px）
     * @param {number[][]} artboardRects - 配置図に描いているアートボードの範囲
     * @returns {number} 番号。アートボードの外なら -1
     */
    function findClickedArtboard(clickX, clickY, canvasSize, artboardRects) {
        var toMapRect = createMapTransform(artboardRects, canvasSize[0], canvasSize[1]);
        for (var i = artboardRects.length - 1; i >= 0; i--) {
            var mapRect = toMapRect(artboardRects[i]);
            if (clickX >= mapRect[0] && clickX <= mapRect[0] + mapRect[2] && clickY >= mapRect[1] && clickY <= mapRect[1] + mapRect[3]) return i;
        }
        return -1;
    }

    /**
     * 配置図のクリックから、指定するアートボードの番号を決める。shift を押していれば、今の送り先に足すか外す
     * @param {TransferContext} context - 選択とアートボードの情報
     * @param {TransferSettings} transferSettings - ダイアログの今の設定
     * @param {number} clickedIndex - クリックしたアートボードの番号
     * @param {boolean} isToggle - shift を押しているなら true
     * @returns {number[]|null} 番号の一覧。送り先にできないアートボードや、送り先がなくなるときは null
     */
    function pickSpecifiedIndexes(context, transferSettings, clickedIndex, isToggle) {
        /* すべてのオブジェクトがすでにそこにあるアートボードには送れない / nothing can be sent to the artboard that already holds every object */
        var canReceive = false;
        for (var i = 0; i < context.sourceIndexes.length; i++) {
            if (context.sourceIndexes[i] !== clickedIndex) canReceive = true;
        }
        if (!canReceive || clickedIndex < 0 || clickedIndex >= context.artboardRects.length) return null;
        /* 新規アートボードに送る設定から切り替えるときは、足す相手がない / nothing to add to when switching from a new artboard */
        if (!isToggle || context.insertPlans[transferSettings.destination]) return [clickedIndex];

        var currentTargets = buildMapData(context, transferSettings).targetIndexes;
        var pickedIndexes = [];
        for (var j = 0; j < context.artboardRects.length; j++) {
            var isTarget = !!currentTargets[j];
            if (j === clickedIndex) isTarget = !isTarget;
            if (isTarget) pickedIndexes.push(j);
        }
        return pickedIndexes.length > 0 ? pickedIndexes : null;
    }

    /**
     * 今の設定で、配置図に描くものをまとめる
     * @param {TransferContext} context - 選択とアートボードの情報
     * @param {TransferSettings} transferSettings - ダイアログの設定
     * @returns {{artboardRects: number[][], itemBounds: number[][], targetIndexes: Object, newIndex: number}} 配置図のデータ
     */
    function buildMapData(context, transferSettings) {
        var artboardView = buildArtboardView(context, transferSettings.destination);
        var targetIndexes = {};
        for (var i = 0; i < artboardView.sourceIndexes.length; i++) {
            var itemTargets = getTargetIndexes(artboardView.sourceIndexes[i], transferSettings, artboardView);
            for (var j = 0; j < itemTargets.length; j++) targetIndexes[itemTargets[j]] = true;
        }
        return {
            artboardRects: artboardView.artboardRects,
            itemBounds: artboardView.itemBounds,
            targetIndexes: targetIndexes,
            newIndex: artboardView.newIndex
        };
    }

    // =========================================
    // カンバスの赤枠 / Red frames on the canvas
    // =========================================

    /**
     * 赤枠の色を作る（ドキュメントのカラーモードに合わせる）
     * @param {Document} doc - 対象ドキュメント
     * @returns {RGBColor|CMYKColor} 線の色
     */
    function createCanvasFrameColor(doc) {
        var frameColor;
        if (doc.documentColorSpace === DocumentColorSpace.CMYK) {
            frameColor = new CMYKColor();
            frameColor.cyan = CANVAS_FRAME.cmyk[0];
            frameColor.magenta = CANVAS_FRAME.cmyk[1];
            frameColor.yellow = CANVAS_FRAME.cmyk[2];
            frameColor.black = CANVAS_FRAME.cmyk[3];
        } else {
            frameColor = new RGBColor();
            frameColor.red = CANVAS_FRAME.rgb[0];
            frameColor.green = CANVAS_FRAME.rgb[1];
            frameColor.blue = CANVAS_FRAME.rgb[2];
        }
        return frameColor;
    }

    /**
     * 送り先のアートボードを囲む赤枠を用意する（最上位の一時レイヤーに描き、消すときはレイヤーごと消す）
     * @param {Document} doc - 対象ドキュメント
     * @returns {{show: function(Object): void, remove: function(): void, close: function(): void}} 赤枠の操作。show には buildMapData() の結果を渡す。ダイアログを閉じたら close を呼ぶ
     */
    function createCanvasFrames(doc) {
        var savedActiveLayer = doc.activeLayer;
        var savedSelection = doc.selection;
        var frameColor = createCanvasFrameColor(doc);
        var frameLayer = null;
        var undoStepCount = 0;  /* 枠の表示・消去で増えた取り消しの段数 / undo steps added by the frames */

        /* 1回の表示・消去を、取り消しの1段として確定する / commit one change as one undo step */
        function commitStep() {
            app.redraw();
            undoStepCount++;
        }

        /* 枠を描き直す / redraw the frames */
        function show(mapData) {
            /* 実行前の未確定の変更を、枠の段に混ぜない / keep earlier pending changes out of the frame steps */
            if (undoStepCount === 0) app.redraw();
            if (!frameLayer) {
                frameLayer = doc.layers.add();
                frameLayer.name = CANVAS_FRAME.layerName;
                frameLayer.zOrder(ZOrderMethod.BRINGTOFRONT);
            }
            for (var i = frameLayer.pathItems.length - 1; i >= 0; i--) frameLayer.pathItems[i].remove();
            for (var j = 0; j < mapData.artboardRects.length; j++) {
                if (!mapData.targetIndexes[j]) continue;
                var rect = mapData.artboardRects[j];
                var frame = frameLayer.pathItems.rectangle(rect[1], rect[0], rect[2] - rect[0], rect[1] - rect[3]);
                frame.filled = false;
                frame.stroked = true;
                frame.strokeColor = frameColor;
                frame.strokeWidth = CANVAS_FRAME.strokeWidth;
                frame.strokeDashes = [];
                frame.opacity = CANVAS_FRAME.opacity;
            }
            commitStep();
        }

        /* レイヤーごと消し、アクティブレイヤーと選択を戻す / remove the layer and restore the active layer and selection */
        function remove() {
            if (!frameLayer) return;
            frameLayer.remove();
            frameLayer = null;
            doc.activeLayer = savedActiveLayer;
            doc.selection = savedSelection;
            commitStep();
        }

        /* 枠の段をすべて取り消し、⌘Z で枠が戻らないようにする / undo every frame step so that Cmd+Z never brings the frames back */
        function close() {
            if (undoStepCount === 0) return;
            remove();
            for (; undoStepCount > 0; undoStepCount--) app.undo();
            doc.activeLayer = savedActiveLayer;
            doc.selection = savedSelection;
            app.redraw();
        }

        return { show: show, remove: remove, close: close };
    }

    // =========================================
    // ダイアログ / Dialog
    // =========================================

    /**
     * 説明付きのラジオボタンを追加する
     * @param {Panel|Group} parentContainer - 追加先
     * @param {string} labelKey - radio / tooltip 共通のキー名
     * @returns {RadioButton} 追加したラジオボタン
     */
    function addRadio(parentContainer, labelKey) {
        var addedRadio = parentContainer.add("radiobutton", undefined, getLabel("radio." + labelKey));
        addedRadio.helpTip = getLabel("tooltip." + labelKey);
        return addedRadio;
    }

    /**
     * 送り先の詳細のラジオボタンを、字下げして横に並べる行を追加する
     * @param {Panel} parentPanel - 追加先
     * @param {string[]} rowDestinations - 並べる送り先
     * @param {Object} destinationRadios - 送り先の名前 → ラジオボタンの表。ここに書き足す
     * @returns {void}
     */
    function addDestinationRow(parentPanel, rowDestinations, destinationRadios) {
        var radioRow = parentPanel.add("group");
        radioRow.orientation = "row";
        radioRow.alignment = ["left", "top"];
        radioRow.margins = [ARTBOARD_DROPDOWN_INDENT, 0, 0, 0];
        radioRow.spacing = DESTINATION_RADIO_SPACING;
        for (var i = 0; i < rowDestinations.length; i++) {
            destinationRadios[rowDestinations[i]] = addRadio(radioRow, rowDestinations[i]);
        }
    }

    /**
     * 送り先が、既存と新規のどちらに入るかを返す
     * @param {string} destination - 送り先
     * @returns {string} DESTINATION_GROUPS のキー
     */
    function findDestinationGroup(destination) {
        for (var groupKey in DESTINATION_GROUPS) {
            for (var i = 0; i < DESTINATION_GROUPS[groupKey].length; i++) {
                if (DESTINATION_GROUPS[groupKey][i] === destination) return groupKey;
            }
        }
        return "existingArtboard";
    }

    /**
     * 選べる送り先を調べる（次・前は、そちらに送れるオブジェクトが1つでもあれば選べる）
     * @param {number[]} sourceIndexes - オブジェクトごとの、いまあるアートボードの番号
     * @param {number} artboardCount - アートボードの数
     * @param {Object} insertPlans - 新規アートボードの計画（newLast / newRight / newBelow）。作れないものは null
     * @returns {Object} 送り先の名前をキーにした真偽値
     */
    function findAvailableDestinations(sourceIndexes, artboardCount, insertPlans) {
        var availability = {
            next: false,
            previous: false,
            specified: artboardCount > 1,
            all: artboardCount > 1,
            newLast: insertPlans.newLast !== null,
            newRight: insertPlans.newRight !== null,
            newBelow: insertPlans.newBelow !== null
        };
        for (var i = 0; i < sourceIndexes.length; i++) {
            if (sourceIndexes[i] < artboardCount - 1) availability.next = true;
            if (sourceIndexes[i] > 0) availability.previous = true;
        }
        return availability;
    }

    /**
     * 最初に選ぶ送り先を決める（前回の送り先。選べなければ、次・前・新規の順で選べるもの）
     * @param {string} savedDestination - 前回の送り先
     * @param {Object} availability - findAvailableDestinations() の結果
     * @returns {string} 送り先の名前
     */
    function pickInitialDestination(savedDestination, availability) {
        /* "new" は v1.3.1 まで、"newNext" は v1.5.2 までの名前 / names used up to v1.3.1 and v1.5.2 */
        var renamedDestinations = { "new": "newLast", "newNext": "newRight" };
        var candidates = [renamedDestinations[savedDestination] || savedDestination, "next", "previous", "newLast"];
        for (var i = 0; i < candidates.length; i++) {
            if (availability[candidates[i]]) return candidates[i];
        }
        return "specified";
    }

    /**
     * ダイアログを表示し、選んだ設定を返す
     * @param {Document} doc - 対象ドキュメント
     * @param {TransferContext|null} selectionContext - 選択したオブジェクトの情報。選択がなければ null
     * @param {function(): (TransferContext|null)} getArtboardContext - 現在のアートボードのすべてのオブジェクトの情報を返す関数。対象がなければ null
     * @returns {{context: TransferContext, transferSettings: TransferSettings}|null} 対象と設定。キャンセル時は null
     */
    function showDialog(doc, selectionContext, getArtboardContext) {
        /* 選択がなければ、現在のアートボードのすべてを対象にする / with nothing selected, send everything on the active artboard */
        var context = selectionContext || getArtboardContext();
        var settingsStore = createSettingsStore(SCRIPT_NAME, "persistent");
        var savedSettings = settingsStore.load(DEFAULT_SETTINGS);
        var initialDestination = pickInitialDestination(savedSettings.destination, context.availability);

        var dialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(dialog);

        /* 左に設定、右は全体を配置図にする / settings on the left, the map fills the right */
        var columnsGroup = dialog.add("group");
        columnsGroup.orientation = "row";
        columnsGroup.alignment = ["fill", "top"];
        columnsGroup.alignChildren = ["fill", "top"];
        columnsGroup.spacing = COLUMN_SPACING;
        var leftColumn = columnsGroup.add("group");
        leftColumn.orientation = "column";
        leftColumn.alignment = ["left", "top"];
        leftColumn.alignChildren = ["fill", "top"];
        leftColumn.spacing = WINDOW_SPACING;

        /* オブジェクトとアートボード基準は横に並べ、高さだけそろえる。幅は、基準を内容に合わせ、残りをオブジェクトに使う
           Side by side with equal heights only; the reference point keeps its own width and the objects panel takes the rest */
        var topRow = leftColumn.add("group");
        topRow.orientation = "row";
        topRow.alignChildren = ["left", "fill"];
        topRow.spacing = COLUMN_SPACING;

        /* オブジェクトパネル / Objects panel */
        var modePanel = topRow.add("panel", undefined, getLabel("panel.transferMode"));
        setupPanel(modePanel, 6);
        modePanel.alignment = ["fill", "fill"];
        var moveRadio = addRadio(modePanel, "move");
        var duplicateRadio = addRadio(modePanel, "duplicate");
        var wholeArtboardCheckbox = modePanel.add("checkbox", undefined, getLabel("checkbox.wholeArtboard"));
        wholeArtboardCheckbox.helpTip = getLabel("tooltip.wholeArtboard");
        wholeArtboardCheckbox.value = !selectionContext;
        wholeArtboardCheckbox.enabled = !!selectionContext;
        var chosenMode = savedSettings.transferMode; /* 選んだ処理。複数に送る間は複製に固定し、送り先が1つになったら戻す / the chosen action, restored once there is a single destination again */
        duplicateRadio.onClick = function () { chosenMode = "duplicate"; };
        moveRadio.onClick = function () { chosenMode = "move"; };

        /* 送り先パネル / Destination panel */
        var destinationPanel = leftColumn.add("panel", undefined, getLabel("panel.destination"));
        setupPanel(destinationPanel, 6);

        /* 既存か新規かを選び、その下で詳細を選ぶ。選んでいないほうの詳細はディム表示にする
           Pick existing or new first, then the detail below it; the details of the other group are dimmed */
        var destinationRadios = {};
        var groupRadios = {};
        groupRadios.existingArtboard = addRadio(destinationPanel, "existingArtboard");
        addDestinationRow(destinationPanel, ["next", "previous", "all"], destinationRadios);
        addDestinationRow(destinationPanel, ["specified"], destinationRadios);
        var artboardDropdown = addArtboardDropdown(destinationPanel, doc, context.sourceIndexes[0]);
        groupRadios.newArtboard = addRadio(destinationPanel, "newArtboard");
        addDestinationRow(destinationPanel, DESTINATION_GROUPS.newArtboard, destinationRadios);
        selectDestination(initialDestination);

        /* カンバスの赤枠 / Red frames on the canvas */
        var canvasFrames = createCanvasFrames(doc);
        var canvasFrameCheckbox = leftColumn.add("checkbox", undefined, getLabel("checkbox.canvasFrame"));
        canvasFrameCheckbox.helpTip = getLabel("tooltip.canvasFrame");
        canvasFrameCheckbox.value = savedSettings.showsCanvasFrame;
        canvasFrameCheckbox.onClick = updateCanvasFrames;

        var specifiedIndexes = [artboardDropdown.selection.index]; /* 指定したアートボード。複数のとき、一覧は未選択にする / chosen artboards; the list shows nothing when there are several */

        /* アートボードの配置図 / Artboard map */
        var mapCanvas = addThumbnailCanvas(columnsGroup, MAP_SIZE, function (canvasGraphics, canvasWidth, canvasHeight) {
            drawArtboardMap(canvasGraphics, canvasWidth, canvasHeight, buildMapData(context, readSettings()));
        }, true);
        mapCanvas.maximumSize = [10000, 10000];
        mapCanvas.alignment = ["fill", "fill"];
        mapCanvas.helpTip = getLabel("tooltip.map");

        /* アートボード基準パネル / Reference point panel */
        var anchorPanel = topRow.add("panel", undefined, getLabel("panel.anchor"));
        setupPanel(anchorPanel);
        anchorPanel.alignment = ["right", "fill"];
        anchorPanel.minimumSize.width = ANCHOR_PANEL_WIDTH[uiLang] || ANCHOR_PANEL_WIDTH.en;
        var anchorWidget = addAnchorWidget(anchorPanel, savedSettings.anchorName);
        anchorWidget.alignment = ["center", "top"];
        anchorWidget.helpTip = getLabel("tooltip.anchor");

        /**
         * 送り先に合わせて、一覧と［移動］の有効・無効を切り替える（1つのオブジェクトを複数のアートボードへは移動できない）
         * @returns {void}
         */
        function syncControls() {
            for (var groupKey in groupRadios) syncDestinationGroup(groupKey);
            artboardDropdown.enabled = groupRadios.existingArtboard.value && destinationRadios.specified.value;
            var isMultiple = isMultipleDestination(readSettings());
            moveRadio.enabled = !isMultiple;
            moveRadio.value = !isMultiple && chosenMode === "move";
            duplicateRadio.value = !moveRadio.value;
        }

        /**
         * 既存・新規の一方について、詳細の有効・無効を切り替える。選んでいた詳細に送れなければ、送れる最初のものに替える
         * @param {string} groupKey - DESTINATION_GROUPS のキー
         * @returns {void}
         */
        function syncDestinationGroup(groupKey) {
            var groupDestinations = DESTINATION_GROUPS[groupKey];
            var firstAvailable = null;
            var hasValidChoice = false;
            for (var i = 0; i < groupDestinations.length; i++) {
                var destination = groupDestinations[i];
                var isAvailable = context.availability[destination];
                destinationRadios[destination].enabled = isAvailable && groupRadios[groupKey].value;
                if (!isAvailable) continue;
                if (firstAvailable === null) firstAvailable = destination;
                if (destinationRadios[destination].value) hasValidChoice = true;
            }
            groupRadios[groupKey].enabled = (firstAvailable !== null);
            if (!hasValidChoice) selectInGroup(groupKey, firstAvailable);
        }

        /**
         * 既存・新規の一方の中で、詳細を1つだけ選んだ状態にする
         * @param {string} groupKey - DESTINATION_GROUPS のキー
         * @param {string|null} selectedKey - 選ぶ送り先。null なら、どれも選ばない
         * @returns {void}
         */
        function selectInGroup(groupKey, selectedKey) {
            var groupDestinations = DESTINATION_GROUPS[groupKey];
            for (var i = 0; i < groupDestinations.length; i++) {
                destinationRadios[groupDestinations[i]].value = (groupDestinations[i] === selectedKey);
            }
        }

        /**
         * 既存・新規のどちらか1つだけを選んだ状態にする
         * @param {string} selectedGroup - DESTINATION_GROUPS のキー
         * @returns {void}
         */
        function selectGroup(selectedGroup) {
            for (var groupKey in groupRadios) groupRadios[groupKey].value = (groupKey === selectedGroup);
        }

        /**
         * 送り先を選んだ状態にする（既存・新規の選択も合わせる。もう一方の詳細は、選んだまま残す）
         * @param {string} selectedKey - 選ぶ送り先
         * @returns {void}
         */
        function selectDestination(selectedKey) {
            var selectedGroup = findDestinationGroup(selectedKey);
            selectGroup(selectedGroup);
            selectInGroup(selectedGroup, selectedKey);
        }
        syncControls();

        /**
         * ダイアログの今の設定を読む
         * @returns {TransferSettings} 設定
         */
        function readSettings() {
            var destination = "next";
            for (var key in destinationRadios) {
                if (groupRadios[findDestinationGroup(key)].value && destinationRadios[key].value) destination = key;
            }
            return {
                transferMode: moveRadio.value ? "move" : "duplicate",
                destination: destination,
                specifiedIndexes: specifiedIndexes,
                anchorName: getAnchorWidgetName(anchorWidget)
            };
        }

        /**
         * チェックボックスと送り先に合わせて、カンバスの赤枠を描き直すか消す
         * @returns {void}
         */
        function updateCanvasFrames() {
            if (canvasFrameCheckbox.value) canvasFrames.show(buildMapData(context, readSettings()));
            else canvasFrames.remove();
        }

        /**
         * 送り先に合わせて、ほかの項目と、配置図とカンバスの赤枠を更新する
         * @returns {void}
         */
        function refresh() {
            syncControls();
            redrawThumbnailCanvas(mapCanvas);
            updateCanvasFrames();
        }

        /**
         * ［すべて］に合わせて対象を切り替え、送れなくなった送り先は選び直す
         * @returns {void}
         */
        function switchTarget() {
            /* 赤枠が［すべて］の対象に入らないよう、集める前に消す / remove the frames first so that they are not collected */
            canvasFrames.remove();
            var nextContext = wholeArtboardCheckbox.value ? getArtboardContext() : selectionContext;
            if (!nextContext) {
                wholeArtboardCheckbox.value = false;
                updateCanvasFrames();
                alert(getLabel("alert.emptyArtboard"));
                return;
            }
            context = nextContext;
            var destination = pickInitialDestination(readSettings().destination, context.availability);
            selectDestination(destination);
            /* 指定したアートボードに、対象がすべてあるときは、隣に替える / move on to a neighbor when the chosen artboard already holds everything */
            if (specifiedIndexes.length === 1 && !pickSpecifiedIndexes(context, readSettings(), specifiedIndexes[0], false)) {
                specifiedIndexes = [pickNeighborIndex(context.sourceIndexes[0], context.artboardRects.length)];
                artboardDropdown.selection = specifiedIndexes[0];
            }
            refresh();
        }

        wholeArtboardCheckbox.onClick = switchTarget;
        artboardDropdown.onChange = function () {
            /* 複数を指定して未選択にしたときは何もしない / nothing to do when several artboards cleared the list */
            if (!artboardDropdown.selection) return;
            specifiedIndexes = [artboardDropdown.selection.index];
            refresh();
        };
        mapCanvas.addEventListener("mousedown", function (event) {
            var currentSettings = readSettings();
            var mapData = buildMapData(context, currentSettings);
            var clickedIndex = findClickedArtboard(event.clientX, event.clientY, [mapCanvas.size.width, mapCanvas.size.height], mapData.artboardRects);
            /* まだない新規アートボードは指定できない。その後ろは、いまの番号に直す / the new artboard cannot be chosen yet; those after it go back to their current numbers */
            if (mapData.newIndex >= 0 && clickedIndex === mapData.newIndex) return;
            if (mapData.newIndex >= 0 && clickedIndex > mapData.newIndex) clickedIndex--;
            var isToggle = !!(event.shiftKey || ScriptUI.environment.keyboardState.shiftKey);
            var pickedIndexes = pickSpecifiedIndexes(context, currentSettings, clickedIndex, isToggle);
            if (!pickedIndexes) return;
            specifiedIndexes = pickedIndexes;
            selectDestination("specified");
            artboardDropdown.selection = (pickedIndexes.length === 1) ? pickedIndexes[0] : null;
            refresh();
        });
        /**
         * 送り先のキーを、既存・新規のどちらを選んでいても使えるようにする（詳細はディム表示のことがあるので、関数で受ける）
         * @param {string} keyName - キー
         * @param {string} destination - 送り先
         * @returns {void}
         */
        function addDestinationKey(keyName, destination) {
            shortcutMap[keyName] = function () {
                if (!context.availability[destination]) return;
                selectDestination(destination);
                refresh();
            };
            appendKeyShortcutToTip(destinationRadios[destination], normalizeKeyShortcutSpec(keyName));
        }

        /**
         * 詳細のラジオボタンを押したときに、ほかの詳細を外す（行が分かれていると自動では排他にならない）
         * @param {string} destination - 送り先
         * @returns {void}
         */
        function bindDestinationRadio(destination) {
            destinationRadios[destination].onClick = function () {
                selectDestination(destination);
                refresh();
            };
        }
        for (var radioKey in destinationRadios) bindDestinationRadio(radioKey);

        /**
         * 既存・新規のラジオボタンを押したときに、もう一方を外す
         * （間にほかのコントロールがあると、親が同じでも自動では排他にならない / radios are only exclusive when nothing sits between them）
         * @param {string} selectedGroup - DESTINATION_GROUPS のキー
         * @returns {void}
         */
        function bindGroupRadio(selectedGroup) {
            groupRadios[selectedGroup].onClick = function () {
                selectGroup(selectedGroup);
                refresh();
            };
        }
        for (var groupRadioKey in groupRadios) bindGroupRadio(groupRadioKey);

        /* ボタン / Buttons */
        var buttonRow = addButtonRow(dialog);
        buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);

        var shortcutMap = { "D": duplicateRadio, "M": moveRadio, "E": wholeArtboardCheckbox, "F": canvasFrameCheckbox };
        addDestinationKey("N", "next");
        addDestinationKey("P", "previous");
        addDestinationKey("S", "specified");
        addDestinationKey("A", "all");
        addDestinationKey("W", "newLast");
        addDestinationKey("R", "newRight");
        addDestinationKey("B", "newBelow");
        addKeyShortcuts(dialog, shortcutMap, { showInTip: true });

        addVersionFooter(dialog);
        prepareDialogWindow(dialog, SCRIPT_NAME);
        var dialogResult;
        try {
            updateCanvasFrames();
            dialogResult = dialog.show();
        } finally {
            canvasFrames.close();
        }
        if (dialogResult !== 1) return null;

        var transferSettings = readSettings();
        /* アートボードの番号はドキュメントごとに異なるので覚えない / the artboard number depends on the document, so it is not kept */
        settingsStore.save({
            transferMode: chosenMode,
            destination: transferSettings.destination,
            anchorName: transferSettings.anchorName,
            showsCanvasFrame: canvasFrameCheckbox.value
        });
        return { context: context, transferSettings: transferSettings };
    }

    /**
     * 隣のアートボードの番号を返す（次。なければ前）
     * @param {number} sourceIndex - もとのアートボードの番号
     * @param {number} artboardCount - アートボードの数
     * @returns {number} 番号
     */
    function pickNeighborIndex(sourceIndex, artboardCount) {
        return (sourceIndex < artboardCount - 1) ? sourceIndex + 1 : Math.max(0, sourceIndex - 1);
    }

    /**
     * アートボードの一覧を追加する。初期値は、最初のオブジェクトの次（なければ前）のアートボード
     * @param {Panel} parentPanel - 追加先
     * @param {Document} doc - 対象ドキュメント
     * @param {number} sourceIndex - 最初のオブジェクトのあるアートボードの番号
     * @returns {DropDownList} 追加した一覧
     */
    function addArtboardDropdown(parentPanel, doc, sourceIndex) {
        var artboardCount = doc.artboards.length;
        var artboardTitles = [];
        for (var i = 0; i < artboardCount; i++) artboardTitles.push((i + 1) + ": " + doc.artboards[i].name);
        var artboardRow = parentPanel.add("group");
        setupRow(artboardRow, "left");
        artboardRow.margins = [ARTBOARD_DROPDOWN_INDENT, 0, 0, 0];
        var artboardDropdown = artboardRow.add("dropdownlist", undefined, artboardTitles);
        artboardDropdown.preferredSize.width = ARTBOARD_DROPDOWN_WIDTH;
        artboardDropdown.helpTip = getLabel("tooltip.specified");
        artboardDropdown.selection = pickNeighborIndex(sourceIndex, artboardCount);
        return artboardDropdown;
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 後ろのアートボードをずらしたあと、オブジェクトの実際の位置に合わせて移動量を直す
     * （境界をまたぐオブジェクトなどは、計算したアートボードと一緒に動いたとは限らない）
     * @param {TransferEntry[]} transferEntries - 送り先の一覧。移動量を書き換える
     * @param {number[][]} expectedBounds - オブジェクトごとの、ずらしたあとの計算上の境界
     * @returns {void}
     */
    function correctTransferOffsets(transferEntries, expectedBounds) {
        for (var i = 0; i < transferEntries.length; i++) {
            var actualBounds = getItemBounds(transferEntries[i].item);
            transferEntries[i].dx += expectedBounds[transferEntries[i].itemIndex][0] - actualBounds[0];
            transferEntries[i].dy += expectedBounds[transferEntries[i].itemIndex][1] - actualBounds[1];
        }
    }

    /**
     * 現在のアートボードにあるオブジェクトを集める（最上位だけ。ロック・非表示のもの、ガイドは除く）
     * @param {Document} doc - 対象ドキュメント
     * @param {number[][]} artboardRects - アートボードの範囲
     * @param {number} activeIndex - 現在のアートボードの番号
     * @returns {PageItem[]} オブジェクト（前面から）
     */
    function collectArtboardItems(doc, artboardRects, activeIndex) {
        var artboardItems = [];
        for (var i = 0; i < doc.pageItems.length; i++) {
            var item = doc.pageItems[i];
            /* グループの中身は、親と一緒に動く / children move with their group */
            if (item.parent.typename !== "Layer" || item.locked || item.hidden || item.guides) continue;
            if (!isLayerEditable(item.parent)) continue;
            if (findArtboardIndex(getItemBounds(item), artboardRects, -1) === activeIndex) artboardItems.push(item);
        }
        return artboardItems;
    }

    /**
     * レイヤーと親のレイヤーが、すべて表示中でロックされていないかを返す
     * @param {Layer} layer - 対象のレイヤー
     * @returns {boolean} 編集できるなら true
     */
    function isLayerEditable(layer) {
        for (var node = layer; node && node.typename === "Layer"; node = node.parent) {
            if (node.locked || !node.visible) return false;
        }
        return true;
    }

    /**
     * 対象のオブジェクトから、ダイアログに渡す情報をまとめる
     * @param {PageItem[]} items - 対象のオブジェクト（1つ以上）
     * @param {number[][]} artboardRects - アートボードの範囲
     * @param {number} activeIndex - 現在のアートボードの番号
     * @param {number[]} canvasRect - カンバスの範囲
     * @returns {TransferContext} 対象とアートボードの情報
     */
    function buildTransferContext(items, artboardRects, activeIndex, canvasRect) {
        var itemBounds = [];
        for (var i = 0; i < items.length; i++) itemBounds.push(getItemBounds(items[i]));
        var sourceIndexes = findSourceIndexes(itemBounds, artboardRects, activeIndex);
        var referenceRect = artboardRects[sourceIndexes[0]];
        var insertPlans = {
            newLast: planLastArtboard(artboardRects, referenceRect, canvasRect),
            newRight: planAdjacentArtboard(artboardRects, sourceIndexes[0], 0, referenceRect, canvasRect),
            newBelow: planAdjacentArtboard(artboardRects, sourceIndexes[0], 1, referenceRect, canvasRect)
        };
        return {
            items: items,
            artboardRects: artboardRects,
            insertPlans: insertPlans,
            sourceIndexes: sourceIndexes,
            itemBounds: itemBounds,
            availability: findAvailableDestinations(sourceIndexes, artboardRects.length, insertPlans)
        };
    }

    /**
     * 対象と送り先をダイアログで選び、複製または移動する
     * @param {Document} doc - 対象ドキュメント
     * @param {PageItem[]} selectedItems - 選択したオブジェクト（なければ空）
     * @returns {void}
     */
    function runTransfer(doc, selectedItems) {
        var artboardRects = readArtboardRects(doc);
        var activeIndex = doc.artboards.getActiveArtboardIndex();
        var canvasRect = measureCanvasRect(doc);
        var artboardContext = null;
        var isCollected = false;

        /* オブジェクトが多いと集めるのに時間がかかるので、必要になったときに1度だけ集める / collecting can be slow, so do it once and only when needed */
        function getArtboardContext() {
            if (!isCollected) {
                isCollected = true;
                var artboardItems = collectArtboardItems(doc, artboardRects, activeIndex);
                if (artboardItems.length > 0) artboardContext = buildTransferContext(artboardItems, artboardRects, activeIndex, canvasRect);
            }
            return artboardContext;
        }

        var selectionContext = (selectedItems.length > 0) ? buildTransferContext(selectedItems, artboardRects, activeIndex, canvasRect) : null;
        var initialContext = selectionContext || getArtboardContext();
        if (!initialContext) {
            alert(getLabel("alert.noSelection"));
            return;
        }
        if (!initialContext.availability.specified && !initialContext.availability.newLast) {
            alert(getLabel("alert.noDestination"));
            return;
        }

        var dialogResult = showDialog(doc, selectionContext, getArtboardContext);
        if (!dialogResult) return;
        var context = dialogResult.context;
        var transferSettings = dialogResult.transferSettings;

        var artboardView = buildArtboardView(context, transferSettings.destination);
        var transferEntries = planTransfer(context.items, artboardView, transferSettings);
        /* 次・前は送れるときだけ選べるので、空になるのは指定のときだけ / only a specified artboard can leave nothing to send */
        if (transferEntries.length === 0) {
            alert(getLabel("alert.alreadyThere"));
            return;
        }
        if (artboardView.newIndex >= 0) {
            insertNewArtboard(doc, context.insertPlans[transferSettings.destination]);
            correctTransferOffsets(transferEntries, artboardView.itemBounds);
        }
        applyTransfer(doc, transferEntries, transferSettings);

        /* 複数に送るときは、どのオブジェクトにも送り先が1つ以上あるので、残るものはない / with several destinations every object has at least one, so none is skipped */
        var skippedCount = context.items.length - transferEntries.length;
        if (skippedCount > 0) {
            app.redraw();
            var skippedKey = (transferSettings.destination === "specified") ? "alert.skippedSame" : "alert.skippedEdge";
            alert(getLabel(skippedKey, { count: skippedCount }));
        }
    }

    /**
     * メイン処理
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }
        var doc = app.activeDocument;
        /* 文字の編集中の選択は TextRange なので使わない / a text-editing selection is a TextRange, not page items */
        var selectedItems = doc.selection;
        if (!(selectedItems instanceof Array)) {
            alert(getLabel("alert.noSelection"));
            return;
        }

        /* アートボードをまたいで座標を比べるので、ドキュメント基準で読み書きする / compare across artboards in document coordinates */
        var savedCoordinateSystem = app.coordinateSystem;
        app.coordinateSystem = CoordinateSystem.DOCUMENTCOORDINATESYSTEM;
        try {
            runTransfer(doc, selectedItems);
        } finally {
            app.coordinateSystem = savedCoordinateSystem;
        }
    }

    main();

})();
