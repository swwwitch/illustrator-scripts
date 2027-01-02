#target illustrator
#targetengine "AddArtboardPlusEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.AddArtboardPlus
Meta-Default-language=ja
Name=並びを引き継いでアートボードを追加
Name[en]=Add artboards that follow the existing layout
Author=Takeshi Umeda (noellabo)
Target-App=Illustrator
Version=1.3.0
Release-Date=2026-04-15
Tags=artboard,アートボード
X-com.swwwitch-Script-Name=AddArtboardPlus
X-com.swwwitch-Modified-By=Masahiro Takano (@swwwitch)
X-com.swwwitch-Updated=2027-01-02
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AddArtboardPlus.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AddArtboardPlus.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/naf239a44b8ff
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/AddArtboardPlus.jsx
Description-BEGIN
[ja]
既存のアートボードの並び（行・列）を解析し、その規則を維持したまま新しいアートボードを挿入します。
追加方法・追加位置・追加数・間隔をダイアログで指定できます。
[en]
Analyzes how the existing artboards are arranged in rows and columns and inserts new ones that follow the same pattern.
The method, position, count and spacing are all set in a dialog.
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
    "Version": "1.3.0",
    "Name": "並びを引き継いでアートボードを追加",
    "X-com.swwwitch-Script-Name": "AddArtboardPlus",
    "X-com.swwwitch-Updated": "2027-01-02",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AddArtboardPlus.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AddArtboardPlus.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/naf239a44b8ff",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/AddArtboardPlus.jsx"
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

/**
 * @author Takeshi Umeda (noellabo)
 * @discussion https://dtp-discourse.jp/t/illustrator/99
 */

(function () {
    if (!IS_TARGET_APP) return;

    // =========================================
    // ユーザー設定 / User settings
    // =========================================

    /* 追加したアートボード名に付ける接尾辞 / Suffix appended to the new artboard's name */
    var NAME_SUFFIX_BLANK = '_blank';
    var NAME_SUFFIX_DUPLICATE = '_copy';

    /* 「追加方法」の初期選択 / Initial selection of the Method panel */
    /* 'blank' = 空のアートボード / 'duplicate' = 現在のアートボードを複製 */
    /* 'blank' = blank artboard, 'duplicate' = duplicate the current artboard */
    var DEFAULT_ADD_METHOD = 'blank';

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

    var NUMBER_FIELD_CHARS = 4;              /* 追加数・間隔の入力欄の文字数 / width of the count and spacing fields */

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
     * 間隔を表示用に小数第2位までに丸める
     * @param {number} valueInUnit - 定規単位の値
     * @returns {string} 表示用の文字列
     */
    function formatSpacingForDisplay(valueInUnit) {
        return String(Math.round(valueInUnit * 100) / 100);
    }

    // =========================================
    // 座標 / Coordinates
    // =========================================

    /* 座標が同じとみなす許容値（pt）。吸着させた辺でも 1e-12 程度ずれるため生比較しない
       Tolerance (pt) for treating coordinates as equal; snapped edges still differ by ~1e-12 */
    var COORDINATE_TOLERANCE_PT = 0.001;
    /* 既存の並びが等間隔のグリッドとみなせる、位置・サイズのずれの許容値（pt）。メイン処理より前に置かないと未定義になる
       Tolerance (pt) for treating the arrangement as an even grid; must be set before the main process runs */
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
     * 既存アートボードの並びから現在の間隔（pt）を推定する。2枚未満の場合は fallbackSpacingPt（環境設定値）を返す
     * Estimate the current spacing (pt) from the existing artboard arrangement;
     * returns fallbackSpacingPt (the preference value) when there are fewer than 2 artboards
     * @param {number} fallbackSpacingPt - 2枚未満のときに使う間隔（pt）
     * @returns {number} 推定した間隔（pt）
     */
    function estimateArtboardSpacingPt(fallbackSpacingPt) {
        var artboards = doc.artboards;
        if (artboards.length < 2) return fallbackSpacingPt;

        var firstRect = artboards[0].artboardRect;
        var secondRect = artboards[1].artboardRect;
        var layoutAxisIndex = detectLayoutAxisIndex(firstRect, secondRect);
        var artboardPitch = Math.abs(secondRect[layoutAxisIndex] - firstRect[layoutAxisIndex]);
        return Math.max(0, artboardPitch - getArtboardSizeOnAxis(firstRect, layoutAxisIndex));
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

    /* 日英ラベル定義 / Japanese-English label definitions */
    var LABELS = {
        dialog: {
            title: { ja: 'アートボードを追加', en: 'Add Artboards' }
        },
        panel: {
            addMethod: { ja: '追加方法', en: 'Method' },
            insertPosition: { ja: '追加位置', en: 'Insert Position' },
            spacing: { ja: '間隔', en: 'Spacing' }
        },
        radio: {
            blank: { ja: '空のアートボード', en: 'Blank Artboard' },
            duplicate: { ja: '現在のアートボードを複製', en: 'Duplicate Current Artboard' },
            insertAfterCurrent: { ja: '現在のアートボードの次', en: 'After Current Artboard' },
            insertAtEnd: { ja: '末尾', en: 'After Last Artboard' },
            scopeAddedOnly: { ja: '追加分にのみ適用', en: 'Apply to Added Only' },
            scopeAll: { ja: 'すべてに適用', en: 'Apply to All' },
            directionRight: { ja: '右', en: 'Right' },
            directionDown: { ja: '下', en: 'Down' }
        },
        fieldLabel: {
            addCount: { ja: '追加数', en: 'Count' },
            direction: { ja: '方向', en: 'Direction' }
        },
        button: {
            cancel: { ja: 'キャンセル', en: 'Cancel' },
            ok: { ja: 'OK', en: 'OK' }
        },
        tooltip: {
            blank: {
                ja: '挿入位置の直前のアートボードと同じサイズで追加します（B）',
                en: 'Adds artboards the same size as the one before the insert position (B)'
            },
            duplicate: {
                ja: 'アクティブなアートボードをアートワークごと複製します。追加数は1枚です（D）',
                en: 'Duplicates the active artboard with its artwork. Always adds one (D)'
            },
            addCount: { ja: '↑↓で±1、Shift＋↑↓で±10', en: 'Up/Down: ±1, Shift+Up/Down: ±10' },
            insertAfterCurrent: { ja: 'アクティブなアートボードの次に挿入します（N）', en: 'Inserts after the active artboard (N)' },
            insertAtEnd: { ja: '最後のアートボードの次に追加します（E）', en: 'Adds after the last artboard (E)' },
            directionRight: {
                ja: '既存の並びが横並びなら、行の折り返しを引き継ぎます。縦並びのときは基準のアートボード（現在または末尾）の右に置き、［現在のアートボードの次］で場所がなければ、右にあるものをずらします',
                en: 'Follows the row wrapping when the existing artboards run horizontally; otherwise places them to the right of the current (or last) artboard, moving the ones on the right over when adding after the current one'
            },
            directionDown: {
                ja: '既存の並びが縦並びなら、列の折り返しを引き継ぎます。横並びのときは基準のアートボード（現在または末尾）の真下に置き、［現在のアートボードの次］で場所がなければ、下にあるものをずらします',
                en: 'Follows the column wrapping when the existing artboards run vertically; otherwise places them directly below the current (or last) artboard, moving the ones below down when adding after the current one'
            },
            scopeAddedOnly: {
                ja: '既存のアートボードの間隔は変えず、追加したアートボードの前後だけを指定の間隔にします',
                en: 'Keeps the existing gaps and uses this spacing only around the added artboards'
            },
            scopeAll: {
                ja: '既存のアートボードもアートワークごと指定の間隔で並べ直します（方向が既存の並びと同じときのみ）',
                en: 'Also rearranges the existing artboards and their artwork with this spacing (only when the direction matches the existing layout)'
            },
            spacing: {
                ja: '初期値は既存の並びから推定した値です（1枚のときは［アートボードを再配置］の設定値）。\n↑↓で±1、Shift＋↑↓で±10、Option＋↑↓で±0.1',
                en: 'Initially estimated from the existing layout (the Rearrange Artboards setting when there is only one artboard).\nUp/Down: ±1, Shift+Up/Down: ±10, Option+Up/Down: ±0.1'
            },
            stepUp: {
                ja: '値を増やす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）',
                en: 'Increase (Shift-click to snap to 10s, Option-click by 0.1)'
            },
            stepDown: {
                ja: '値を減らす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）',
                en: 'Decrease (Shift-click to snap to 10s, Option-click by 0.1)'
            },
            stepUpInteger: { ja: '値を増やす（shift＋クリックで10の倍数へ）', en: 'Increase (Shift-click to snap to 10s)' },
            stepDownInteger: { ja: '値を減らす（shift＋クリックで10の倍数へ）', en: 'Decrease (Shift-click to snap to 10s)' }
        },
        alert: {
            noDocument: {
                ja: 'ドキュメントがないため実行できません。',
                en: 'Cannot run because no document is open.'
            },
            exception: {
                ja: 'エラーが発生したため、処理を実行できませんでした。\nエラー内容：',
                en: 'Processing could not be completed because an error occurred.\nError:'
            },
            artboardLimit: {
                ja: '追加すると、アートボードの上限（{max}）を超えます。',
                en: 'Adding these would exceed the artboard limit ({max}).'
            },
            noSpace: {
                ja: 'カンバスに、アートボードを追加する十分なスペースがありません。',
                en: 'There is not enough room on the canvas to add the artboards.'
            }
        }
    };

    // =========================================
    // メイン処理 / Main process
    // =========================================

    if (app.documents.length == 0) {
        alert(getLabel(LABELS.alert.noDocument));
        return;
    }
    var doc = app.activeDocument;

    try {
        var insertSettings = showInsertDialog();
        if (insertSettings) insertArtboardsWithShift(insertSettings);
    } catch (e) {
        alert(getLabel(LABELS.alert.exception) + e);
    }

    // =========================================
    // ダイアログ / Dialog
    // =========================================

    /**
     * ダイアログを表示し、OK なら挿入の設定を返す
     * @returns {object|null} 挿入の設定（キャンセルは null）
     */
    function showInsertDialog() {
        /* 2枚以上は既存の並びから推定した間隔、1枚以下は「アートボードを再配置」の間隔（pt）を
           定規単位に変換して初期表示し、編集可能にする
           For 2+ artboards use the spacing inferred from the existing layout, otherwise the
           Rearrange Artboards spacing (pt); shown in the ruler unit and editable */
        var rulerUnit = getUnitInfo();
        var spacingPreferencePt = app.preferences.getRealPreference('plugin/ArtboardRearrange/ArtboardSpacing');
        var estimatedSpacingPt = estimateArtboardSpacingPt(spacingPreferencePt);
        var initialSpacingText = formatSpacingForDisplay(ptToUnit(estimatedSpacingPt, rulerUnit));

        var dialogControls = buildInsertDialog(initialSpacingText, rulerUnit.label);
        addVersionFooter(dialogControls.insertDialog);
        prepareDialogWindow(dialogControls.insertDialog, SCRIPT_NAME);
        if (dialogControls.insertDialog.show() != 1) return null;

        return readInsertSettings(dialogControls, {
            initialSpacingText: initialSpacingText,
            estimatedSpacingPt: estimatedSpacingPt,
            rulerUnit: rulerUnit
        });
    }

    /**
     * ダイアログを組み立てる
     * @param {string} initialSpacingText - 間隔欄の初期表示（定規単位）
     * @param {string} unitLabel - 間隔欄の単位ラベル
     * @returns {object} ダイアログと、設定の読み取りに使うコントロール
     */
    function buildInsertDialog(initialSpacingText, unitLabel) {
        var insertDialog = new Window('dialog', getLabel(LABELS.dialog.title));
        setupWindow(insertDialog);

        var methodControls = addMethodPanel(insertDialog);
        var positionControls = addInsertPositionPanel(insertDialog);

        /* 追加方法に応じて UI を更新 / Update the UI according to the add method:
            - 追加数は「空のアートボード」のときのみ有効 / Count is enabled only for blank artboards */
        function syncUIWithAddMethod() {
            var isBlank = methodControls.blankArtboardRadio.value;
            methodControls.addCountLabel.enabled = isBlank;
            methodControls.addCountInput.enabled = isBlank;
            methodControls.addCountInput.stepperGroup.enabled = isBlank;
            redrawSteppersIn(methodControls.addCountInput.stepperGroup);
        }
        methodControls.duplicateArtboardRadio.onClick = syncUIWithAddMethod;
        methodControls.blankArtboardRadio.onClick = syncUIWithAddMethod;
        syncUIWithAddMethod();

        var spacingControls = addSpacingPanel(insertDialog, initialSpacingText, unitLabel);

        /* キー入力でラジオボタンを切り替える（B=空 / D=複製 / N=現在の次 / E=末尾）。数値欄の入力中も効く
           Switch the radios by key (B = blank / D = duplicate / N = after current / E = at end), also while a numeric field has focus */
        addKeyShortcuts(insertDialog, {
            'B': methodControls.blankArtboardRadio,
            'D': methodControls.duplicateArtboardRadio,
            'N': positionControls.insertAfterCurrentRadio,
            'E': positionControls.insertAtEndRadio
        }, { numericFields: [methodControls.addCountInput, spacingControls.spacingInput] });

        /* ボタン列はダイアログ幅いっぱいに広げず中央に置く / Center the button row instead of stretching it */
        var buttonRow = addButtonRow(insertDialog);
        var btnCancel = buttonRow.rightGroup.add('button', undefined, getLabel(LABELS.button.cancel), { name: 'cancel' });
        var btnOK = buttonRow.rightGroup.add('button', undefined, getLabel(LABELS.button.ok), { name: 'ok' });
        alignRightOnlyButtonRow(buttonRow);

        return {
            insertDialog: insertDialog,
            duplicateArtboardRadio: methodControls.duplicateArtboardRadio,
            addCountInput: methodControls.addCountInput,
            insertAfterCurrentRadio: positionControls.insertAfterCurrentRadio,
            directionDownRadio: positionControls.directionDownRadio,
            spacingScopeAllRadio: spacingControls.spacingScopeAllRadio,
            spacingInput: spacingControls.spacingInput
        };
    }

    /**
     * 「追加方法」パネル（空／複製と追加数）を追加する
     * @param {Window} parentWindow - 追加先のダイアログ
     * @returns {object} blankArtboardRadio / duplicateArtboardRadio / addCountLabel / addCountInput
     */
    function addMethodPanel(parentWindow) {
        var methodPanel = parentWindow.add('panel', undefined, getLabel(LABELS.panel.addMethod));
        setupPanel(methodPanel, 6);
        var blankArtboardRadio = methodPanel.add('radiobutton', undefined, getLabel(LABELS.radio.blank));
        blankArtboardRadio.helpTip = getLabel(LABELS.tooltip.blank);
        var duplicateArtboardRadio = methodPanel.add('radiobutton', undefined, getLabel(LABELS.radio.duplicate));
        duplicateArtboardRadio.helpTip = getLabel(LABELS.tooltip.duplicate);
        /* 初期選択はユーザー設定に従う（'duplicate' 以外は「空のアートボード」）
           The initial selection follows the user setting (anything but 'duplicate' means blank) */
        duplicateArtboardRadio.value = (DEFAULT_ADD_METHOD === 'duplicate');
        blankArtboardRadio.value = !duplicateArtboardRadio.value;

        /* 追加数 / Count */
        var addCountGroup = methodPanel.add('group');
        setupRow(addCountGroup, 'left', 8);
        var addCountLabel = addCountGroup.add('statictext', undefined, labelText(LABELS.fieldLabel.addCount));
        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var addCountStepperGroup = addCountGroup.add('group');
        addCountStepperGroup.orientation = 'row';
        addCountStepperGroup.alignChildren = ['left', 'center'];
        addCountStepperGroup.spacing = 0;
        addCountStepperGroup.margins = 0;
        var addCountInput;
        var addCountStepper = addStepper(addCountStepperGroup, function () { return addCountInput; }, { min: 1, integer: true });
        addCountInput = addCountStepperGroup.add('edittext', undefined, '1');
        addCountInput.characters = NUMBER_FIELD_CHARS;
        addCountInput.helpTip = getLabel(LABELS.tooltip.addCount);
        addCountInput.stepperGroup = addCountStepper;
        bindSteppedArrowKeys(addCountInput, addCountStepper);

        return {
            blankArtboardRadio: blankArtboardRadio,
            duplicateArtboardRadio: duplicateArtboardRadio,
            addCountLabel: addCountLabel,
            addCountInput: addCountInput
        };
    }

    /**
     * 「追加位置」パネル（現在の次／末尾と方向）を追加する
     * @param {Window} parentWindow - 追加先のダイアログ
     * @returns {object} insertAfterCurrentRadio / insertAtEndRadio / directionDownRadio
     */
    function addInsertPositionPanel(parentWindow) {
        var insertPositionPanel = parentWindow.add('panel', undefined, getLabel(LABELS.panel.insertPosition));
        setupPanel(insertPositionPanel, 6);
        var insertAfterCurrentRadio = insertPositionPanel.add('radiobutton', undefined, getLabel(LABELS.radio.insertAfterCurrent));
        insertAfterCurrentRadio.helpTip = getLabel(LABELS.tooltip.insertAfterCurrent);
        var insertAtEndRadio = insertPositionPanel.add('radiobutton', undefined, getLabel(LABELS.radio.insertAtEnd));
        insertAtEndRadio.helpTip = getLabel(LABELS.tooltip.insertAtEnd);
        insertAfterCurrentRadio.value = true;

        /* 追加方向（右＝横並び / 下＝縦並び）/ Add direction (right = horizontal, down = vertical) */
        var directionGroup = insertPositionPanel.add('group');
        setupRow(directionGroup, 'left', 8);
        directionGroup.add('statictext', undefined, labelText(LABELS.fieldLabel.direction));
        var directionRightRadio = directionGroup.add('radiobutton', undefined, getLabel(LABELS.radio.directionRight));
        directionRightRadio.helpTip = getLabel(LABELS.tooltip.directionRight);
        var directionDownRadio = directionGroup.add('radiobutton', undefined, getLabel(LABELS.radio.directionDown));
        directionDownRadio.helpTip = getLabel(LABELS.tooltip.directionDown);
        /* 初期値は既存の並びの向き（1枚だけなら右）/ Start with the existing layout's direction (right when there is only one artboard) */
        var isVerticalLayout = doc.artboards.length >= 2 &&
            detectLayoutAxisIndex(doc.artboards[0].artboardRect, doc.artboards[1].artboardRect) === 1;
        directionRightRadio.value = !isVerticalLayout;
        directionDownRadio.value = isVerticalLayout;

        return {
            insertAfterCurrentRadio: insertAfterCurrentRadio,
            insertAtEndRadio: insertAtEndRadio,
            directionDownRadio: directionDownRadio
        };
    }

    /**
     * 「間隔」パネル（適用範囲と間隔の数値）を追加する
     * @param {Window} parentWindow - 追加先のダイアログ
     * @param {string} initialSpacingText - 間隔欄の初期表示（定規単位）
     * @param {string} unitLabel - 間隔欄の単位ラベル
     * @returns {object} spacingScopeAllRadio / spacingInput
     */
    function addSpacingPanel(parentWindow, initialSpacingText, unitLabel) {
        var spacingPanel = parentWindow.add('panel', undefined, getLabel(LABELS.panel.spacing));
        setupPanel(spacingPanel, 6);
        var spacingScopeAddedOnlyRadio = spacingPanel.add('radiobutton', undefined, getLabel(LABELS.radio.scopeAddedOnly));
        spacingScopeAddedOnlyRadio.helpTip = getLabel(LABELS.tooltip.scopeAddedOnly);
        var spacingScopeAllRadio = spacingPanel.add('radiobutton', undefined, getLabel(LABELS.radio.scopeAll));
        spacingScopeAllRadio.helpTip = getLabel(LABELS.tooltip.scopeAll);
        spacingScopeAddedOnlyRadio.value = true;

        /* 項目名はパネル名「間隔」と重なるので付けない / No field label; the panel title already says Spacing */
        var spacingGroup = spacingPanel.add('group');
        setupRow(spacingGroup, 'left', 8);
        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var spacingStepperGroup = spacingGroup.add('group');
        spacingStepperGroup.orientation = 'row';
        spacingStepperGroup.alignChildren = ['left', 'center'];
        spacingStepperGroup.spacing = 0;
        spacingStepperGroup.margins = 0;
        var spacingInput;
        var spacingStepper = addStepper(spacingStepperGroup, function () { return spacingInput; }, { min: 0 });
        spacingInput = spacingStepperGroup.add('edittext', undefined, initialSpacingText);
        spacingInput.characters = NUMBER_FIELD_CHARS;
        spacingInput.helpTip = getLabel(LABELS.tooltip.spacing);
        bindSteppedArrowKeys(spacingInput, spacingStepper);
        spacingGroup.add('statictext', undefined, unitLabel);

        return {
            spacingScopeAllRadio: spacingScopeAllRadio,
            spacingInput: spacingInput
        };
    }

    /**
     * 閉じたダイアログから挿入の設定を読み取る
     * @param {object} dialogControls - buildInsertDialog() の戻り値
     * @param {object} spacingContext - initialSpacingText / estimatedSpacingPt / rulerUnit
     * @returns {object} 挿入の設定
     */
    function readInsertSettings(dialogControls, spacingContext) {
        /* 手動で初期値から変更されたかどうか（空欄・不正値は未変更扱い）。変更時のみ入力値を pt に戻して使い、
           未変更なら丸めた表示値を経由せず推定値（pt）をそのまま使う。負値は 0 にする
           Whether the value was manually changed (blank/invalid counts as unchanged). Only a changed value
           is converted back to pt; otherwise use the estimated pt value, not the rounded display. Negatives become 0 */
        var spacingInputText = dialogControls.spacingInput.text;
        var spacingInputValue = parseFloat(spacingInputText);
        var useManualSpacing = !isNaN(spacingInputValue) && (spacingInputText !== spacingContext.initialSpacingText);

        /* 追加数（1以上の整数）。複製モードでは常に1枚 / Number to add (integer ≥ 1); duplicate mode always adds 1 */
        var isDuplicateMode = dialogControls.duplicateArtboardRadio.value;
        var addCount = parseInt(dialogControls.addCountInput.text, 10);
        if (isDuplicateMode || isNaN(addCount) || addCount < 1) addCount = 1;

        return {
            isDuplicateMode: isDuplicateMode,
            insertAfterCurrent: dialogControls.insertAfterCurrentRadio.value,
            addCount: addCount,
            /* 追加方向：0=右（横並び）/ 1=下（縦並び）/ Add direction: 0 = right (horizontal), 1 = down (vertical) */
            directionAxisIndex: dialogControls.directionDownRadio.value ? 1 : 0,
            spacingPt: useManualSpacing
                ? Math.max(0, unitToPt(spacingInputValue, spacingContext.rulerUnit))
                : spacingContext.estimatedSpacingPt,
            estimatedSpacingPt: spacingContext.estimatedSpacingPt,
            useManualSpacing: useManualSpacing,
            /* 間隔の適用範囲：true=すべてのアートボード / false=追加分のみ
               Spacing scope: true = all artboards, false = added artboards only */
            applySpacingToAll: dialogControls.spacingScopeAllRadio.value
        };
    }

    // =========================================
    // グリッドの解析 / Grid analysis
    // =========================================

    /**
     * 最大キャンバス範囲を取得する / Get the largest canvas bounds
     * Original idea by OMOTI
     * https://forums.adobe.com/thread/2459293
     * @returns {Rect} キャンバス全体の範囲 [左, 上, 右, 下]
     */
    function getLargestCanvasBounds() {
        var MAX_CANVAS_SIZE = 16383;
        var tempLayer = doc.layers.add();
        var tempText = tempLayer.textFrames.add();
        var canvasLeft = tempText.matrix.mValueTX;
        var canvasTop = tempText.matrix.mValueTY;
        tempLayer.remove();

        return new Rect(
            canvasLeft,
            canvasTop,
            canvasLeft + MAX_CANVAS_SIZE,
            canvasTop - MAX_CANVAS_SIZE
        );
    }

    /**
     * 先頭のアートボードを原点に、グリッド1セルあたりの移動量と列数を求める。
     * 既存の並びが指定方向と一致するときだけ、並びを引き継ぐ（canInheritLayout）。
     * サイズや間隔が混在する並びはグリッドで表せないので、isEvenGrid を false にする
     * Build the grid anchored on the first artboard: step per cell and column count.
     * The layout is inherited only when it matches the chosen direction (canInheritLayout).
     * Mixed sizes or gaps don't fit a grid, so isEvenGrid is false for them
     * @param {number[][]} existingRects - 既存のアートボードの範囲
     * @param {object} insertSettings - ダイアログで決めた挿入の設定
     * @param {number[]} canvasRect - カンバスの範囲
     * @returns {object} originRect / primaryAxis / secondaryAxis / primarySign / gridStep / columnCount / canInheritLayout / isEvenGrid
     */
    function analyzeArtboardGrid(existingRects, insertSettings, canvasRect) {
        var originRect = existingRects[0];
        var primaryAxis = insertSettings.directionAxisIndex;
        var secondaryAxis = 1 - primaryAxis;
        var spacingPt = insertSettings.spacingPt;

        // 既定の移動量：幅＋間隔、高さは上→下で Y が減るので負方向
        // Default step: width + spacing; the height step is negative because Y decreases downward
        var gridStep = [
            getArtboardSizeOnAxis(originRect, 0) + spacingPt,
            -(getArtboardSizeOnAxis(originRect, 1) + spacingPt)
        ];
        var columnCount = 0;
        var isEvenGrid = false;
        var canInheritLayout = (existingRects.length >= 2) &&
            (detectLayoutAxisIndex(originRect, existingRects[1]) === primaryAxis);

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

            // 「すべてのアートボード」かつ手動間隔のときだけ、向きを保ったまま移動量を入力値で作り直す
            // （追加分のみのときは既存のピッチを保持）
            // Only when scope = all AND the spacing was changed manually, rebuild the steps from the input
            // while keeping their direction (scope = added-only keeps the existing pitch)
            if (insertSettings.useManualSpacing && insertSettings.applySpacingToAll) {
                for (var axisIndex = 0; axisIndex < 2; axisIndex++) {
                    var stepSign = (gridStep[axisIndex] < 0) ? -1 : 1;
                    gridStep[axisIndex] = stepSign * (getArtboardSizeOnAxis(originRect, axisIndex) + spacingPt);
                }
            }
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

    // =========================================
    // 範囲の計算 / Rect helpers
    // =========================================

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
    // 配置の計算 / Layout planning
    // =========================================

    /**
     * 既存・新規すべてのアートボードの最終位置を求める（ドキュメントは変更しない）
     * Work out the final rects of every artboard without touching the document
     * @param {object} insertPlan - buildInsertPlan() で組み立て中の計画
     * @returns {{existingRects: number[][], newRects: number[][]}} 最終位置
     */
    function planArtboardLayout(insertPlan) {
        var artboardGrid = insertPlan.artboardGrid;
        /* 並びを引き継げないときは、折り返しの流し込みをしない（別軸へ流し込むと崩れるため）。
           現在のアートボードの次に入れるときは、すぐ隣に置けるよう、その先の同じ行・列だけをずらす
           When the layout can't be inherited, don't re-flow it; only shift what lies beyond the current artboard
           in the same row or column, so the new ones go right next to it */
        if (!artboardGrid.canInheritLayout) {
            var adjustedRects = insertPlan.insertAfterCurrent ? shiftRowAfterAnchor(insertPlan) : insertPlan.existingRects.slice(0);
            return { existingRects: adjustedRects, newRects: placeNewRectsInLine(insertPlan, adjustedRects) };
        }
        if (artboardGrid.isEvenGrid) return planEvenGridLayout(insertPlan);
        return insertPlan.reflowFromHead ? planReflowedRows(insertPlan) : planMixedLayout(insertPlan);
    }

    /**
     * 等間隔のグリッドの配置。挿入位置以降を追加数のセル分だけ後ろへ送り、空いたセルに新規を置く
     * Even grid: push the artboards after the insert point back and put the new ones in the freed cells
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
            cellPosition[insertPlan.artboardGrid.primaryAxis] += getAddedSpacingOffset(insertPlan, gridIndex);
            return offsetRectOnAxis(offsetRectOnAxis(rect, 0, cellPosition[0] - rect[0]), 1, cellPosition[1] - rect[1]);
        }

        var movedRects = [];
        for (var i = 0; i < insertPlan.originalCount; i++) {
            var isTail = (i >= insertPlan.insertIndex);
            var existingRect = insertPlan.existingRects[i];
            if (isTail) movedRects.push(moveRectToCell(existingRect, i + insertPlan.addCount));
            else movedRects.push(insertPlan.reflowFromHead ? moveRectToCell(existingRect, i) : existingRect);
        }
        var newRects = [];
        for (var j = 0; j < insertPlan.addCount; j++) {
            newRects.push(moveRectToCell(insertPlan.referenceRect, insertPlan.insertIndex + j));
        }
        return { existingRects: movedRects, newRects: newRects };
    }

    /**
     * 「追加分にのみ適用」で間隔を変えたときに、セルを主軸方向へずらす量を返す。
     * 同じ行の中で、新規に接する隙間の数だけずらす。行の先頭は動かさない
     * Extra primary-axis offset in added-only mode: one step per gap touching a new artboard
     * within the same row, so the head of every row stays aligned
     * @param {object} insertPlan - 挿入の計画
     * @param {number} gridIndex - グリッド上の通し番号（挿入後）
     * @returns {number} ずらす量（pt、向き付き）
     */
    function getAddedSpacingOffset(insertPlan, gridIndex) {
        if (insertPlan.addedOnlyStep === 0) return 0;
        var rowHeadIndex = gridIndex - gridIndex % insertPlan.artboardGrid.columnCount;
        /* 隙間 n は n-1 番と n 番の間。新規に接するのは insertIndex から insertIndex + addCount まで
           Gap n lies between cells n-1 and n; those touching a new one run from insertIndex to insertIndex + addCount */
        var firstGap = Math.max(rowHeadIndex + 1, insertPlan.insertIndex);
        var lastGap = Math.min(gridIndex, insertPlan.insertIndex + insertPlan.addCount);
        return Math.max(0, lastGap - firstGap + 1) * insertPlan.addedOnlyStep;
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
     * サイズや間隔が混在する並びの配置。実際のサイズから置き、途中に入れるときは同じ行の後続を必要な分だけずらす
     * Mixed sizes or gaps: place from the real sizes; when inserting midway, shift the rest of the row just enough
     * @param {object} insertPlan - 挿入の計画
     * @returns {{existingRects: number[][], newRects: number[][]}} 最終位置
     */
    function planMixedLayout(insertPlan) {
        if (insertPlan.insertIndex < insertPlan.originalCount) {
            var shiftedRects = shiftRowAfterAnchor(insertPlan);
            return { existingRects: shiftedRects, newRects: placeNewRectsInLine(insertPlan, shiftedRects) };
        }

        /* 末尾：複数行なら、1行目の枚数に達したところで折り返す / At the end: wrap at the first row's count when there are several rows */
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
        var rowBand = getFlowSpan(anchorRect, secondaryAxis, 1);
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

    /**
     * サイズが混在する並びで「すべてに適用」のとき、行を保ったまま全体を指定の間隔で並べ直す
     * Mixed sizes with scope = all: re-space every row, and the rows themselves, with the given spacing
     * @param {object} insertPlan - 挿入の計画
     * @returns {{existingRects: number[][], newRects: number[][]}} 最終位置
     */
    function planReflowedRows(insertPlan) {
        var artboardGrid = insertPlan.artboardGrid;
        /* 新規を仮に置いてから行に分け、行ごとに詰め直す / Place the new ones provisionally, split into rows, then re-space */
        var provisionalLayout = planMixedLayout(insertPlan);
        var orderedRects = provisionalLayout.existingRects.slice(0, insertPlan.insertIndex)
            .concat(provisionalLayout.newRects, provisionalLayout.existingRects.slice(insertPlan.insertIndex));
        var artboardRows = groupRectsIntoRows(insertPlan, orderedRects);

        var rowStart = artboardRows[0].secondarySpan.start;
        for (var i = 0; i < artboardRows.length; i++) {
            var artboardRow = artboardRows[i];
            var rowOffset = artboardGrid.secondarySign * (rowStart - artboardRow.secondarySpan.start);
            var nextStart = getFlowSpan(artboardRow.rects[0], artboardGrid.primaryAxis, artboardGrid.primarySign).start;
            for (var j = 0; j < artboardRow.rects.length; j++) {
                var spacedRect = offsetRectOnAxis(artboardRow.rects[j], artboardGrid.secondaryAxis, rowOffset);
                spacedRect = moveRectToFlowStart(spacedRect, artboardGrid.primaryAxis, artboardGrid.primarySign, nextStart);
                nextStart = getFlowSpan(spacedRect, artboardGrid.primaryAxis, artboardGrid.primarySign).end + insertPlan.spacingPt;
                orderedRects[artboardRow.indexes[j]] = spacedRect;
            }
            rowStart += artboardRow.secondarySpan.end - artboardRow.secondarySpan.start + insertPlan.spacingPt;
        }

        var tailIndex = insertPlan.insertIndex + insertPlan.addCount;
        return {
            existingRects: orderedRects.slice(0, insertPlan.insertIndex).concat(orderedRects.slice(tailIndex)),
            newRects: orderedRects.slice(insertPlan.insertIndex, tailIndex)
        };
    }

    // =========================================
    // 挿入処理 / Insertion
    // =========================================

    /**
     * 既存のアートボードをずらして新しいアートボードを挿入する。
     * 座標系はアプリ全体の設定で、ほかのスクリプトが変えた値が残ることがあるため、処理中だけドキュメント基準にする
     * The coordinate system is an app-wide setting other scripts may leave changed, so use the document's while working
     * @param {object} insertSettings - ダイアログで決めた挿入の設定
     * @returns {void}
     */
    function insertArtboardsWithShift(insertSettings) {
        var savedCoordinateSystem = app.coordinateSystem;
        app.coordinateSystem = CoordinateSystem.DOCUMENTCOORDINATESYSTEM;
        try {
            var insertPlan = buildInsertPlan(insertSettings);
            if (!insertPlan) return;

            relayoutExistingArtboards(insertPlan);
            addNewArtboards(insertPlan);
            reorderAppendedArtboards(insertPlan);

            // 最初に追加したアートボードを選択・アクティブにする
            // Select and activate the first newly added artboard
            doc.selection = null;
            insertPlan.artboards.setActiveArtboardIndex(insertPlan.insertIndex);
        } finally {
            app.coordinateSystem = savedCoordinateSystem;
        }
        app.redraw();
    }

    /**
     * 挿入位置・基準アートボード・全アートボードの最終位置をまとめる。作成できないときは警告して null
     * Gather the insert index, reference artboard and final rects; alerts and returns null when it can't proceed
     * @param {object} insertSettings - ダイアログで決めた挿入の設定
     * @returns {object|null} 挿入の計画
     */
    function buildInsertPlan(insertSettings) {
        var artboards = doc.artboards;
        var originalCount = artboards.length;
        var addCount = insertSettings.addCount;

        var maxArtboardCount = (parseFloat(app.version) >= 22) ? 1000 : 100;
        if (originalCount + addCount > maxArtboardCount) {
            alert(getLabel(LABELS.alert.artboardLimit).replace('{max}', maxArtboardCount));
            return null;
        }

        var existingRects = [];
        for (var i = 0; i < originalCount; i++) existingRects.push(artboards[i].artboardRect);
        var canvasRect = getLargestCanvasBounds();
        var artboardGrid = analyzeArtboardGrid(existingRects, insertSettings, canvasRect);

        var activeArtboardIndex = artboards.getActiveArtboardIndex();
        var insertIndex = insertSettings.insertAfterCurrent ? activeArtboardIndex + 1 : originalCount;

        // 新規アートボードのサイズと名前の基準。複製は「現在のアートボード」、
        // 空のアートボードは挿入位置の直前を基準にする（サイズがまちまちのドキュメントで
        // 末尾に追加したのに1枚目のサイズや名前になる、といったズレを避けるため）
        // Reference artboard for the new artboards' size and name: the current artboard for
        // duplicates, otherwise the artboard just before the insert point. Keeps appending at the
        // end from producing an artboard sized or named like the first one in a mixed-size document.
        var referenceIndex = insertSettings.isDuplicateMode ? activeArtboardIndex : (insertIndex - 1);

        var insertPlan = {
            artboards: artboards,
            originalCount: originalCount,
            addCount: addCount,
            insertIndex: insertIndex,
            insertAfterCurrent: insertSettings.insertAfterCurrent,
            referenceIndex: referenceIndex,
            referenceRect: existingRects[referenceIndex],
            existingRects: existingRects,
            isDuplicateMode: insertSettings.isDuplicateMode,
            spacingPt: insertSettings.spacingPt,
            artboardGrid: artboardGrid,
            // すべて：手動間隔のとき先頭も含めて並べ直す / All: with manual spacing, re-flow everything including the head
            reflowFromHead: insertSettings.useManualSpacing && insertSettings.applySpacingToAll,
            // 追加分のみ：新規に接する隙間1つにつき (指定間隔 − 既存の間隔) ずらす。既存の間隔はダイアログの推定値と同じ
            // Added-only: shift by (spacing − existing gap) per gap touching a new one; the existing gap is the dialog's estimate
            addedOnlyStep: (insertSettings.useManualSpacing && !insertSettings.applySpacingToAll)
                ? artboardGrid.primarySign * (insertSettings.spacingPt - insertSettings.estimatedSpacingPt)
                : 0
        };

        // 動かす前に、全体がカンバスに収まるかを確かめる（途中でエラーになると、崩れた状態で残るため）
        // Check that everything fits on the canvas before moving anything; failing midway would leave a broken layout
        insertPlan.finalLayout = planArtboardLayout(insertPlan);
        var plannedRects = insertPlan.finalLayout.existingRects.concat(insertPlan.finalLayout.newRects);
        for (var j = 0; j < plannedRects.length; j++) {
            if (isInsideCanvas(plannedRects[j], canvasRect)) continue;
            alert(getLabel(LABELS.alert.noSpace));
            return null;
        }
        return insertPlan;
    }

    /**
     * 既存アートボードを最終位置へ移動し、アートワークも一緒に運ぶ。
     * アイテムの帰属は移動前の位置でまとめて取得してから動かすので、移動順による取り違えが起きない。
     * Move existing artboards to their final positions, carrying their artwork.
     * Artwork assignment is snapshotted from the pre-move rects, so move order can't misassign items.
     * @param {object} insertPlan - buildInsertPlan() の戻り値
     * @returns {void}
     */
    function relayoutExistingArtboards(insertPlan) {
        var plannedMoves = [];
        for (var i = 0; i < insertPlan.originalCount; i++) {
            var currentRect = insertPlan.existingRects[i];
            var finalRect = insertPlan.finalLayout.existingRects[i];
            if (isSameCoordinate(currentRect[0], finalRect[0]) && isSameCoordinate(currentRect[1], finalRect[1])) continue;
            plannedMoves.push({
                artboardIndex: i,
                finalRect: finalRect,
                dx: finalRect[0] - currentRect[0],
                dy: finalRect[1] - currentRect[1]
            });
        }
        if (plannedMoves.length === 0) return;

        var itemsByArtboard = groupItemsByArtboard(insertPlan.existingRects);
        for (var j = 0; j < plannedMoves.length; j++) {
            var plannedMove = plannedMoves[j];
            var assignedItems = itemsByArtboard[plannedMove.artboardIndex];
            for (var k = 0; k < assignedItems.length; k++) {
                var itemToMove = assignedItems[k];
                runWithItemUnlocked(itemToMove, function () {
                    itemToMove.translate(plannedMove.dx, plannedMove.dy);
                });
            }
            insertPlan.artboards[plannedMove.artboardIndex].artboardRect = plannedMove.finalRect;
        }
    }

    /**
     * 指定数の新規アートボードを末尾に追加して名前を付け、複製モードなら内容もコピーする
     * Append the requested number of new artboards, name them, and copy the contents in duplicate mode
     * @param {object} insertPlan - buildInsertPlan() の戻り値
     * @returns {void}
     */
    function addNewArtboards(insertPlan) {
        var addCount = insertPlan.addCount;
        var referenceName = insertPlan.artboards[insertPlan.referenceIndex].name;
        var nameSuffix = insertPlan.isDuplicateMode ? NAME_SUFFIX_DUPLICATE : NAME_SUFFIX_BLANK;

        for (var i = 0; i < addCount; i++) {
            var newArtboard = insertPlan.artboards.add(insertPlan.finalLayout.newRects[i]);
            // 複数追加時は連番を付与 / Append a sequence number when adding multiple
            newArtboard.name = referenceName + nameSuffix + (addCount > 1 ? ' ' + (i + 1) : '');
            if (insertPlan.isDuplicateMode) {
                /* 複製元も「すべてに適用」で動いていることがあるので、最終位置から写す / The source may have moved too, so copy from its final rect */
                duplicateArtboardContents(insertPlan.finalLayout.existingRects[insertPlan.referenceIndex], newArtboard.artboardRect);
            }
        }
    }

    /**
     * 末尾に追加された addCount 枚を、挿入位置 insertIndex..insertIndex+addCount-1 へ並べ替える。
     * 既存の後続（insertIndex..originalCount-1）は addCount 枚分だけ後ろへ送る。
     * Move the `addCount` just-appended artboards into slots insertIndex..insertIndex+addCount-1,
     * pushing the existing trailing artboards (insertIndex..originalCount-1) back by `addCount`.
     * @param {object} insertPlan - buildInsertPlan() の戻り値
     * @returns {void}
     */
    function reorderAppendedArtboards(insertPlan) {
        var artboards = insertPlan.artboards;
        var addCount = insertPlan.addCount;
        var insertIndex = insertPlan.insertIndex;
        var originalCount = insertPlan.originalCount;
        if (insertIndex >= originalCount) return; // 末尾への追加は並べ替え不要 / Appending needs no reorder

        // 追加分の枠と名前を退避（後続シフトで上書きされる前に）/ Save the appended rects and names first
        var appendedStates = [];
        for (var i = 0; i < addCount; i++) {
            var appendedArtboard = artboards[originalCount + i];
            appendedStates.push({ artboardRect: appendedArtboard.artboardRect, name: appendedArtboard.name });
        }
        // 後続を addCount 枚分だけ後ろへ（高位から処理して上書き衝突を回避）
        // Shift trailing artboards back by `addCount` (high → low to avoid clobbering)
        for (var j = originalCount - 1; j >= insertIndex; j--) {
            copyRectAndName(artboards[j], artboards[j + addCount]);
        }
        // 追加分を挿入位置へ配置 / Place the appended artboards at the insert position
        for (var k = 0; k < addCount; k++) {
            copyRectAndName(appendedStates[k], artboards[insertIndex + k]);
        }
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

    // =========================================
    // アートワークの収集・移動・複製 / Artwork collection, moving and duplication
    // =========================================

    /**
     * 最上位のアイテムを、中心が載っているアートボードごとに分ける。
     * 中心が境界線上にあるとき（間隔0の見開きなど）に2回動かさないよう、番号の小さい1枚だけに入れる
     * Group top-level items by the artboard their center is on. An item centered on a shared edge
     * goes to the lower-numbered artboard only, so it is never moved twice
     * @param {number[][]} artboardRects - アートボードの範囲
     * @returns {PageItem[][]} アートボードの番号 → アイテム
     */
    function groupItemsByArtboard(artboardRects) {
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
     * アートボード上のアイテムを収集する（中心がアートボード内にある最上位のアイテム）
     * doc.pageItems はグループ・複合パスの子まで再帰的に含むため、
     * 最上位（親がレイヤー）のアイテムのみを対象にする。
     * 子は親と一緒に移動・複製されるので、ここで拾うと二重に処理されてしまう。
     * doc.pageItems also returns children of groups/compound paths, so only
     * collect top-level items (whose parent is a Layer). Children move and
     * duplicate together with their parent, so including them here would
     * process them twice.
     * @param {number[]} artboardRect - アートボードの範囲 [左, 上, 右, 下]
     * @returns {PageItem[]} アートボードに属するアイテム
     */
    function getItemsAssignedToArtboard(artboardRect) {
        var assignedItems = [];
        var pageItems = doc.pageItems;
        for (var i = 0; i < pageItems.length; i++) {
            var pageItem = pageItems[i];
            if (pageItem.parent.typename !== 'Layer') continue;
            if (isCenterOnArtboard(pageItem.geometricBounds, artboardRect)) assignedItems.push(pageItem);
        }
        return assignedItems;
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

    /**
     * sourceRect のアートボード上のアイテムを targetRect の位置へ複製する（ロック／表示状態も引き継ぐ）
     * Duplicate the items on the sourceRect artboard to targetRect, carrying their lock/visibility
     * @param {number[]} sourceRect - 複製元のアートボードの範囲
     * @param {number[]} targetRect - 複製先のアートボードの範囲
     * @returns {void}
     */
    function duplicateArtboardContents(sourceRect, targetRect) {
        var dx = targetRect[0] - sourceRect[0];
        var dy = targetRect[1] - sourceRect[1];
        var itemsToCopy = getItemsAssignedToArtboard(sourceRect);
        for (var i = 0; i < itemsToCopy.length; i++) {
            var sourceItem = itemsToCopy[i];
            var wasLocked = sourceItem.locked;
            var wasHidden = sourceItem.hidden;
            runWithItemUnlocked(sourceItem, function () {
                var copiedItem = sourceItem.duplicate();
                copiedItem.translate(dx, dy);
                // ロックした後だと表示状態を変えられないことがあるので hidden を先に
                // Set hidden first; a locked item may reject visibility changes
                copiedItem.hidden = wasHidden;
                copiedItem.locked = wasLocked;
            });
        }
    }

}());
