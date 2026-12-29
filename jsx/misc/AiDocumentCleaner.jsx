#target illustrator
#targetengine "AiDocumentCleanerSession"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.AiDocumentCleaner
Meta-Default-language=ja
Name=ドキュメントの不要な要素をまとめて削除
Name[en]=Remove unneeded elements from documents in one pass
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.1.17
Release-Date=2026-06-27
Tags=misc,その他
X-com.swwwitch-Script-Name=AiDocumentCleaner
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiDocumentCleaner.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AiDocumentCleaner.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n0d70178f0f65
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/AiDocumentCleaner.jsx
Description-BEGIN
[ja]
ドキュメント内の不要な要素（未使用のパネル項目、孤立点や空のテキスト、空のグループ・レイヤー、ガイド、アートボード外のオブジェクト、属性パネルのメモなど）をまとめて削除します。
処理対象は、最前面のドキュメント／開いているすべてのドキュメント／指定フォルダー内の .ai ファイルから選べます。
[en]
Removes the clutter from a document — unused panel entries, stray points and empty text, empty groups and layers, guides, objects outside the artboards, Attributes panel notes, and more.
The scope can be the frontmost document, every open document, or the .ai files in a folder you choose.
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
    "Version": "1.1.17",
    "Name": "ドキュメントの不要な要素をまとめて削除",
    "X-com.swwwitch-Script-Name": "AiDocumentCleaner",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiDocumentCleaner.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AiDocumentCleaner.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n0d70178f0f65",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/AiDocumentCleaner.jsx"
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

    /* Dropboxのローカルマウントパス。空文字にするとホーム直下から自動検出 / Local Dropbox mount path ("" = auto detect) */
    var DROPBOX_MOUNT_PATH = "";
    /* マウントパスの直下で、さらに表示から省くフォルダー名。チームDropboxの直下にフォルダーが複数あるときは、この名前を含むものをアカウントのフォルダーとみなす
       Extra folders dropped from displayed paths; a folder holding one of these is taken as the account folder */
    var DROPBOX_SKIP_FOLDERS = ["Dropbox-shared"];

    /* システム管理レイヤー名（空でも削除しない）/ System-managed layer names (kept even when empty) */
    var PROTECTED_LAYER_NAMES = {
        "_guide": true,
        "_pasteboard": true
    };

    /* 初期状態でOFFにするチェックボックス（誤削除を招きやすい積極的な項目）/ Checkboxes that start unchecked (aggressive options prone to false positives) */
    var UNCHECKED_BY_DEFAULT = {
        hiddenObjects: true,
        brokenLink: true,
        notes: true,
        outsideAllArtboards: true,
        outsideActiveArtboard: true
    };

    // =========================================
    // レイアウト / Layout
    // ダイアログの見た目の寸法。ScriptUI は生成後に幅が伸びないため、事前に確保しておく値を含む
    // Dialog metrics; ScriptUI controls don't grow after creation, so some widths are reserved up front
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

    /* 「使用中のパネル項目も削除」の上に置く区切り線の、上下の余白（px）/ Space above and below the divider that sits over the force option */
    var FORCE_DIVIDER_MARGIN = 8;

    /* 「処理対象」パネルで選択中のフォルダーパスを表示する幅と、ラジオのラベル位置に合わせる字下げ（px）
       Width of the chosen-folder path label in the Scope panel, and the indent that lines it up with the radio's label */
    var FOLDER_PATH_WIDTH = 280;
    var FOLDER_PATH_INDENT = 18;

    /* 「フォルダー指定」ラジオの幅（px）。選択後に件数を付け足してもラベルが切れないよう先に確保する
       Width of the folder radio; reserved up front so appending the file count after selection doesn't clip the label */
    var FOLDER_RADIO_WIDTH = 160;

    /* セットのポップアップの幅（px）/ Width of the preset popup */
    var PRESET_DROPDOWN_WIDTH = 140;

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
    // セッション記憶 / Session memory
    // #targetengine で確保した永続エンジンの $.global に置くため、スクリプトを再実行しても
    // Illustrator を終了するまで保持される（環境設定には書き込まない）
    // Kept on $.global of the persistent engine declared by #targetengine, so it survives re-runs
    // until Illustrator quits. Nothing is written to the application preferences.
    // =========================================

    /* 旧版の $.global のキーを1度だけ読み継ぐ / The old $.global key is read once */
    var LEGACY_SESSION_STATE_KEY = "__aiDocumentCleanerSession";
    var settingsStore = createSettingsStore(SCRIPT_NAME, "session", {
        legacy: function () { return $.global[LEGACY_SESSION_STATE_KEY] || null; }
    });
    var DEFAULT_SESSION_STATE = {
        choices: null,       /* 前回の選択内容 / the previous selection */
        folderPath: null     /* 前回の対象フォルダー（パス文字列で保持）/ the previous target folder, kept as a path string */
    };

    // =========================================
    // 一時アクション設定 / Temporary action settings
    // =========================================

    var ACTION_SET_NAME = "TemporaryActionSet";
    var ACTION_NAME = "TemporaryActionName";

    /* パネルごとの録画値（internalName・Select All Unused 値・Delete 値・各ラベルの16進）
       localizedNameHex は日本語UIのパネル名を録画したもの。英語版など他言語UIでの再生は未検証で、
       失敗した場合は完了メッセージに「アクションを実行できませんでした」と出る（強制ONならDOM側の削除は動く）
       Recorded per-panel values (internalName, Select All Unused value, Delete value, label hex).
       localizedNameHex holds the panel names as recorded on a Japanese UI; playback on other UI languages is
       unverified and, if it fails, the summary reports the action as unplayable (force mode still works via the DOM) */
    var PRUNE_SPECS = {
        swatch: {
            internalName: "ai_plugin_swatches",
            localizedNameHex: "e382b9e382a6e382a9e38383e38381",
            selectValue: 11,
            deleteValue: 3,
            deleteNameHex: "44656c65746520537761746368"
        },
        graphicstyle: {
            internalName: "ai_plugin_styles",
            localizedNameHex: "e382b0e383a9e38395e382a3e38383e382afe382b9e382bfe382a4e383ab",
            selectValue: 14,
            deleteValue: 3,
            deleteNameHex: "44656c657465205374796c65"
        },
        symbol: {
            internalName: "ai_plugin_symbol_palette",
            localizedNameHex: "e382b7e383b3e3839ce383ab",
            selectValue: 12,
            deleteValue: 5,
            deleteNameHex: "44656c6574652053796d626f6c"
        },
        brush: {
            internalName: "ai_plugin_brush",
            localizedNameHex: "e38396e383a9e382b7",
            selectValue: 8,
            deleteValue: 3,
            deleteNameHex: "44656c657465204272757368"
        }
    };

    /* 「Select All Unused」コマンド名の16進（全パネル共通）/ Hex for the "Select All Unused" command name (shared by all panels) */
    var SELECT_ALL_UNUSED_HEX = "53656c65637420416c6c20556e75736564";

    // =========================================
    // パス表示 / Path display
    // 移植元 / Ported from: LinkedImageManagerPalette.jsx
    // findDropboxFolder / findMemberFolder / containsSkippedFolder / resolveDropboxPrefixes / stripSkippedFolders / stripDropboxPrefix は移植元と同じ実装を保つ
    // findDropboxFolder / findMemberFolder / containsSkippedFolder / resolveDropboxPrefixes / stripSkippedFolders / stripDropboxPrefix stay in step with the source
    // =========================================

    /**
     * 失敗しうる取得を試み、例外時は代替値を返す
     * @param {Function} getValue - 値を返す関数
     * @param {*} fallback - 例外時に返す値
     * @returns {*} 取得した値、または代替値
     */
    function tryGet(getValue, fallback) {
        try {
            return getValue();
        } catch (e) {
            return fallback;
        }
    }

    /**
     * ホーム直下から「Dropbox」を含むフォルダーを探す。
     * チームフォルダー（「sw Dropbox」など）を優先し、個人用の「Dropbox」は「~/Dropbox/」として短縮できるため優先度を下げる
     * @returns {Folder|null} 見つかったフォルダー。なければ null
     */
    function findDropboxFolder() {
        var homeFolder = Folder("~");
        if (!homeFolder.exists) {
            return null;
        }

        var entryList = tryGet(function() {
            return homeFolder.getFiles();
        }, []);
        var personalFolder = null;
        var teamFolder = null;

        for (var i = 0; i < entryList.length; i++) {
            var entry = entryList[i];
            if (!(entry instanceof Folder)) {
                continue;
            }

            var entryName = tryGet(function() {
                return decodeURI(String(entry.name));
            }, String(entry.name));
            if (entryName.charAt(0) === ".") {
                continue;
            }
            if (entryName.indexOf("Dropbox") === -1) {
                continue;
            }

            if (entryName === "Dropbox") {
                if (!personalFolder) {
                    personalFolder = entry;
                }
            } else if (!teamFolder) {
                teamFolder = entry;
            }
        }
        return teamFolder ? teamFolder : personalFolder;
    }

    /**
     * チームDropboxの中から、メンバーフォルダー（アカウント名のフォルダー）を探す。
     * 直下のサブフォルダーが1つならそれを、共有フォルダーなどが並んでいて複数あるときは、
     * DROPBOX_SKIP_FOLDERS のフォルダーを含むものを選ぶ
     * @param {Folder} dropboxFolder - Dropboxのフォルダー
     * @returns {Folder|null} メンバーフォルダー。1つに決められないときは null
     */
    function findMemberFolder(dropboxFolder) {
        var entryList = tryGet(function () { return dropboxFolder.getFiles(); }, []);
        var subFolders = [];
        for (var i = 0; i < entryList.length; i++) {
            var entry = entryList[i];
            if (!(entry instanceof Folder)) continue;
            if (tryGet(function () { return decodeURI(String(entry.name)); }, String(entry.name)).charAt(0) === ".") continue;
            subFolders.push(entry);
        }
        if (subFolders.length === 1) return subFolders[0];

        var memberFolder = null;
        for (var j = 0; j < subFolders.length; j++) {
            if (!containsSkippedFolder(subFolders[j])) continue;
            if (memberFolder) return null; /* 候補が複数あるときは決めない / ambiguous */
            memberFolder = subFolders[j];
        }
        return memberFolder;
    }

    /**
     * フォルダーの直下に、DROPBOX_SKIP_FOLDERS のフォルダーがあるか判定する
     * @param {Folder} parentFolder - 調べるフォルダー
     * @returns {boolean} ひとつでもあれば true
     */
    function containsSkippedFolder(parentFolder) {
        for (var i = 0; i < DROPBOX_SKIP_FOLDERS.length; i++) {
            if (new Folder(parentFolder.fsName + "/" + DROPBOX_SKIP_FOLDERS[i]).exists) return true;
        }
        return false;
    }

    /**
     * パス表示で省く、Dropboxまでのプレフィックスを決める。
     * 手動指定が空のときは、ホーム直下の「Dropbox」を含むフォルダーを探す。
     * メンバーフォルダーの外（チームの共有フォルダーなど）も短縮できるよう、長いほうから順に並べる
     * @param {string} manualPath - 手動で指定するパス。空文字なら自動検出
     * @returns {string[]} 末尾に「/」を付けたプレフィックス。見つからない場合は空の配列
     */
    function resolveDropboxPrefixes(manualPath) {
        if (manualPath) {
            return [(manualPath.charAt(manualPath.length - 1) === "/") ? manualPath : manualPath + "/"];
        }

        var dropboxFolder = findDropboxFolder();
        if (!dropboxFolder) return [];

        var memberFolder = findMemberFolder(dropboxFolder);
        var dropboxPrefixes = [dropboxFolder.fsName + "/"];
        if (memberFolder) dropboxPrefixes.unshift(memberFolder.fsName + "/");
        return dropboxPrefixes;
    }

    /**
     * Dropboxのマウントパスからの相対パスから、先頭の共有フォルダー名を省く
     * @param {string} relativePath - マウントパスからの相対パス
     * @returns {string} 共有フォルダー名を省いたパス。該当しなければ元のまま
     */
    function stripSkippedFolders(relativePath) {
        for (var i = 0; i < DROPBOX_SKIP_FOLDERS.length; i++) {
            var skipPrefix = DROPBOX_SKIP_FOLDERS[i] + "/";
            if (relativePath.indexOf(skipPrefix) === 0) return relativePath.substring(skipPrefix.length);
        }
        return relativePath;
    }

    /**
     * Dropbox配下のパスから、Dropboxまでのプレフィックスと共有フォルダー名を省く
     * @param {string} fsPath - 元のパス
     * @returns {string|null} 省いたパス。Dropbox配下でなければ null
     */
    function stripDropboxPrefix(fsPath) {
        for (var i = 0; i < DROPBOX_PREFIXES.length; i++) {
            if (fsPath.indexOf(DROPBOX_PREFIXES[i]) === 0) return stripSkippedFolders(fsPath.substring(DROPBOX_PREFIXES[i].length));
        }
        return null;
    }

    var DROPBOX_PREFIXES = resolveDropboxPrefixes(DROPBOX_MOUNT_PATH);

    /**
     * ホームフォルダー以下のパスを ~ 表記に短縮する
     * @param {string} fsPath - 短縮するパス
     * @returns {string} 短縮したパス。ホーム以下でなければそのまま
     */
    function abbreviateHomePath(fsPath) {
        var homePath = tryGet(function() {
            return Folder("~").fsName;
        }, "");
        if (!homePath) {
            return fsPath;
        }
        if (fsPath === homePath) {
            return "~";
        }
        if (fsPath.indexOf(homePath) === 0) {
            var pathAfterHome = fsPath.substring(homePath.length);
            /* 直後が区切り文字のときだけ短縮（同名の別フォルダーを誤判定しない）/ Abbreviate only on a separator boundary, so a similarly named folder isn't mistaken for the home folder */
            if (pathAfterHome.charAt(0) === "/" || pathAfterHome.charAt(0) === "\\") {
                return "~" + pathAfterHome;
            }
        }
        return fsPath;
    }

    /**
     * 表示用にパスを短縮する。Dropbox配下ならプレフィックスを落とし、そうでなければ ~ 表記にする
     * @param {string} fsPath - 表示するパス
     * @returns {string} 表示用のパス
     */
    function formatDisplayPath(fsPath) {
        if (!fsPath) {
            return fsPath;
        }
        var dropboxPath = stripDropboxPrefix(fsPath);
        if (dropboxPath !== null) {
            return dropboxPath;
        }
        return abbreviateHomePath(fsPath);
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
            title: { ja: "不要な要素を一括削除", en: "Clean Up Documents" }
        },
        panel: {
            target: { ja: "処理対象", en: "Scope" },
            panelItems: { ja: "パネル項目", en: "Panel items" },
            object: { ja: "パス／オブジェクト", en: "Paths / Objects" },
            container: { ja: "グループ／レイヤー", en: "Groups / Layers" },
            guide: { ja: "ガイド", en: "Guides" },
            artboard: { ja: "アートボード", en: "Artboards" }
        },
        radio: {
            frontmostDocument: { ja: "最前面のドキュメント", en: "Frontmost document" },
            allOpenDocuments: { ja: "開いているすべてのドキュメント（%1）", en: "All open documents (%1)" },
            targetFolder: { ja: "フォルダー指定", en: "Folder" },
            targetFolderWithCount: { ja: "フォルダー指定（%1）", en: "Folder (%1)" },
            guidesNone: { ja: "削除しない", en: "Don't delete" },
            clearGuides: { ja: "ガイドを消去（ロック分は残る）", en: "Clear Guides (locked ones remain)" },
            guides: { ja: "すべてのガイド（ロックも解除）", en: "All guides (unlocks everything)" },
            guidesOutsideActiveArtboard: { ja: "アクティブなアートボード以外", en: "Outside the active artboard" }
        },
        checkbox: {
            swatches: { ja: "スウォッチ", en: "Swatches" },
            graphicStyles: { ja: "グラフィックスタイル", en: "Graphic styles" },
            symbols: { ja: "シンボル", en: "Symbols" },
            brushes: { ja: "ブラシ", en: "Brushes" },
            paragraphStyles: { ja: "段落スタイル", en: "Paragraph styles" },
            characterStyles: { ja: "文字スタイル", en: "Character styles" },
            strayPoints: { ja: "孤立点", en: "Stray points" },
            emptyText: { ja: "空のテキスト", en: "Empty text frames" },
            noPaintPath: { ja: "塗りも線もないパス", en: "Paths with no fill or stroke" },
            zeroOpacity: { ja: "不透明度0%のオブジェクト", en: "Objects at 0% opacity" },
            hiddenObjects: { ja: "非表示オブジェクト", en: "Hidden objects" },
            brokenLink: { ja: "リンク切れの配置画像", en: "Broken-link placed images" },
            notes: { ja: "メモ（属性パネル）", en: "Notes" },
            outsideAllArtboards: { ja: "アートボード外のオブジェクト", en: "Objects outside all artboards" },
            outsideActiveArtboard: { ja: "アクティブなアートボード外のオブジェクト", en: "Objects outside the active artboard" },
            emptyGroup: { ja: "空のグループ", en: "Empty groups" },
            emptyLayer: { ja: "空のレイヤー／サブレイヤー", en: "Empty layers / sublayers" },
            artboards: { ja: "空のアートボード", en: "Empty artboards" },
            force: { ja: "使用中のパネル項目も削除", en: "Delete panel items even if in use" }
        },
        fieldLabel: {
            preset: { ja: "セット", en: "Preset" }
        },
        dropdown: {
            presetBasic: { ja: "基本", en: "Default" },
            presetAllOff: { ja: "すべてOFF", en: "All off" },
            presetAllOn: { ja: "すべてON", en: "All on" },
            presetPanelItemsOnly: { ja: "パネル項目のみ", en: "Panel items only" },
            presetCustom: { ja: "カスタム", en: "Custom" }
        },
        status: {
            noFolderChosen: { ja: "（未指定）", en: "(none chosen)" }
        },
        button: {
            chooseFolder: { ja: "指定...", en: "Choose..." },
            cancel: { ja: "キャンセル", en: "Cancel" },
            run: { ja: "実行", en: "Run" }
        },
        result: {
            swatches: { ja: "スウォッチ", en: "Swatches" },
            graphicStyles: { ja: "グラフィックスタイル", en: "Graphic styles" },
            symbols: { ja: "シンボル", en: "Symbols" },
            brushes: { ja: "ブラシ", en: "Brushes" },
            paragraphStyles: { ja: "段落スタイル", en: "Paragraph styles" },
            characterStyles: { ja: "文字スタイル", en: "Character styles" },
            strayPoints: { ja: "孤立点", en: "Stray points" },
            emptyText: { ja: "空のテキスト", en: "Empty text frames" },
            noPaintPath: { ja: "塗りも線もないパス", en: "Paths with no fill or stroke" },
            zeroOpacity: { ja: "不透明度0%のオブジェクト", en: "Objects at 0% opacity" },
            hiddenObjects: { ja: "非表示オブジェクト", en: "Hidden objects" },
            brokenLink: { ja: "リンク切れの配置画像", en: "Broken-link placed images" },
            notes: { ja: "メモ（属性パネル）", en: "Notes" },
            outsideAllArtboards: { ja: "アートボード外のオブジェクト", en: "Objects outside all artboards" },
            outsideActiveArtboard: { ja: "アクティブなアートボード外のオブジェクト", en: "Objects outside the active artboard" },
            emptyGroup: { ja: "空のグループ", en: "Empty groups" },
            clearGuides: { ja: "ガイドを消去（ロック分は残る）", en: "Clear Guides (locked ones remain)" },
            guides: { ja: "すべてのガイド（ロックも解除）", en: "All guides (unlocks everything)" },
            guidesOutsideActiveArtboard: { ja: "アクティブなアートボード以外のガイド", en: "Guides outside the active artboard" },
            emptyLayer: { ja: "空のレイヤー／サブレイヤー", en: "Empty layers / sublayers" },
            artboards: { ja: "空のアートボード", en: "Empty artboards" }
        },
        alert: {
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            done: { ja: "削除が完了しました。", en: "Deletion complete." },
            noTarget: { ja: "削除対象はありませんでした。", en: "No items to delete." },
            actionFailed: {
                ja: "次の項目は「未使用をすべて選択」アクションを実行できず、削除をスキップしました：",
                en: "The following items were skipped because the \"Select All Unused\" action could not be played:"
            },
            folderNotChosen: {
                ja: "対象フォルダーが指定されていません。［指定...］ボタンから選んでください。",
                en: "No target folder is chosen. Pick one with the Choose button."
            },
            folderNoFiles: {
                ja: "指定したフォルダーに .ai ファイルがありません。\n\n%1\n（フォルダー直下の %2 項目を確認しました。サブフォルダーは対象外です）",
                en: "The chosen folder contains no .ai files.\n\n%1\n(%2 item(s) checked directly inside the folder; subfolders are not included.)"
            },
            folderConfirm: {
                ja: "「%2」内の %1 個の .ai ファイルを開いて処理し、上書き保存します。\n\n元のファイルは復元できません。実行しますか？",
                en: "%1 .ai file(s) in \"%2\" will be opened, cleaned, and saved over the originals.\n\nThis cannot be undone. Continue?"
            },
            batchDoneFiles: { ja: "%1 個のファイルを処理しました。", en: "Processed %1 file(s)." },
            batchDoneDocuments: {
                ja: "%1 個のドキュメントを処理しました（保存はしていません）。",
                en: "Processed %1 document(s) (not saved)."
            },
            batchFailed: {
                ja: "次のファイル／ドキュメントは処理できませんでした：",
                en: "The following files/documents could not be processed:"
            },
            batchSkippedOpen: {
                ja: "次のファイルは開いていたため、処理せずにスキップしました（編集中の内容を保護するため）：",
                en: "The following files were skipped because they were already open (to protect unsaved edits):"
            },
            handlerFailed: {
                ja: "次の項目は処理中にエラーが発生したため、一部しか削除できていない可能性があります：",
                en: "The following items hit an error while running and may be only partly cleaned up:"
            }
        },
        prompt: {
            selectFolder: {
                ja: "処理対象の .ai ファイルが入ったフォルダーを選択",
                en: "Choose the folder containing the .ai files to process"
            }
        },
        tooltip: {
            optionClickToggleAll: {
                ja: "option（Alt）＋クリックで、このパネル内のチェックをまとめてON/OFFできます。",
                en: "Option/Alt-click any checkbox to turn every option in this panel on or off."
            },
            preset: {
                ja: "削除対象をまとめて切り替えます。「基本」は初期状態に戻し、「すべてON」はガイドも「すべてのガイド」に、「パネル項目のみ」はパネル項目だけをONにします。手で変えると「カスタム」になります。「使用中のパネル項目も削除」は変わりません。",
                en: "Switches every deletion target at once. Default restores the initial state, All on also picks the all-guides option, and Panel items only leaves just the panel items checked. Changing anything by hand switches this to Custom. The force option is left alone."
            },
            target: {
                ja: "どのドキュメントを処理するかを選びます。",
                en: "Choose which documents to process."
            },
            chooseFolder: {
                ja: "処理対象の .ai ファイルが入ったフォルダーを選びます。サブフォルダーは対象外です。",
                en: "Pick the folder holding the .ai files to process. Subfolders are not included."
            },
            run: {
                ja: "フォルダー指定のときは、各ファイルを上書き保存します。実行前に確認ダイアログが出ます。",
                en: "With the folder scope, every file is saved over the original. A confirmation appears before the run."
            },
            guidesNone: {
                ja: "ガイドには手を触れません。",
                en: "Leaves every guide untouched."
            },
            frontmostDocument: {
                ja: "現在いちばん手前にあるドキュメントだけを処理します。保存はしません。",
                en: "Processes only the frontmost document. Nothing is saved."
            },
            allOpenDocuments: {
                ja: "開いているすべてのドキュメントを処理します。保存はしないので、結果を確認してから保存してください。",
                en: "Processes every open document. Nothing is saved, so review the results before saving."
            },
            targetFolder: {
                ja: "指定したフォルダー直下の .ai ファイルを順に開いて処理し、上書き保存して閉じます。サブフォルダーは対象外です。",
                en: "Opens each .ai file directly inside the chosen folder, cleans it, saves over the original, and closes it. Subfolders are not included."
            },
            swatches: {
                ja: "未使用のスウォッチをアクションで削除します（プロセスカラーも判定）。強制ONで保護対象以外をすべて削除します。空になったスウォッチグループも片付けます。",
                en: "Prunes unused swatches via an action (process colors included). Force mode removes all but protected ones. Swatch groups left empty are cleared out too."
            },
            graphicStyles: {
                ja: "未使用のグラフィックスタイルをアクションで削除します。強制ONで既定（最後の1つ）以外をすべて削除します。",
                en: "Prunes unused graphic styles via an action. Force mode removes all but the default (the last one)."
            },
            symbols: {
                ja: "未使用のシンボルをアクションで削除します。強制ONでは削除できるものをすべて削除します（使用中は Illustrator が削除を拒むため残ります）。",
                en: "Prunes unused symbols via an action. Force mode removes every removable one; symbols still in use are refused by Illustrator and remain."
            },
            brushes: {
                ja: "未使用のブラシをアクションで削除します。強制ONでは使用中・基本ブラシ以外をすべて削除します。",
                en: "Prunes unused brushes via an action. Force mode removes all but in-use and basic brushes."
            },
            strayPoints: {
                ja: "アンカーが1点だけで長さを持たないパス（孤立点）を削除します。",
                en: "Removes stray points (single-anchor paths with no length)."
            },
            emptyText: {
                ja: "文字が入っていない空のテキストを削除します（ポイント文字／塗り・線のないエリア内・パス上文字）。",
                en: "Removes empty text frames (point text, and area/path text whose path has no fill or stroke)."
            },
            noPaintPath: {
                ja: "塗りも線もない（画面に見えない）パスを削除します。ガイドとクリッピングパスは対象外です。",
                en: "Removes paths with no fill and no stroke (invisible). Guides and clipping paths are excluded."
            },
            zeroOpacity: {
                ja: "不透明度が0%（完全に透明）の個々のオブジェクトを削除します（グループ内の項目も対象）。グループ自体に設定した不透明度0%、ガイド、クリッピングパス、コンパウンドパスの構成パスは対象外です。",
                en: "Removes individual objects at 0% opacity (fully transparent), including items inside groups. A group's own 0% opacity, guides, clipping paths, and compound-path members are all excluded."
            },
            hiddenObjects: {
                ja: "非表示（隠した）オブジェクトを削除します。非表示グループはその中身ごと削除されます。",
                en: "Removes hidden objects. A hidden group is removed together with its contents."
            },
            brokenLink: {
                ja: "リンク先ファイルが見つからない配置画像（リンク切れ）を削除します。埋め込み画像や正常なリンクは対象外です。",
                en: "Removes placed images whose linked file is missing (broken links). Embedded images and valid links are kept."
            },
            notes: {
                ja: "属性パネルの「メモ」を削除します（グループ内の項目も対象。オブジェクト自体は残ります）。スクリプトがメモに保存した情報（アウトライン化したテキストの復元用など）も失われます。",
                en: "Deletes the Attributes panel note on each object, including items inside groups; the objects themselves stay. Any data a script keeps in a note, such as what's needed to restore outlined text, is lost too."
            },
            outsideAllArtboards: {
                ja: "どのアートボードにも載っていないオブジェクトを削除します。",
                en: "Removes objects that sit on none of the artboards."
            },
            outsideActiveArtboard: {
                ja: "アクティブなアートボードに載っていないオブジェクトを削除します。",
                en: "Removes objects that do not sit on the active artboard."
            },
            emptyGroup: {
                ja: "中身のない空のグループを削除します。クリップグループは、マスク以外が塗り・線なしのパスだけの場合も対象です。",
                en: "Removes empty groups with no contents. Clip groups also count when their non-mask contents are only paths with no fill or stroke."
            },
            clearGuides: {
                ja: "メニュー「ガイドを消去」を実行します。ロックされたレイヤー上のガイドは残ることがあります（その場合は「すべてのガイド（ロックも解除）」を使用）。",
                en: "Runs the Clear Guides menu command. Guides on locked layers may remain (use \"All guides (unlocks everything)\" for those)."
            },
            guides: {
                ja: "ドキュメント内のすべてのガイドを削除します（ロックされたレイヤー・サブレイヤー・ガイドも一時的に解除）。",
                en: "Removes all guides in the document (temporarily unlocking locked layers, sublayers, and the guides themselves)."
            },
            guidesOutsideActiveArtboard: {
                ja: "アクティブなアートボード上にないガイドを削除し、そのアートボード上のガイドだけを残します。",
                en: "Removes guides that are not on the active artboard, keeping only that artboard's guides."
            },
            emptyLayer: {
                ja: "中身が空のレイヤー／サブレイヤーを再帰的に削除します。ガイドだけが残っているレイヤーは残し、トップレベルは最低1つ残します。",
                en: "Recursively removes empty layers and sublayers. Layers holding only guides are kept, and at least one top-level layer remains."
            },
            paragraphStyles: {
                ja: "使用状況を取得できないため、強制ON時のみ [標準段落スタイル] 以外を削除します。",
                en: "Usage can't be detected, so all but [Normal Paragraph Style] are removed only in force mode."
            },
            characterStyles: {
                ja: "使用状況を取得できないため、強制ON時のみ [標準文字スタイル] 以外を削除します。",
                en: "Usage can't be detected, so all but [Normal Character Style] are removed only in force mode."
            },
            artboards: {
                ja: "アートワークが載っていない空のアートボードを削除します（最低1つは残します）。中身のあるアートボードは削除しません。",
                en: "Removes empty artboards with no artwork (keeps at least one). Artboards holding artwork are never removed."
            },
            force: {
                ja: "パネル項目だけに効きます。OFF では各パネルの「未使用を選択」で未使用のみ削除。ON ではドキュメント内で使用されていても削除し、段落・文字スタイルの削除も有効になります（保護対象・既定は残ります）。シンボルとブラシは使用中だと Illustrator が削除を拒むため残ります。アートボードには影響しません。",
                en: "Applies to panel items only. When off, each panel's Select All Unused prunes unused items. When on, items are removed even when used in the document and paragraph/character style removal is enabled (protected and default items remain). Symbols and brushes still in use are refused by Illustrator and remain. Artboards are unaffected."
            }
        }
    };

    // =========================================
    // メイン処理 / Main
    // =========================================
    (function() {
        /* 種類キーごとの削除処理。handler(doc, force) で件数を返す（force を使わない処理は無視する）
           Handler per type key; handler(doc, force) returns the count (handlers that don't use force ignore it) */
        var TARGET_RUNNERS = {
            swatches: deleteUnusedSwatches,
            graphicStyles: deleteUnusedGraphicStyles,
            symbols: deleteUnusedSymbols,
            brushes: deleteUnusedBrushes,
            paragraphStyles: deleteUnusedParagraphStyles,
            characterStyles: deleteUnusedCharacterStyles,
            strayPoints: deleteStrayPoints,
            emptyText: deleteEmptyTextFrames,
            noPaintPath: deleteUnpaintedPaths,
            zeroOpacity: deleteZeroOpacityObjects,
            hiddenObjects: deleteHiddenObjects,
            brokenLink: deleteBrokenLinkImages,
            notes: clearNotes,
            outsideAllArtboards: deleteObjectsOutsideAllArtboards,
            outsideActiveArtboard: deleteObjectsOutsideActiveArtboard,
            emptyGroup: deleteEmptyGroups,
            clearGuides: clearGuides,
            guides: deleteAllGuides,
            guidesOutsideActiveArtboard: deleteGuidesOutsideActiveArtboard,
            emptyLayer: deleteEmptyLayers,
            artboards: deleteUnusedArtboards
        };

        /* 削除対象プリセットのポップアップ項目。「カスタム」は選ぶものではなく、手でチェックを変えたことを示す状態
           Items in the deletion-target preset popup; Custom isn't meant to be picked, it reports a hand-edited state */
        var PRESET_BASIC = 0;
        var PRESET_ALL_OFF = 1;
        var PRESET_ALL_ON = 2;
        var PRESET_PANEL_ITEMS_ONLY = 3;
        var PRESET_CUSTOM = 4;

        /* 対象の指定方法 / How the target is chosen */
        var TARGET_FRONTMOST = "frontmost";
        var TARGET_ALL_OPEN = "allOpen";
        var TARGET_FOLDER = "folder";

        /* 矩形の重なり判定で「接している」とみなす許容値（pt）。辺に吸着させたガイドやオブジェクトは 1e-12 ほどずれるため
           Tolerance (pt) within which rectangles count as touching; guides and objects snapped to an edge drift by about 1e-12 */
        var RECT_TOUCH_TOLERANCE = 0.001;

        /* ダイアログの構成（トップパネル → サブパネル/チェックボックス）。force はパネル項目パネルの末尾に置く / Dialog layout; the force option sits at the bottom of the panel-items panel */
        var DIALOG_LAYOUT = [{
                row: [{
                        column: [{
                                titleKey: "panel.panelItems",
                                force: true,
                                /* 「パネル項目のみ」プリセットで ON にするパネル / The panel the Panel-items-only preset turns on */
                                panelItemsGroup: true,
                                keys: ["swatches", "symbols", "brushes", "graphicStyles", "paragraphStyles", "characterStyles"]
                            },
                            {
                                titleKey: "panel.container",
                                keys: ["emptyGroup", "emptyLayer"]
                            }
                        ]
                    },
                    {
                        column: [{
                                titleKey: "panel.object",
                                keys: ["strayPoints", "emptyText", "noPaintPath", "zeroOpacity", "hiddenObjects", "brokenLink", "notes"]
                            },
                            {
                                titleKey: "panel.guide",
                                radio: true,
                                noneKey: "guidesNone",
                                /* 「すべてON」プリセットで選ぶ項目 / The option the All-on preset picks */
                                allOnKey: "guides",
                                keys: ["clearGuides", "guides", "guidesOutsideActiveArtboard"]
                            }
                        ]
                    }
                ]
            },
            {
                titleKey: "panel.artboard",
                keys: ["outsideAllArtboards", "outsideActiveArtboard", "artboards"]
            }
        ];

        /* レイアウト順の全キー / Every key in layout order */
        var ALL_KEYS = [];
        /* ラジオで排他選択するパネル（ガイド）の情報。プリセット適用と復元で「削除しない」を含めて明示的に設定するために使う
           The radio-selected panel (guides); presets and restoring need to set its options explicitly, none option included */
        var GUIDE_RADIO_GROUP = null;
        /* 「パネル項目のみ」プリセットで ON にするキーの集合 / The set of keys the Panel-items-only preset turns on */
        var PANEL_ITEM_KEY_SET = {};

        forEachLayoutPanel(DIALOG_LAYOUT, function(panelSpec) {
            ALL_KEYS = ALL_KEYS.concat(panelSpec.keys);
            if (panelSpec.radio && !GUIDE_RADIO_GROUP) {
                GUIDE_RADIO_GROUP = {
                    noneKey: panelSpec.noneKey,
                    allOnKey: panelSpec.allOnKey,
                    keys: panelSpec.keys
                };
            }
            if (panelSpec.panelItemsGroup) {
                for (var i = 0; i < panelSpec.keys.length; i++) {
                    PANEL_ITEM_KEY_SET[panelSpec.keys[i]] = true;
                }
            }
        });

        /* 空グループ・空レイヤーの掃除は他の削除の後に回す（他の削除で空になった親も同じ実行で消せるように）/ Run container cleanup after the other deletions so parents emptied by them are removed in the same pass */
        var CONTAINER_CLEANUP_KEYS = {
            emptyGroup: true,
            emptyLayer: true
        };
        /* メモの削除はオブジェクトを残すので、さらに最後に回す（あとで削除されるオブジェクトを件数に含めないように）
           Note removal keeps the objects, so it runs at the very end; objects deleted afterwards would otherwise inflate its count */
        var FINAL_KEYS = {
            notes: true
        };
        var EXECUTION_KEYS = (function(layoutOrderedKeys) {
            var earlierKeys = [];
            var containerCleanupKeys = [];
            var finalKeys = [];
            for (var i = 0; i < layoutOrderedKeys.length; i++) {
                var optionKey = layoutOrderedKeys[i];
                if (FINAL_KEYS[optionKey]) {
                    finalKeys.push(optionKey);
                } else if (CONTAINER_CLEANUP_KEYS[optionKey]) {
                    containerCleanupKeys.push(optionKey);
                } else {
                    earlierKeys.push(optionKey);
                }
            }
            return earlierKeys.concat(containerCleanupKeys, finalKeys);
        })(ALL_KEYS);

        /* 削除対象を選ぶダイアログを表示 / Show the dialog for choosing what to delete */
        var dialogChoices = showDeleteDialog();
        if (!dialogChoices) {
            return;
        }

        /* アクションの再生に失敗した種類キー。完了メッセージで「未使用0件」と区別して警告する / Type keys whose action failed to play; warned in the summary so they aren't mistaken for a genuine zero */
        var actionFailureKeys = [];
        /* 処理中に例外が出た種類キー。残りの種類は続けて実行し、完了メッセージで警告する / Type keys whose handler threw; the remaining types still run and the summary warns about these */
        var handlerFailureKeys = [];

        /* 対象の指定方法に応じて実行 / Run according to the chosen target */
        if (dialogChoices.targetMode === TARGET_FOLDER) {
            runFolderBatch(dialogChoices.targetFolder, dialogChoices);
        } else if (dialogChoices.targetMode === TARGET_ALL_OPEN) {
            runOpenDocumentsBatch(dialogChoices);
        } else {
            runFrontmostDocument(dialogChoices);
        }

        /**
         * レイアウト定義を順に辿り、パネル1枚ぶんの定義（row / column 以外のノード）ごとに関数を呼ぶ
         * @param {Object[]} layoutNodes - レイアウト定義の配列
         * @param {Function} visitPanel - パネルの定義を受け取る関数
         * @returns {void}
         */
        function forEachLayoutPanel(layoutNodes, visitPanel) {
            for (var i = 0; i < layoutNodes.length; i++) {
                var layoutNode = layoutNodes[i];
                if (layoutNode.row) {
                    forEachLayoutPanel(layoutNode.row, visitPanel);
                } else if (layoutNode.column) {
                    forEachLayoutPanel(layoutNode.column, visitPanel);
                } else {
                    visitPanel(layoutNode);
                }
            }
        }

        // ==================================================
        // 実行 / Execution
        // ==================================================

        /**
         * 1ドキュメントに対して選択された種類をすべて実行し、種類キーごとの件数を返す（実行順は EXECUTION_KEYS）
         * @param {Document} targetDoc - 処理するドキュメント
         * @param {Object} choices - ダイアログの選択結果
         * @returns {Object} 種類キーごとの削除件数
         */
        function runCleanup(targetDoc, choices) {
            /* アクションとメニューコマンドは最前面のドキュメントに効くため、対象を必ず前面にする
               Actions and menu commands act on the frontmost document, so bring the target forward first */
            app.activeDocument = targetDoc;

            var deletedCounts = {};
            for (var i = 0; i < EXECUTION_KEYS.length; i++) {
                var optionKey = EXECUTION_KEYS[i];
                if (!choices[optionKey]) {
                    continue;
                }
                /* 1種類が例外を出しても残りの種類は続ける / One type throwing must not stop the remaining types */
                try {
                    deletedCounts[optionKey] = TARGET_RUNNERS[optionKey](targetDoc, choices.force);
                } catch (e) {
                    $.writeln("runCleanup(" + optionKey + "): " + e);
                    addUniqueKey(handlerFailureKeys, optionKey);
                }
            }
            return deletedCounts;
        }

        /**
         * 配列にまだ無ければキーを足す（一括処理でファイルごとに同じ失敗が起きても1回だけ控える）
         * @param {string[]} keyList - キーの配列（書き換える）
         * @param {string} optionKey - 足すキー
         * @returns {void}
         */
        function addUniqueKey(keyList, optionKey) {
            for (var i = 0; i < keyList.length; i++) {
                if (keyList[i] === optionKey) {
                    return;
                }
            }
            keyList.push(optionKey);
        }

        /**
         * 最前面のドキュメントだけを処理する（保存はしない）
         * @param {Object} choices - ダイアログの選択結果
         * @returns {void}
         */
        function runFrontmostDocument(choices) {
            if (app.documents.length === 0) {
                alert(getLabel('alert.noDocument'));
                return;
            }

            var deletedCounts = runCleanup(app.activeDocument, choices);
            app.redraw();
            alert(buildSingleResultMessage(deletedCounts, choices));
        }

        /**
         * 開いているすべてのドキュメントを処理する（保存はしない）
         * @param {Object} choices - ダイアログの選択結果
         * @returns {void}
         */
        function runOpenDocumentsBatch(choices) {
            if (app.documents.length === 0) {
                alert(getLabel('alert.noDocument'));
                return;
            }

            /* 処理中にアクティブドキュメントが切り替わるため、参照を先に控える / The active document changes while running, so snapshot the references first */
            var targetDocs = [];
            for (var i = 0; i < app.documents.length; i++) {
                targetDocs.push(app.documents[i]);
            }
            var originallyActiveDoc = app.activeDocument;

            var deletedTotals = {};
            var processedCount = 0;
            var failedNames = [];
            for (var j = 0; j < targetDocs.length; j++) {
                try {
                    addCounts(deletedTotals, runCleanup(targetDocs[j], choices));
                    processedCount++;
                } catch (e) {
                    failedNames.push(getDocumentName(targetDocs[j]));
                }
            }

            /* 元の作業ドキュメントを前面に戻す / Bring the originally active document back to the front */
            try {
                app.activeDocument = originallyActiveDoc;
            } catch (e2) {
                /* 閉じられていた場合などは無視 / Ignore when it is no longer available */
            }
            app.redraw();

            alert(getLabel('alert.batchDoneDocuments', [processedCount]) + "\n\n" +
                buildBatchResultMessage(deletedTotals, choices, failedNames, []));
        }

        /**
         * 指定フォルダー直下の .ai ファイルを順に開いて処理し、上書き保存して閉じる
         * @param {Folder} targetFolder - 対象フォルダー
         * @param {Object} choices - ダイアログの選択結果
         * @returns {void}
         */
        function runFolderBatch(targetFolder, choices) {
            var aiFiles = collectAiFiles(targetFolder);
            if (aiFiles.length === 0) {
                /* 対象フォルダーと走査した項目数を出して、フォルダー違いと絞り込み漏れを切り分けられるようにする
                   Report the folder and how many entries were scanned, so a wrong folder can be told apart from a filtering problem */
                alert(getLabel('alert.folderNoFiles', [formatDisplayPath(targetFolder.fsName), targetFolder.getFiles().length]));
                return;
            }

            /* 元ファイルを上書きして元に戻せないため、実行前に必ず確認する / The originals are overwritten irreversibly, so always confirm first */
            if (!confirm(getLabel('alert.folderConfirm', [aiFiles.length, targetFolder.fsName]), true)) {
                return;
            }

            /* 一括処理中はフォント欠落などのダイアログで止まらないようにする / Keep blocking dialogs (missing fonts, etc.) out of the way during the batch */
            var originalInteractionLevel = app.userInteractionLevel;
            app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;

            var deletedTotals = {};
            var processedCount = 0;
            var failedNames = [];
            var alreadyOpenNames = [];
            try {
                for (var i = 0; i < aiFiles.length; i++) {
                    var openedDoc = null;
                    try {
                        /* すでに開いているファイルは app.open() で手前に来るだけで、ドキュメントの数が増えない。
                           編集中の内容を上書き保存したり、失敗時に破棄したりしないよう、閉じずにスキップする
                           (パス文字列の比較は日本語パスの NFD/NFC 違いで外れるので使わない)
                           An already-open file only comes to the front, so the document count stays the same. Skip it without
                           closing, so the user's unsaved edits are neither saved over the file nor discarded on failure
                           (path comparison is avoided because NFD/NFC differences in Japanese paths make it miss) */
                        var documentCountBefore = app.documents.length;
                        var fileDoc = app.open(aiFiles[i]);
                        if (app.documents.length === documentCountBefore) {
                            alreadyOpenNames.push(getEntryName(aiFiles[i]));
                            continue;
                        }
                        openedDoc = fileDoc;
                        /* 保存に失敗した変更は破棄されるので、集計への加算は上書き保存が終わってから
                           Changes are discarded when the save fails, so only fold the counts in once the file is safely saved */
                        var fileCounts = runCleanup(openedDoc, choices);
                        openedDoc.close(SaveOptions.SAVECHANGES);
                        openedDoc = null;
                        addCounts(deletedTotals, fileCounts);
                        processedCount++;
                    } catch (e) {
                        failedNames.push(getEntryName(aiFiles[i]));
                        /* 失敗したファイルは保存せずに閉じ、壊れた状態を書き戻さない / Close a failed file without saving so a broken state isn't written back */
                        if (openedDoc !== null) {
                            try {
                                openedDoc.close(SaveOptions.DONOTSAVECHANGES);
                            } catch (e2) {
                                /* 閉じられない場合は無視 / Ignore when it can't be closed */
                            }
                        }
                    }
                }
            } finally {
                /* 例外時もユーザー操作レベルを必ず元に戻す / Always restore the interaction level, even on error */
                app.userInteractionLevel = originalInteractionLevel;
            }

            alert(getLabel('alert.batchDoneFiles', [processedCount]) + "\n\n" +
                buildBatchResultMessage(deletedTotals, choices, failedNames, alreadyOpenNames));
        }

        /**
         * ファイル名を取得する。displayName は OS の表示名なので拡張子の判定には使わず、実ファイル名の name を復号して使う
         * @param {File} fileEntry - ファイル
         * @returns {string} 復号したファイル名
         */
        function getEntryName(fileEntry) {
            return decodeURI(fileEntry.name);
        }

        /**
         * フォルダー直下の .ai ファイルを名前順に集める（サブフォルダー・不可視ファイルは対象外）
         * @param {Folder} targetFolder - 対象フォルダー
         * @returns {File[]} .ai ファイルの配列
         */
        function collectAiFiles(targetFolder) {
            var folderEntries = targetFolder.getFiles();
            var foundFiles = [];
            /* 並べ替えは「名前＋\u0001＋元の添字」のキーを引数なしの sort() で並べる。比較関数つきの sort() は ExtendScript では遅く、並びが狂うこともある
               Sort "name + \u0001 + original index" keys with an argument-less sort(); a comparator sort() is slow in ExtendScript and can misorder */
            var sortKeys = [];
            for (var i = 0; i < folderEntries.length; i++) {
                var entry = folderEntries[i];
                /* サブフォルダーを除く（File 判定ではなく Folder 判定にして、取りこぼしを防ぐ）/ Exclude subfolders; testing for Folder rather than File avoids dropping everything if the check misbehaves */
                if (entry instanceof Folder) {
                    continue;
                }
                var entryName = getEntryName(entry);
                /* 不可視ファイルは対象外 / Skip invisible files */
                if (entryName.charAt(0) === ".") {
                    continue;
                }
                if (entryName.length > 3 && entryName.substring(entryName.length - 3).toLowerCase() === ".ai") {
                    sortKeys.push(entryName + "\u0001" + foundFiles.length);
                    foundFiles.push(entry);
                }
            }
            sortKeys.sort();
            var aiFiles = [];
            for (var j = 0; j < sortKeys.length; j++) {
                aiFiles.push(foundFiles[Number(sortKeys[j].substring(sortKeys[j].lastIndexOf("\u0001") + 1))]);
            }
            return aiFiles;
        }

        /**
         * 件数の集計に1ドキュメントぶんの結果を足し込む
         * @param {Object} deletedTotals - 種類キーごとの合計（書き換える）
         * @param {Object} deletedCounts - 1ドキュメントぶんの件数
         * @returns {void}
         */
        function addCounts(deletedTotals, deletedCounts) {
            for (var i = 0; i < ALL_KEYS.length; i++) {
                var optionKey = ALL_KEYS[i];
                if (deletedCounts[optionKey] > 0) {
                    deletedTotals[optionKey] = (deletedTotals[optionKey] || 0) + deletedCounts[optionKey];
                }
            }
        }

        /**
         * ドキュメント名を取得する（取得できない場合は空文字）
         * @param {Document} targetDoc - ドキュメント
         * @returns {string} ドキュメント名
         */
        function getDocumentName(targetDoc) {
            try {
                return targetDoc.name;
            } catch (e) {
                return "";
            }
        }

        // ==================================================
        // 結果メッセージ / Result message
        // ==================================================

        /**
         * 集計1行を組み立てる（日本語は「件」を付ける）
         * @param {string} labelPath - 種類名のラベルのパス
         * @param {number} deletedCount - 件数
         * @returns {string} 改行付きの1行
         */
        function formatResultLine(labelPath, deletedCount) {
            return labelValueText(labelPath, deletedCount + (uiLang === "ja" ? " 件" : "")) + "\n";
        }

        /**
         * 種類ごとの削除件数を行にまとめる（0件の種類は省略）
         * @param {Object} deletedCounts - 種類キーごとの件数
         * @param {Object} choices - ダイアログの選択結果
         * @returns {string} 件数の行。1件もなければ空文字
         */
        function buildCountLines(deletedCounts, choices) {
            var countLines = "";
            for (var i = 0; i < ALL_KEYS.length; i++) {
                var optionKey = ALL_KEYS[i];
                if (choices[optionKey] && deletedCounts[optionKey] > 0) {
                    countLines += formatResultLine('result.' + optionKey, deletedCounts[optionKey]);
                }
            }
            return countLines;
        }

        /**
         * 見出しと項目名の一覧を組み立てる
         * @param {string} headingPath - 見出しのラベルのパス
         * @param {string[]} itemNames - 並べる項目名
         * @returns {string} 一覧のテキスト。該当なしなら空文字
         */
        function buildNoticeLines(headingPath, itemNames) {
            if (itemNames.length === 0) {
                return "";
            }
            var noticeLines = "\n" + getLabel(headingPath) + "\n";
            for (var i = 0; i < itemNames.length; i++) {
                noticeLines += "- " + itemNames[i] + "\n";
            }
            return noticeLines;
        }

        /**
         * アクションを再生できなかった種類の一覧を組み立てる（0件ではなく失敗として明示する）
         * @returns {string} 一覧のテキスト。該当なしなら空文字
         */
        function buildActionFailureLines() {
            return buildNoticeLines('alert.actionFailed', getResultLabels(actionFailureKeys)) +
                buildNoticeLines('alert.handlerFailed', getResultLabels(handlerFailureKeys));
        }

        /**
         * 種類キーを結果表示用の種類名にする
         * @param {string[]} optionKeys - 種類キーの配列
         * @returns {string[]} 種類名の配列
         */
        function getResultLabels(optionKeys) {
            var typeNames = [];
            for (var i = 0; i < optionKeys.length; i++) {
                typeNames.push(getLabel('result.' + optionKeys[i]));
            }
            return typeNames;
        }

        /**
         * 単一ドキュメント用の完了メッセージを組み立てる
         * @param {Object} deletedCounts - 種類キーごとの件数
         * @param {Object} choices - ダイアログの選択結果
         * @returns {string} 完了メッセージ
         */
        function buildSingleResultMessage(deletedCounts, choices) {
            var countLines = buildCountLines(deletedCounts, choices);
            /* 1件も削除されなければ「対象なし」だけ表示 / If nothing was deleted, show only the no-target message */
            var message = (countLines === "") ? getLabel('alert.noTarget') : getLabel('alert.done') + "\n\n" + countLines;
            return message + buildActionFailureLines();
        }

        /**
         * 一括処理用の完了メッセージを組み立てる（合計件数と、処理できなかった・スキップしたファイル名）
         * @param {Object} deletedTotals - 種類キーごとの合計
         * @param {Object} choices - ダイアログの選択結果
         * @param {string[]} failedNames - 処理できなかったファイル／ドキュメント名
         * @param {string[]} alreadyOpenNames - 開いていたためスキップしたファイル名
         * @returns {string} 完了メッセージ
         */
        function buildBatchResultMessage(deletedTotals, choices, failedNames, alreadyOpenNames) {
            var countLines = buildCountLines(deletedTotals, choices);
            var message = (countLines === "") ? getLabel('alert.noTarget') : countLines;
            return message + buildActionFailureLines() + buildNoticeLines('alert.batchFailed', failedNames) +
                buildNoticeLines('alert.batchSkippedOpen', alreadyOpenNames);
        }

        // ==================================================
        // ダイアログ生成 / Build the dialog
        // ==================================================

        /**
         * 削除対象を選択するダイアログを表示し、選択結果を返す
         * @returns {Object|null} 対象の指定と各項目の選択状態。キャンセル時は null
         */
        function showDeleteDialog() {
            var cleanerDialog = new Window("dialog", getLabel('dialog.title'));
            setupWindow(cleanerDialog);

            var targetControls = buildTargetPanel(cleanerDialog);
            var optionState = buildOptionPanels(cleanerDialog);

            /* ボタンエリア：左に削除対象プリセット、右にキャンセル・実行 / Button row: target preset on the left, Cancel / Run on the right */
            var buttonRow = addButtonRow(cleanerDialog);
            addPresetDropdown(buttonRow.leftGroup, optionState);
            var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel('button.cancel'), {
                name: "cancel"
            });
            var btnRun = buttonRow.rightGroup.add("button", undefined, getLabel('button.run'), {
                name: "ok"
            });
            btnRun.helpTip = getLabel('tooltip.run');

            /* フォルダー未指定のまま実行させない（onClick を付けたので明示的に閉じる）
               Don't let the run start without a folder; onClick replaces the default close, so close explicitly */
            btnRun.onClick = function() {
                if (targetControls.folderRadio.value && targetControls.selectedFolder === null) {
                    alert(getLabel('alert.folderNotChosen'));
                    return;
                }
                cleanerDialog.close(1);
            };

            restoreSessionChoices(targetControls, optionState);
            /* 復元後の状態に合わせてプリセット表示を決める / Pick the preset display that matches the restored state */
            refreshPresetSelection(optionState);

            alignRightOnlyButtonRow(buttonRow);
            addVersionFooter(cleanerDialog);
            prepareDialogWindow(cleanerDialog, SCRIPT_NAME);
            if (cleanerDialog.show() !== 1) {
                return null;
            }

            var choices = readDialogChoices(targetControls, optionState);

            /* 次回の起動で再現できるようセッションに控える。Folder オブジェクトは持ち越さず、パス文字列だけを残す
               Stash it in the session for the next run; the Folder object is dropped and only its path is kept */
            settingsStore.save({
                choices: copyChoicesForSession(choices),
                folderPath: targetControls.selectedFolder ? targetControls.selectedFolder.fsName : null
            });

            return choices;
        }

        /**
         * 最上部の「処理対象」パネル（最前面／すべて開いている／フォルダー指定）を作る
         * @param {Window} parentDialog - 親ダイアログ
         * @returns {Object} ラジオ・選択中のフォルダー・操作関数をまとめたオブジェクト
         */
        function buildTargetPanel(parentDialog) {
            var targetPanel = parentDialog.add("panel", undefined, getLabel('panel.target'));
            setupPanel(targetPanel, 6);
            targetPanel.helpTip = getLabel('tooltip.target');

            var openDocumentCount = app.documents.length;

            var frontmostRadio = targetPanel.add("radiobutton", undefined, getLabel('radio.frontmostDocument'));
            frontmostRadio.helpTip = getLabel('tooltip.frontmostDocument');
            /* ドキュメントが1つも開いていなければ選べない / Not selectable when no document is open */
            frontmostRadio.enabled = (openDocumentCount > 0);

            /* 対象になるドキュメント数をラベルに添える / Show how many documents the option covers */
            var allOpenRadio = targetPanel.add("radiobutton", undefined,
                getLabel('radio.allOpenDocuments', [openDocumentCount]));
            allOpenRadio.helpTip = getLabel('tooltip.allOpenDocuments');
            /* 1つ以下のときは「最前面のドキュメント」と変わらないのでディム表示 / Dimmed at one document or fewer, where it would do the same as the frontmost option */
            allOpenRadio.enabled = (openDocumentCount > 1);

            /* フォルダー指定はラジオと［指定］ボタンを1行に並べる / The folder option puts the radio and the Choose button on one row */
            var folderRow = targetPanel.add("group");
            folderRow.orientation = "row";
            folderRow.alignment = ["fill", "top"];
            folderRow.alignChildren = ["left", "center"];
            folderRow.spacing = 8;

            var folderRadio = folderRow.add("radiobutton", undefined, getLabel('radio.targetFolder'));
            folderRadio.helpTip = getLabel('tooltip.targetFolder');
            /* ラジオも生成後に伸びないので、件数を付けた状態の幅を先に確保する / A radiobutton doesn't grow after creation either, so reserve the width the counted label needs */
            folderRadio.preferredSize.width = FOLDER_RADIO_WIDTH;
            var btnChooseFolder = folderRow.add("button", undefined, getLabel('button.chooseFolder'));
            btnChooseFolder.helpTip = getLabel('tooltip.chooseFolder');

            /* 選択中のパスは次の行に、ラジオのラベル位置に合わせて字下げして表示 / The chosen path goes on the next line, indented to line up with the radio's label */
            var folderPathRow = targetPanel.add("group");
            folderPathRow.orientation = "row";
            folderPathRow.alignment = ["fill", "top"];
            folderPathRow.alignChildren = ["left", "center"];
            folderPathRow.margins = [FOLDER_PATH_INDENT, 0, 0, 0];

            /* statictext は生成後に伸びないので、長いパスを収める幅を先に確保する / A statictext never grows after creation, so reserve enough width for a long path up front */
            var folderPathText = folderPathRow.add("statictext", undefined, getLabel('status.noFolderChosen'), {
                truncate: "middle"
            });
            folderPathText.preferredSize.width = FOLDER_PATH_WIDTH;
            folderPathText.alignment = ["fill", "center"];

            var targetControls = {
                frontmostRadio: frontmostRadio,
                allOpenRadio: allOpenRadio,
                folderRadio: folderRadio,
                /* 選んだフォルダー（未指定なら null）/ The chosen folder (null when none) */
                selectedFolder: null,
                selectRadio: selectTargetRadio,
                applyChosenFolder: applyChosenFolder
            };

            /* 3つのラジオのうち1つだけを選択状態にする。フォルダー指定だけ横並び用の別グループにいて ScriptUI の自動排他が効かないため手動で揃える
               Select exactly one of the three radios by hand: the folder radio sits in its own row group, so ScriptUI won't treat the three as one exclusive set */
            function selectTargetRadio(chosenRadio) {
                frontmostRadio.value = (chosenRadio === frontmostRadio);
                allOpenRadio.value = (chosenRadio === allOpenRadio);
                folderRadio.value = (chosenRadio === folderRadio);
            }

            /* 使えないラジオは選ばない。ドキュメントが1つも開いていなければフォルダー指定から始める
               Never land on a disabled radio; with no document open, start on the folder option */
            function selectDefaultTargetRadio() {
                selectTargetRadio(frontmostRadio.enabled ? frontmostRadio : folderRadio);
            }

            /* 選んだフォルダーを保持して表示に反映する（選択ダイアログ経由でもセッション復元でも通る）
               Hold the chosen folder and reflect it in the display; used both by the picker and by the session restore */
            function applyChosenFolder(chosenFolder) {
                targetControls.selectedFolder = chosenFolder;
                /* 表示は Dropbox 配下ならプレフィックスを落とし、そうでなければ ~ に短縮。幅に収まらないぶんは中央が省略されるため、末尾のフォルダー名は残る
                   Drop the Dropbox prefix when it applies, otherwise show the ~ form; middle truncation keeps the trailing folder name readable */
                folderPathText.text = formatDisplayPath(chosenFolder.fsName);
                folderPathText.helpTip = chosenFolder.fsName;
                /* 処理対象になる .ai ファイル数をラベルに添える（0件なら実行前に気づける）/ Show how many .ai files the run will cover, so a zero is obvious before running */
                folderRadio.text = getLabel('radio.targetFolderWithCount', [collectAiFiles(chosenFolder).length]);
            }

            /* フォルダー選択ダイアログを開き、選んだフォルダーを表示に反映する（キャンセル時は false）
               Open the folder picker and reflect the choice in the display; returns false when cancelled */
            function chooseTargetFolder() {
                var chosenFolder = Folder.selectDialog(getLabel('prompt.selectFolder'), targetControls.selectedFolder);
                if (!chosenFolder) {
                    return false;
                }
                applyChosenFolder(chosenFolder);
                return true;
            }

            selectDefaultTargetRadio();

            frontmostRadio.onClick = function() {
                selectTargetRadio(frontmostRadio);
            };

            allOpenRadio.onClick = function() {
                selectTargetRadio(allOpenRadio);
            };

            btnChooseFolder.onClick = function() {
                /* ［指定］を押したらフォルダー指定モードに切り替える / Pressing Choose switches the target to folder mode */
                if (chooseTargetFolder()) {
                    selectTargetRadio(folderRadio);
                }
            };

            folderRadio.onClick = function() {
                /* 未指定のままフォルダー指定を選んだら、その場で選択させる。キャンセル時はディム表示のラジオに戻さない
                   Picking folder mode with nothing chosen opens the picker right away; cancelling must not land on a dimmed radio */
                if (targetControls.selectedFolder === null && !chooseTargetFolder()) {
                    selectDefaultTargetRadio();
                    return;
                }
                selectTargetRadio(folderRadio);
            };

            return targetControls;
        }

        /**
         * レイアウト定義どおりに削除対象のパネル・サブパネル・チェックボックス／ラジオを作る
         * @param {Window} parentDialog - 親ダイアログ
         * @returns {Object} 項目のコントロールとプリセットの状態をまとめたオブジェクト
         */
        function buildOptionPanels(parentDialog) {
            var optionState = {
                /* 種類キー → チェックボックス／ラジオ / Type key -> checkbox or radio */
                optionControls: {},
                /* プリセットが値を書き込むチェックボックスの一覧。{ checkbox, key, initialValue } の組で持ち、
                   ScriptUI ウィジェットに独自プロパティを生やさない。強制オプションは含めない（ガイドのラジオは GUIDE_RADIO_GROUP 経由）
                   The checkboxes a preset writes to, held as { checkbox, key, initialValue } records rather than as custom
                   properties on the ScriptUI widgets; the force option is never included (guide radios go through GUIDE_RADIO_GROUP) */
                checkboxEntries: [],
                forceCheckbox: null,
                presetDropdown: null,
                /* 表示を合わせ直している最中かどうか。ScriptUI は selection への代入でも onChange を呼ぶため、
                   そのままだと手で変えた直後にプリセットが再適用されてしまう
                   Whether the display is being resynced; ScriptUI fires onChange on assignment to selection too,
                   which would otherwise re-apply the preset right after a hand-made change */
                isSyncingPreset: false
            };

            /* 手で選択を変えたらプリセット表示を今の状態に合わせ直す（多くは「カスタム」になる）
               After a hand-made change, resync the preset display with the current state (usually landing on Custom) */
            function onManualChange() {
                refreshPresetSelection(optionState);
            }

            for (var i = 0; i < DIALOG_LAYOUT.length; i++) {
                var layoutNode = DIALOG_LAYOUT[i];
                if (layoutNode.row) {
                    /* 複数パネルを横並び / Lay multiple panels side by side */
                    var panelRow = parentDialog.add("group");
                    panelRow.orientation = "row";
                    panelRow.alignChildren = ["fill", "top"];
                    panelRow.alignment = "fill";
                    panelRow.spacing = COLUMN_SPACING;
                    for (var j = 0; j < layoutNode.row.length; j++) {
                        buildPanelNode(panelRow, layoutNode.row[j], optionState, onManualChange);
                    }
                } else {
                    buildPanelNode(parentDialog, layoutNode, optionState, onManualChange);
                }
            }
            return optionState;
        }

        /**
         * レイアウト定義1件ぶんのパネルを親コンテナに作る
         * @param {Object} parentContainer - 親のダイアログまたはグループ
         * @param {Object} layoutNode - レイアウト定義のノード
         * @param {Object} optionState - buildOptionPanels() の状態（書き換える）
         * @param {Function} onManualChange - 手で変えたときに呼ぶ関数
         * @returns {void}
         */
        function buildPanelNode(parentContainer, layoutNode, optionState, onManualChange) {
            /* column ノードは複数パネルを縦積みするグループ / A column node stacks several panels vertically */
            if (layoutNode.column) {
                var panelStack = parentContainer.add("group");
                panelStack.orientation = "column";
                panelStack.alignChildren = ["fill", "top"];
                panelStack.alignment = "fill";
                panelStack.spacing = WINDOW_SPACING;
                for (var k = 0; k < layoutNode.column.length; k++) {
                    buildPanelNode(panelStack, layoutNode.column[k], optionState, onManualChange);
                }
                return;
            }

            var sectionPanel = parentContainer.add("panel", undefined, getLabel(layoutNode.titleKey));
            setupPanel(sectionPanel, 6);
            if (layoutNode.radio) {
                addRadioGroup(sectionPanel, layoutNode, optionState.optionControls, onManualChange);
            } else {
                /* option＋クリックの一括切り替えが効くのはチェックボックスのパネルだけ / Only checkbox panels support the option-click bulk toggle */
                sectionPanel.helpTip = getLabel('tooltip.optionClickToggleAll');
                optionState.checkboxEntries = optionState.checkboxEntries.concat(
                    addCheckboxes(sectionPanel, layoutNode.keys, optionState.optionControls, onManualChange));
            }

            /* 強制オプションは対象パネル（パネル項目）の末尾に追加 / The force option sits at the bottom of its panel (panel items) */
            if (layoutNode.force) {
                optionState.forceCheckbox = addForceCheckbox(sectionPanel);
            }
        }

        /**
         * 区切り線と「使用中のパネル項目も削除」のチェックボックスをパネルの末尾に追加する
         * @param {Panel} sectionPanel - 追加先のパネル
         * @returns {Checkbox} 追加したチェックボックス
         */
        function addForceCheckbox(sectionPanel) {
            /* 使用中削除オプションの上に区切り線。上下の余白は区切り線側にまとめて持たせる / Divider above the force option; the space above and below it belongs to the divider */
            var forceDividerWrap = sectionPanel.add("group");
            forceDividerWrap.orientation = "column";
            forceDividerWrap.alignChildren = ["fill", "top"];
            forceDividerWrap.alignment = ["fill", "top"];
            forceDividerWrap.margins = [0, FORCE_DIVIDER_MARGIN, 0, FORCE_DIVIDER_MARGIN];
            forceDividerWrap.spacing = 0;
            var forceDivider = forceDividerWrap.add("panel");
            forceDivider.alignment = ["fill", "top"];
            forceDivider.minimumSize.height = forceDivider.maximumSize.height = 1;

            var forceGroup = sectionPanel.add("group");
            forceGroup.orientation = "column";
            forceGroup.alignChildren = ["left", "top"];
            forceGroup.alignment = "left";
            forceGroup.margins = [0, 0, 0, 0];
            var forceCheckbox = forceGroup.add("checkbox", undefined, getLabel('checkbox.force'));
            forceCheckbox.value = false;
            forceCheckbox.helpTip = getLabel('tooltip.force');
            return forceCheckbox;
        }

        /**
         * 削除対象プリセットのラベルとドロップダウンを追加する
         * @param {Group} parentGroup - 追加先（ボタンエリアの左側）
         * @param {Object} optionState - buildOptionPanels() の戻り値（presetDropdown を書き込む）
         * @returns {void}
         */
        function addPresetDropdown(parentGroup, optionState) {
            parentGroup.add("statictext", undefined, getLabel('fieldLabel.preset'));
            var presetDropdown = parentGroup.add("dropdownlist", undefined, [
                getLabel('dropdown.presetBasic'),
                getLabel('dropdown.presetAllOff'),
                getLabel('dropdown.presetAllOn'),
                getLabel('dropdown.presetPanelItemsOnly'),
                getLabel('dropdown.presetCustom')
            ]);
            presetDropdown.helpTip = getLabel('tooltip.preset');
            presetDropdown.preferredSize.width = PRESET_DROPDOWN_WIDTH;
            /* 初期状態は「基本」そのもの / The initial state is exactly the Default preset */
            presetDropdown.selection = PRESET_BASIC;
            presetDropdown.onChange = function() {
                /* 表示を合わせ直しただけの代入では、プリセットを適用し直さない / An assignment that only resyncs the display must not re-apply the preset */
                if (optionState.isSyncingPreset) {
                    return;
                }
                if (this.selection) {
                    applyCheckboxPreset(optionState.checkboxEntries, optionState.optionControls, this.selection.index);
                }
            };
            optionState.presetDropdown = presetDropdown;
        }

        /**
         * 手で選択を変えたあと、プリセット表示を今の状態に合わせ直す（多くは「カスタム」になる）
         * @param {Object} optionState - buildOptionPanels() の戻り値
         * @returns {void}
         */
        function refreshPresetSelection(optionState) {
            if (!optionState.presetDropdown) {
                return;
            }
            optionState.isSyncingPreset = true;
            try {
                optionState.presetDropdown.selection = detectPreset(optionState.checkboxEntries, optionState.optionControls);
            } finally {
                optionState.isSyncingPreset = false;
            }
        }

        /**
         * 前回の選択をセッションから復元する（記憶がなければ何もしない）
         * @param {Object} targetControls - buildTargetPanel() の戻り値
         * @param {Object} optionState - buildOptionPanels() の戻り値
         * @returns {void}
         */
        function restoreSessionChoices(targetControls, optionState) {
            var sessionState = settingsStore.load(DEFAULT_SESSION_STATE);
            var savedChoices = sessionState.choices;
            if (!savedChoices) {
                return;
            }

            /* チェックボックス（ガイドのラジオはこの後まとめて設定する）/ Checkboxes; the guide radios are set together below */
            var checkboxEntries = optionState.checkboxEntries;
            for (var i = 0; i < checkboxEntries.length; i++) {
                checkboxEntries[i].checkbox.value = (savedChoices[checkboxEntries[i].key] === true);
            }

            /* ガイドは1つだけONにする / Exactly one guide option is on */
            if (GUIDE_RADIO_GROUP) {
                var chosenGuideKey = null;
                for (var j = 0; j < GUIDE_RADIO_GROUP.keys.length; j++) {
                    if (savedChoices[GUIDE_RADIO_GROUP.keys[j]]) {
                        chosenGuideKey = GUIDE_RADIO_GROUP.keys[j];
                        break;
                    }
                }
                selectGuideRadio(optionState.optionControls, chosenGuideKey);
            }

            if (optionState.forceCheckbox) {
                optionState.forceCheckbox.value = (savedChoices.force === true);
            }

            /* 処理対象。今のドキュメント数で選べない項目と、消えたフォルダーは復元しない
               The scope; an option the current document count disables, or a folder that is gone, is not restored */
            if (savedChoices.targetMode === TARGET_ALL_OPEN && targetControls.allOpenRadio.enabled) {
                targetControls.selectRadio(targetControls.allOpenRadio);
            } else if (savedChoices.targetMode === TARGET_FOLDER && sessionState.folderPath) {
                var savedFolder = new Folder(sessionState.folderPath);
                if (savedFolder.exists) {
                    targetControls.applyChosenFolder(savedFolder);
                    targetControls.selectRadio(targetControls.folderRadio);
                }
            }
        }

        /**
         * 対象の指定と各項目の選択状態を種類キーごとにまとめる
         * @param {Object} targetControls - buildTargetPanel() の戻り値
         * @param {Object} optionState - buildOptionPanels() の戻り値
         * @returns {Object} 選択結果（force / targetMode / targetFolder と種類キーごとの真偽値）
         */
        function readDialogChoices(targetControls, optionState) {
            var choices = {
                force: optionState.forceCheckbox ? optionState.forceCheckbox.value : false,
                targetMode: targetControls.folderRadio.value ? TARGET_FOLDER : (targetControls.allOpenRadio.value ? TARGET_ALL_OPEN : TARGET_FRONTMOST),
                targetFolder: targetControls.selectedFolder
            };
            for (var i = 0; i < ALL_KEYS.length; i++) {
                choices[ALL_KEYS[i]] = optionState.optionControls[ALL_KEYS[i]].value;
            }
            return choices;
        }

        /**
         * セッションに残す用に選択結果を複製する。targetFolder（Folder オブジェクト）は folderPath に置き換わるので持ち越さない
         * @param {Object} choices - ダイアログの選択結果
         * @returns {Object} 複製した選択結果
         */
        function copyChoicesForSession(choices) {
            var sessionChoices = {
                force: choices.force,
                targetMode: choices.targetMode
            };
            for (var i = 0; i < ALL_KEYS.length; i++) {
                sessionChoices[ALL_KEYS[i]] = choices[ALL_KEYS[i]];
            }
            return sessionChoices;
        }

        /**
         * キー配列ぶんのチェックボックスを親に追加し、参照を記録して { checkbox, key, initialValue } の配列を返す。
         * initialValue は「基本」プリセットで元に戻すために控える
         * @param {Object} parentContainer - 追加先のパネル
         * @param {string[]} optionKeys - 種類キーの配列
         * @param {Object} optionControls - 種類キー → コントロール（書き換える）
         * @param {Function} onManualChange - 手で変えたときに呼ぶ関数
         * @returns {Object[]} { checkbox, key, initialValue } の配列
         */
        function addCheckboxes(parentContainer, optionKeys, optionControls, onManualChange) {
            var panelEntries = [];
            for (var i = 0; i < optionKeys.length; i++) {
                var optionCheckbox = parentContainer.add("checkbox", undefined, getLabel('checkbox.' + optionKeys[i]));
                optionCheckbox.value = !UNCHECKED_BY_DEFAULT[optionKeys[i]];
                optionCheckbox.helpTip = getLabel('tooltip.' + optionKeys[i]);
                optionControls[optionKeys[i]] = optionCheckbox;
                panelEntries.push({
                    checkbox: optionCheckbox,
                    key: optionKeys[i],
                    initialValue: optionCheckbox.value
                });
            }
            enableOptionClickToggleAll(panelEntries, onManualChange);
            return panelEntries;
        }

        /**
         * option（Alt）キーが押されているか判定する
         * @returns {boolean} 押されていれば true
         */
        function isOptionKeyDown() {
            return tryGet(function() {
                return ScriptUI.environment.keyboardState.altKey === true;
            }, false);
        }

        /**
         * option（Alt）＋クリックで、渡したチェックボックス全部をクリック先の状態に揃える。修飾キーなしのクリックは通常どおり
         * @param {Object[]} panelEntries - { checkbox, key, initialValue } の配列
         * @param {Function} onManualChange - 手で変えたときに呼ぶ関数
         * @returns {void}
         */
        function enableOptionClickToggleAll(panelEntries, onManualChange) {
            for (var i = 0; i < panelEntries.length; i++) {
                panelEntries[i].checkbox.onClick = function() {
                    if (isOptionKeyDown()) {
                        /* onClick の時点でクリックされた本人の値は反映済み / By the time onClick runs, the clicked checkbox already holds its new value */
                        var newValue = this.value;
                        for (var j = 0; j < panelEntries.length; j++) {
                            panelEntries[j].checkbox.value = newValue;
                        }
                    }
                    /* 手で変えた時点でプリセットは「カスタム」に落ちる / A hand-made change drops the preset to Custom */
                    onManualChange();
                };
            }
        }

        /**
         * ガイドのラジオで選ばれているキーを返す
         * @param {Object} optionControls - 種類キー → コントロール
         * @returns {string|null} 選ばれているキー。「削除しない」のときは null
         */
        function getSelectedGuideKey(optionControls) {
            if (!GUIDE_RADIO_GROUP) {
                return null;
            }
            for (var i = 0; i < GUIDE_RADIO_GROUP.keys.length; i++) {
                if (optionControls[GUIDE_RADIO_GROUP.keys[i]].value) {
                    return GUIDE_RADIO_GROUP.keys[i];
                }
            }
            return null;
        }

        /**
         * ガイドのラジオを1つだけONにする
         * @param {Object} optionControls - 種類キー → コントロール
         * @param {string|null} chosenKey - ONにするキー。null なら「削除しない」
         * @returns {void}
         */
        function selectGuideRadio(optionControls, chosenKey) {
            if (!GUIDE_RADIO_GROUP) {
                return;
            }
            optionControls[GUIDE_RADIO_GROUP.noneKey].value = (chosenKey === null);
            for (var i = 0; i < GUIDE_RADIO_GROUP.keys.length; i++) {
                optionControls[GUIDE_RADIO_GROUP.keys[i]].value = (GUIDE_RADIO_GROUP.keys[i] === chosenKey);
            }
        }

        /**
         * プリセットに合わせてチェックとガイドのラジオを一括設定する（「カスタム」は現状維持）
         * @param {Object[]} checkboxEntries - { checkbox, key, initialValue } の配列
         * @param {Object} optionControls - 種類キー → コントロール
         * @param {number} presetIndex - プリセットの番号（PRESET_*）
         * @returns {void}
         */
        function applyCheckboxPreset(checkboxEntries, optionControls, presetIndex) {
            if (presetIndex === PRESET_CUSTOM) {
                return;
            }
            for (var i = 0; i < checkboxEntries.length; i++) {
                var checkboxEntry = checkboxEntries[i];
                if (presetIndex === PRESET_ALL_ON) {
                    checkboxEntry.checkbox.value = true;
                } else if (presetIndex === PRESET_ALL_OFF) {
                    checkboxEntry.checkbox.value = false;
                } else if (presetIndex === PRESET_PANEL_ITEMS_ONLY) {
                    /* すべてOFFにしてから、パネル項目だけをONにする / Everything off, then just the panel items back on */
                    checkboxEntry.checkbox.value = (PANEL_ITEM_KEY_SET[checkboxEntry.key] === true);
                } else {
                    checkboxEntry.checkbox.value = checkboxEntry.initialValue;
                }
            }
            /* 「すべてON」はガイドも「すべてのガイド」に。それ以外は既定の「削除しない」
               All-on also picks the all-guides option; the others fall back to "Don't delete" */
            var chosenGuideKey = (GUIDE_RADIO_GROUP && presetIndex === PRESET_ALL_ON) ? GUIDE_RADIO_GROUP.allOnKey : null;
            selectGuideRadio(optionControls, chosenGuideKey);
        }

        /**
         * 現在の選択がどのプリセットに当たるかを判定する
         * @param {Object[]} checkboxEntries - { checkbox, key, initialValue } の配列
         * @param {Object} optionControls - 種類キー → コントロール
         * @returns {number} プリセットの番号（PRESET_*）
         */
        function detectPreset(checkboxEntries, optionControls) {
            var matchesInitial = true;
            var allOn = true;
            var allOff = true;
            var panelItemsOnly = true;

            for (var i = 0; i < checkboxEntries.length; i++) {
                var checkboxEntry = checkboxEntries[i];
                if (checkboxEntry.checkbox.value !== checkboxEntry.initialValue) {
                    matchesInitial = false;
                }
                if (checkboxEntry.checkbox.value) {
                    allOff = false;
                } else {
                    allOn = false;
                }
                if (checkboxEntry.checkbox.value !== (PANEL_ITEM_KEY_SET[checkboxEntry.key] === true)) {
                    panelItemsOnly = false;
                }
            }

            /* ガイドの既定は「削除しない」なので、選ばれていれば初期状態ではない / The guide default is "Don't delete", so any choice means it isn't the initial state */
            if (GUIDE_RADIO_GROUP) {
                var guideKey = getSelectedGuideKey(optionControls);
                if (guideKey !== null) {
                    matchesInitial = false;
                    allOff = false;
                    panelItemsOnly = false;
                }
                if (guideKey !== GUIDE_RADIO_GROUP.allOnKey) {
                    allOn = false;
                }
            }

            if (matchesInitial) {
                return PRESET_BASIC;
            }
            if (allOn) {
                return PRESET_ALL_ON;
            }
            if (allOff) {
                return PRESET_ALL_OFF;
            }
            if (panelItemsOnly) {
                return PRESET_PANEL_ITEMS_ONLY;
            }
            return PRESET_CUSTOM;
        }

        /**
         * ラジオグループを作る。先頭に「削除しない」（既定で選択）を置き、各キーのラジオを記録する。
         * プリセット判定と復元で使うため、「削除しない」も noneKey で記録する
         * @param {Panel} parentPanel - 追加先のパネル
         * @param {Object} layoutNode - レイアウト定義のノード（noneKey と keys を持つ）
         * @param {Object} optionControls - 種類キー → コントロール（書き換える）
         * @param {Function} onManualChange - 手で変えたときに呼ぶ関数
         * @returns {void}
         */
        function addRadioGroup(parentPanel, layoutNode, optionControls, onManualChange) {
            var panelRadios = [];
            var noneRadio = parentPanel.add("radiobutton", undefined, getLabel('radio.' + layoutNode.noneKey));
            noneRadio.helpTip = getLabel('tooltip.' + layoutNode.noneKey);
            noneRadio.value = true;
            optionControls[layoutNode.noneKey] = noneRadio;
            panelRadios.push(noneRadio);

            for (var i = 0; i < layoutNode.keys.length; i++) {
                var optionRadio = parentPanel.add("radiobutton", undefined, getLabel('radio.' + layoutNode.keys[i]));
                optionRadio.helpTip = getLabel('tooltip.' + layoutNode.keys[i]);
                optionRadio.value = false;
                optionControls[layoutNode.keys[i]] = optionRadio;
                panelRadios.push(optionRadio);
            }

            /* ガイドを手で切り替えたときもプリセット表示を追従させる / Keep the preset display in step when a guide option is picked by hand */
            for (var j = 0; j < panelRadios.length; j++) {
                panelRadios[j].onClick = onManualChange;
            }
        }

        // ==================================================
        // 一時アクション / Temporary action
        // ==================================================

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

        /**
         * メニューコマンド1件のイベントブロックを組み立てる
         * @param {number} eventIndex - イベント番号
         * @param {string} internalName - プラグインの内部名
         * @param {string} localizedNameHex - パネル名の16進
         * @param {string} commandNameHex - コマンド名の16進
         * @param {number} commandValue - コマンドの値
         * @param {boolean} hasDialog - ダイアログを持つコマンドか
         * @returns {string} イベントブロックのテキスト
         */
        function buildMenuEventBlock(eventIndex, internalName, localizedNameHex, commandNameHex, commandValue, hasDialog) {
            var eventLines = [
                "\t/event-" + eventIndex + " {",
                "\t\t/useRulersIn1stQuadrant 1",
                "\t\t/internalName (" + internalName + ")",
                "\t\t/localizedName [ " + (localizedNameHex.length / 2),
                "\t\t\t" + localizedNameHex,
                "\t\t]",
                "\t\t/isOpen 0",
                "\t\t/isOn 1",
                "\t\t/hasDialog " + (hasDialog ? "1" : "0")
            ];
            if (hasDialog) {
                eventLines.push("\t\t/showDialog 0");
            }
            eventLines.push(
                "\t\t/parameterCount 1",
                "\t\t/parameter-1 {",
                "\t\t\t/key 1835363957",
                "\t\t\t/showInPalette 1",
                "\t\t\t/type (enumerated)",
                "\t\t\t/name [ " + (commandNameHex.length / 2),
                "\t\t\t\t" + commandNameHex,
                "\t\t\t]",
                "\t\t\t/value " + commandValue,
                "\t\t}",
                "\t}"
            );
            return eventLines.join("\n");
        }

        /**
         * 「未使用をすべて選択 → 削除」の一時アクション定義を録画値から組み立てる
         * @param {string} setName - アクションセット名
         * @param {string} actionName - アクション名
         * @param {Object} pruneSpec - PRUNE_SPECS の1件
         * @returns {string} アクション定義のテキスト
         */
        function buildActionSource(setName, actionName, pruneSpec) {
            return ["/version 3"].concat(buildActionNameLines("", setName), [
                "/isOpen 1",
                "/actionCount 1",
                "/action-1 {"
            ], buildActionNameLines("\t", actionName), [
                "\t/keyIndex 0",
                "\t/colorIndex 0",
                "\t/isOpen 1",
                "\t/eventCount 2",
                buildMenuEventBlock(1, pruneSpec.internalName, pruneSpec.localizedNameHex, SELECT_ALL_UNUSED_HEX, pruneSpec.selectValue, false),
                buildMenuEventBlock(2, pruneSpec.internalName, pruneSpec.localizedNameHex, pruneSpec.deleteNameHex, pruneSpec.deleteValue, true),
                "}"
            ]).join("\n");
        }

        /**
         * 指定コレクションの未使用項目を、対応するアクションを再生して削除し、件数を返す。
         * 再生に失敗した種類は resultKey を控えて完了時に警告する（「未使用0件」と区別するため）
         * @param {Object} collection - スウォッチなどのコレクション
         * @param {Object} pruneSpec - PRUNE_SPECS の1件
         * @param {string} resultKey - 種類キー
         * @returns {number} 削除した件数
         */
        function pruneUnusedViaAction(collection, pruneSpec, resultKey) {
            var countBefore = collection.length;
            var actionSource = buildActionSource(ACTION_SET_NAME, ACTION_NAME, pruneSpec);
            if (!runTemporaryAction(actionSource, ACTION_SET_NAME, ACTION_NAME)) {
                addUniqueKey(actionFailureKeys, resultKey);
                return 0;
            }
            return Math.max(0, countBefore - collection.length);
        }

        // ==================================================
        // 矩形の判定 / Rectangle tests
        // ==================================================

        /**
         * アートワークの外接矩形を一度だけ集める（ガイドは対象外）。アートボードごとに全 pageItems を走査し直さないため
         * @param {Document} doc - 対象ドキュメント
         * @returns {number[][]} 外接矩形 [left, top, right, bottom] の配列
         */
        function collectArtworkBounds(doc) {
            var artworkBounds = [];
            for (var i = 0; i < doc.pageItems.length; i++) {
                var pageItem = doc.pageItems[i];
                try {
                    /* ガイドはアートワークとみなさない / Guides don't count as artwork */
                    if (pageItem.typename === "PathItem" && pageItem.guides) {
                        continue;
                    }
                    artworkBounds.push(pageItem.visibleBounds);
                } catch (e) {
                    /* 取得できないものは数えない / Skip items whose bounds we can't read */
                }
            }
            return artworkBounds;
        }

        /**
         * 2つの矩形 [left, top, right, bottom] が重なるか判定する（Illustrator は上が大きいY）。
         * RECT_TOUCH_TOLERANCE 以内の隙間は接しているとみなし、重なる側に倒す（削除しない側に寄せる）
         * @param {number[]} rectA - 矩形A
         * @param {number[]} rectB - 矩形B
         * @returns {boolean} 重なれば true
         */
        function rectsIntersect(rectA, rectB) {
            var tolerance = RECT_TOUCH_TOLERANCE;
            return !(
                rectB[2] < rectA[0] - tolerance || /* B 右端が A 左端より左 / B right is left of A left */
                rectB[0] > rectA[2] + tolerance || /* B 左端が A 右端より右 / B left is right of A right */
                rectB[3] > rectA[1] + tolerance || /* B 下端が A 上端より上 / B bottom is above A top */
                rectB[1] < rectA[3] - tolerance    /* B 上端が A 下端より下 / B top is below A bottom */
            );
        }

        /**
         * 矩形がいずれかの矩形と重なるか判定する
         * @param {number[]} bounds - 調べる矩形
         * @param {number[][]} rects - 比べる矩形の配列
         * @returns {boolean} 1つでも重なれば true
         */
        function intersectsAnyRect(bounds, rects) {
            for (var i = 0; i < rects.length; i++) {
                if (rectsIntersect(rects[i], bounds)) {
                    return true;
                }
            }
            return false;
        }

        /**
         * すべてのアートボードの矩形を取得する
         * @param {Document} doc - 対象ドキュメント
         * @returns {number[][]} アートボード矩形の配列
         */
        function getAllArtboardRects(doc) {
            var artboardRects = [];
            for (var i = 0; i < doc.artboards.length; i++) {
                artboardRects.push(doc.artboards[i].artboardRect);
            }
            return artboardRects;
        }

        // ==================================================
        // 孤立点・空テキスト削除 / Stray points and empty text
        // 移植元 / Ported from: 不要なアイテムを削除.jsx (c) 2020 Toshiyuki Takahashi, MIT License
        // ==================================================

        /**
         * 孤立点（アンカー1点・長さ0のパス）を削除する
         * @param {Document} doc - 対象ドキュメント
         * @returns {number} 削除した件数
         */
        function deleteStrayPoints(doc) {
            var removedCount = 0;
            for (var i = doc.pageItems.length - 1; i >= 0; i--) {
                var pageItem = doc.pageItems[i];
                if (pageItem.typename !== "PathItem") {
                    continue;
                }
                try {
                    if (pageItem.pathPoints.length < 2 && pageItem.length <= 0) {
                        pageItem.remove();
                        removedCount++;
                    }
                } catch (e) {
                    /* 削除不可 / Not removable */
                }
            }
            return removedCount;
        }

        /**
         * 文字のない空テキストを削除する（エリア内文字／パス上文字は塗り・線のないパスのときだけ）
         * @param {Document} doc - 対象ドキュメント
         * @returns {number} 削除した件数
         */
        function deleteEmptyTextFrames(doc) {
            var removedCount = 0;
            for (var i = doc.pageItems.length - 1; i >= 0; i--) {
                var textFrame = doc.pageItems[i];
                if (textFrame.typename !== "TextFrame") {
                    continue;
                }
                try {
                    if (textFrame.contents.length >= 1) {
                        continue;
                    }
                    var shouldRemove = false;
                    if (textFrame.kind === TextType.POINTTEXT) {
                        shouldRemove = true;
                    } else if (textFrame.kind === TextType.AREATEXT || textFrame.kind === TextType.PATHTEXT) {
                        /* テキストパスが塗り・線なしのときだけ削除 / Remove only when the text path has no fill/stroke */
                        if (!textFrame.textPath.stroked && !textFrame.textPath.filled) {
                            shouldRemove = true;
                        }
                    }
                    if (shouldRemove) {
                        textFrame.remove();
                        removedCount++;
                    }
                } catch (e) {
                    /* 削除不可 / Not removable */
                }
            }
            return removedCount;
        }

        // ==================================================
        // オブジェクト削除 / Object deletion
        // ==================================================

        /**
         * 単体で削除してはいけないパスか判定する（ガイド・クリッピングパス・コンパウンドパスの構成パス）
         * @param {PathItem} pathItem - 調べるパス
         * @returns {boolean} 削除対象から外すなら true
         */
        function isStructuralPath(pathItem) {
            /* ガイドは「ガイド」セクションでのみ削除する / Guides are only removed by the guide section */
            if (pathItem.guides) {
                return true;
            }
            /* マスクを消すとクリップが解除され、隠れていた中身が現れてしまう / Removing the mask releases the clip and reveals what it was hiding */
            if (pathItem.clipping) {
                return true;
            }
            /* コンパウンドパスの構成パス（穴など）は単体で削除しない / Don't delete a compound path's member paths (holes, etc.) */
            return !!(pathItem.parent && pathItem.parent.typename === "CompoundPathItem");
        }

        /**
         * 塗りも線もない（不可視の）パスを削除する。ガイド・クリッピングパス・コンパウンドパスの構成パスは除外
         * @param {Document} doc - 対象ドキュメント
         * @returns {number} 削除した件数
         */
        function deleteUnpaintedPaths(doc) {
            var removedCount = 0;
            var pathItems = doc.pathItems;
            for (var i = pathItems.length - 1; i >= 0; i--) {
                var pathItem = pathItems[i];
                try {
                    if (isStructuralPath(pathItem)) {
                        continue;
                    }
                    if (!pathItem.filled && !pathItem.stroked) {
                        pathItem.remove();
                        removedCount++;
                    }
                } catch (e) {
                    /* 削除不可 / Not removable */
                }
            }
            return removedCount;
        }

        /**
         * 不透明度が0%のオブジェクトを削除する（グループ内も対象）。
         * 単体で消すと構造が壊れるもの、および別オプションで扱うガイドは除外する
         * @param {Document} doc - 対象ドキュメント
         * @returns {number} 削除した件数
         */
        function deleteZeroOpacityObjects(doc) {
            var removedCount = 0;

            /* doc.pageItems はグループ内も含む平坦なコレクション / doc.pageItems is a flat collection that includes items inside groups */
            for (var i = doc.pageItems.length - 1; i >= 0; i--) {
                var pageItem = doc.pageItems[i];
                if (pageItem.typename === "GroupItem") {
                    continue;
                }
                try {
                    if (pageItem.typename === "PathItem" && isStructuralPath(pageItem)) {
                        continue;
                    }
                    if (pageItem.opacity === 0) {
                        pageItem.remove();
                        removedCount++;
                    }
                } catch (e) {
                    /* 削除不可 / Not removable */
                }
            }
            return removedCount;
        }

        /**
         * 非表示オブジェクトを削除する（非表示グループは中身ごと）
         * @param {Document} doc - 対象ドキュメント
         * @returns {number} 削除した件数
         */
        function deleteHiddenObjects(doc) {
            /* まず参照だけを収集（この間はコレクションを変更しない）。非表示グループを消すと子のインデックスがずれ、末尾からの走査でも取りこぼすため
               Collect references first without mutating the collection; removing a hidden group shifts child indices, so even a reverse scan would skip items */
            var hiddenItems = [];
            var pageItems = doc.pageItems;
            for (var i = 0; i < pageItems.length; i++) {
                try {
                    if (!pageItems[i].hidden) {
                        continue;
                    }
                    /* 非表示のガイドとクリッピングパスも hidden が true で集まる（実測）。ガイドはガイドのセクションで扱う。
                       非表示のマスクは切り抜きが効いていないが、消すとマスクの無いクリップグループ（clipped は true のまま）が残り、
                       表示し直して切り抜きを戻すこともできなくなるので、ほかの削除と同じく除外する
                       Hidden guides and clipping paths also report hidden = true (measured). Guides belong to the guide section.
                       A hidden mask no longer clips, but removing it leaves a clip group with no mask (still clipped = true)
                       and the clip can never be restored by showing it again, so exclude them as the other deletions do */
                    if (pageItems[i].typename === "PathItem" && isStructuralPath(pageItems[i])) {
                        continue;
                    }
                    hiddenItems.push(pageItems[i]);
                } catch (e) {
                    /* 判定不可はスキップ / Skip items we can't test */
                }
            }

            var removedCount = 0;
            for (var j = 0; j < hiddenItems.length; j++) {
                try {
                    hiddenItems[j].remove();
                    removedCount++;
                } catch (e) {
                    /* 親ごと削除済み、または削除不可 / Already removed with its parent, or not removable */
                }
            }
            return removedCount;
        }

        /**
         * リンク切れ（リンク先が見つからない）の配置画像を削除する。埋め込み・正常リンクは対象外
         * @param {Document} doc - 対象ドキュメント
         * @returns {number} 削除した件数
         */
        function deleteBrokenLinkImages(doc) {
            var removedCount = 0;
            var placedItems = doc.placedItems;
            for (var i = placedItems.length - 1; i >= 0; i--) {
                var placedItem = placedItems[i];
                var isBroken = false;
                try {
                    var linkedFile = placedItem.file;
                    isBroken = (!linkedFile || !linkedFile.exists);
                } catch (e) {
                    /* .file 取得で例外＝リンク切れ扱い / A throwing .file access means a missing link */
                    isBroken = true;
                }
                if (isBroken) {
                    try {
                        placedItem.remove();
                        removedCount++;
                    } catch (e2) {
                        /* 削除不可 / Not removable */
                    }
                }
            }
            return removedCount;
        }

        /**
         * 属性パネルの「メモ」を空にする（グループ内も対象。オブジェクト自体は残す）
         * @param {Document} doc - 対象ドキュメント
         * @returns {number} メモを空にした件数
         */
        function clearNotes(doc) {
            var clearedCount = 0;
            var pageItems = doc.pageItems;
            for (var i = 0; i < pageItems.length; i++) {
                try {
                    if (pageItems[i].note) {
                        pageItems[i].note = "";
                        clearedCount++;
                    }
                } catch (e) {
                    /* ロック等で変更不可 / Can't be changed (locked, etc.) */
                }
            }
            return clearedCount;
        }

        /**
         * どのアートボードにも載っていないオブジェクトを削除する
         * @param {Document} doc - 対象ドキュメント
         * @returns {number} 削除した件数
         */
        function deleteObjectsOutsideAllArtboards(doc) {
            return deleteObjectsOutsideRects(doc, getAllArtboardRects(doc));
        }

        /**
         * アクティブなアートボードに載っていないオブジェクトを削除する
         * @param {Document} doc - 対象ドキュメント
         * @returns {number} 削除した件数
         */
        function deleteObjectsOutsideActiveArtboard(doc) {
            var activeIndex = doc.artboards.getActiveArtboardIndex();
            return deleteObjectsOutsideRects(doc, [doc.artboards[activeIndex].artboardRect]);
        }

        /**
         * 指定矩形のいずれにも重ならないトップレベルオブジェクトを削除する
         * @param {Document} doc - 対象ドキュメント
         * @param {number[][]} keepRects - この矩形に重なるものは残す
         * @returns {number} 削除した件数
         */
        function deleteObjectsOutsideRects(doc, keepRects) {
            var removedCount = 0;

            /* トップレベル（レイヤー直下）のオブジェクトだけをスナップショット。ガイドは専用オプションで扱うため除外 / Snapshot only top-level objects (direct children of a layer); guides are excluded (handled by the dedicated guide option) */
            var topLevelItems = [];
            for (var i = 0; i < doc.pageItems.length; i++) {
                var pageItem = doc.pageItems[i];
                if (pageItem.typename === "PathItem" && pageItem.guides) {
                    continue;
                }
                if (pageItem.parent && pageItem.parent.typename === "Layer") {
                    topLevelItems.push(pageItem);
                }
            }

            for (var j = topLevelItems.length - 1; j >= 0; j--) {
                var topLevelItem = topLevelItems[j];
                var itemBounds;
                try {
                    itemBounds = topLevelItem.visibleBounds;
                } catch (e) {
                    continue;
                }
                if (!intersectsAnyRect(itemBounds, keepRects)) {
                    try {
                        topLevelItem.remove();
                        removedCount++;
                    } catch (e2) {
                        /* 削除不可（ロック等）/ Not removable (locked, etc.) */
                    }
                }
            }
            return removedCount;
        }

        /**
         * 空のグループ（通常グループ・クリップグループ）を削除する
         * @param {Document} doc - 対象ドキュメント
         * @returns {number} 削除した件数
         */
        function deleteEmptyGroups(doc) {
            var removedCount = 0;
            for (var i = 0; i < doc.layers.length; i++) {
                removedCount += removeEmptyGroupsIn(doc.layers[i]);
            }
            return removedCount;
        }

        /**
         * コンテナ内を再帰的に探索し、空のグループを削除する。子を先に掃除するので、空になった親も同じパスで削除できる
         * @param {Layer|GroupItem} parentContainer - 探索するレイヤーまたはグループ
         * @returns {number} 削除した件数
         */
        function removeEmptyGroupsIn(parentContainer) {
            var removedCount = 0;
            /* サブレイヤーの中身は layer.pageItems に含まれないため、先に再帰する / Sublayer contents aren't in layer.pageItems, so recurse into sublayers first */
            if (parentContainer.typename === "Layer") {
                for (var j = parentContainer.layers.length - 1; j >= 0; j--) {
                    removedCount += removeEmptyGroupsIn(parentContainer.layers[j]);
                }
            }
            /* 削除でインデックスがずれるため末尾から / Iterate from the end because removal shifts indices */
            for (var i = parentContainer.pageItems.length - 1; i >= 0; i--) {
                var pageItem = parentContainer.pageItems[i];
                if (pageItem.typename === "GroupItem") {
                    /* 先に中を掃除してから自身の空判定 / Clean inside first, then test this group */
                    removedCount += removeEmptyGroupsIn(pageItem);
                    if (isEmptyGroup(pageItem)) {
                        try {
                            pageItem.remove();
                            removedCount++;
                        } catch (e) {
                            /* 削除不可 / Not removable */
                        }
                    }
                }
            }
            return removedCount;
        }

        /**
         * グループが空か判定する。子が無いグループ、またはマスク以外が塗り・線なしのパスだけのクリップグループを空とみなす
         * @param {PageItem} groupItem - 調べるオブジェクト
         * @returns {boolean} 空なら true
         */
        function isEmptyGroup(groupItem) {
            if (groupItem.typename !== "GroupItem") {
                return false;
            }

            var childItems = groupItem.pageItems;
            /* 子のないグループは空 / A group with no children is empty */
            if (childItems.length === 0) {
                return true;
            }

            /* クリップグループのみ、中身が塗り・線なしパスだけなら空とみなす / Only for clip groups: empty when all contents are unpainted paths */
            if (groupItem.clipped !== true) {
                return false;
            }

            for (var i = 0; i < childItems.length; i++) {
                var childItem = childItems[i];
                if (childItem.typename !== "PathItem") {
                    return false;
                }
                if (childItem.filled === true && childItem.fillColor.typename !== "NoColor") {
                    return false;
                }
                if (childItem.stroked === true && childItem.strokeColor.typename !== "NoColor") {
                    return false;
                }
            }
            return true;
        }

        // ==================================================
        // ガイド削除 / Guide deletion
        // ==================================================

        /**
         * ガイド属性を持つパスの数を数える
         * @param {Document} doc - 対象ドキュメント
         * @returns {number} ガイドの数
         */
        function countGuidePaths(doc) {
            var guideCount = 0;
            var pathItems = doc.pathItems;
            for (var i = 0; i < pathItems.length; i++) {
                if (pathItems[i].guides) {
                    guideCount++;
                }
            }
            return guideCount;
        }

        /**
         * メニューコマンド「ガイドを消去」でガイドを削除する。ロック済みガイドは残す（一時解除しない）
         * @param {Document} doc - 対象ドキュメント
         * @returns {number} 削除した件数
         */
        function clearGuides(doc) {
            var countBefore = countGuidePaths(doc);
            app.executeMenuCommand("clearguide");
            return Math.max(0, countBefore - countGuidePaths(doc));
        }

        /**
         * サブレイヤーを含む全レイヤーを親→子の順に集める
         * @param {Layers} layerCollection - 集めるレイヤーのコレクション
         * @param {Layer[]} collectedLayers - 集めた結果（書き足す）
         * @returns {Layer[]} collectedLayers
         */
        function collectLayersDeep(layerCollection, collectedLayers) {
            for (var i = 0; i < layerCollection.length; i++) {
                var currentLayer = layerCollection[i];
                collectedLayers.push(currentLayer);
                collectLayersDeep(currentLayer.layers, collectedLayers);
            }
            return collectedLayers;
        }

        /**
         * レイヤーのロック状態を控えてから、親から順に解除する
         * @param {Layer[]} allLayers - 親→子の順のレイヤー
         * @returns {boolean[]} 元のロック状態
         */
        function unlockLayers(allLayers) {
            var lockStates = [];
            for (var i = 0; i < allLayers.length; i++) {
                lockStates[i] = false;
                try {
                    lockStates[i] = allLayers[i].locked;
                    if (lockStates[i]) {
                        allLayers[i].locked = false;
                    }
                } catch (e) {
                    /* 解除できないレイヤーはそのまま / Leave layers we can't unlock */
                }
            }
            return lockStates;
        }

        /**
         * レイヤーのロック状態を元に戻す。子から順に戻して親のロックに邪魔されないようにする
         * @param {Layer[]} allLayers - 親→子の順のレイヤー
         * @param {boolean[]} lockStates - unlockLayers() で控えたロック状態
         * @returns {void}
         */
        function restoreLayerLocks(allLayers, lockStates) {
            for (var j = allLayers.length - 1; j >= 0; j--) {
                try {
                    allLayers[j].locked = lockStates[j];
                } catch (e) {
                    /* 復元できない場合は無視 / Ignore when it can't be restored */
                }
            }
        }

        /**
         * ガイドのロック・レイヤーロック（サブレイヤー含む）・ガイド自体のロックを一時解除し、判定関数が真のガイドを削除する。
         * ロック状態は finally で必ず復元する
         * @param {Document} doc - 対象ドキュメント
         * @param {Function} shouldRemove - ガイドのパスを受け取り、削除するなら true を返す関数
         * @returns {number} 削除した件数
         */
        function removeGuidesWhere(doc, shouldRemove) {
            var removedCount = 0;

            /* サブレイヤーまで含めてロック状態を保存し、親から順に解除 / Save every lock state down to sublayers and clear them parents-first */
            var allLayers = collectLayersDeep(doc.layers, []);
            var lockStates = unlockLayers(allLayers);

            var guidesWereLocked = doc.guidesLocked;

            try {
                doc.guidesLocked = false;

                var pathItems = doc.pathItems;
                for (var k = pathItems.length - 1; k >= 0; k--) {
                    var guidePath = pathItems[k];
                    if (!guidePath.guides) {
                        continue;
                    }
                    /* ガイド自体がロックされていると削除できないため一時解除 / A locked guide can't be removed, so clear its lock first */
                    var pathWasLocked = false;
                    try {
                        pathWasLocked = guidePath.locked;
                        if (pathWasLocked) {
                            guidePath.locked = false;
                        }
                        if (shouldRemove(guidePath)) {
                            guidePath.remove();
                            removedCount++;
                        } else if (pathWasLocked) {
                            /* 残すガイドはロックを戻す / Restore the lock on guides we keep */
                            guidePath.locked = true;
                        }
                    } catch (e) {
                        /* 判定不可・削除不可はロックを戻してスキップ / Restore the lock and skip guides we can't test or remove */
                        if (pathWasLocked) {
                            try {
                                guidePath.locked = true;
                            } catch (e2) {
                                /* 復元できない場合は無視 / Ignore when it can't be restored */
                            }
                        }
                    }
                }
            } finally {
                /* 例外時もロック状態を必ず元に戻す / Always restore the lock states, even on error */
                restoreLayerLocks(allLayers, lockStates);
                doc.guidesLocked = guidesWereLocked;
            }

            return removedCount;
        }

        /**
         * すべてのガイドを削除する
         * @param {Document} doc - 対象ドキュメント
         * @returns {number} 削除した件数
         */
        function deleteAllGuides(doc) {
            return removeGuidesWhere(doc, function() {
                return true;
            });
        }

        /**
         * 現在（アクティブ）のアートボード上にないガイドを削除する
         * @param {Document} doc - 対象ドキュメント
         * @returns {number} 削除した件数
         */
        function deleteGuidesOutsideActiveArtboard(doc) {
            var activeRect = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
            return removeGuidesWhere(doc, function(guidePath) {
                return !rectsIntersect(activeRect, guidePath.geometricBounds);
            });
        }

        // ==================================================
        // 空のレイヤー削除 / Delete empty layers
        // ==================================================

        /**
         * 中身が空（pageItems もサブレイヤーも無い）のレイヤーを削除する。
         * ガイドは pageItems に含まれるためガイドのみのレイヤーは残る。トップレベルは最低1つ残す
         * @param {Document} doc - 対象ドキュメント
         * @returns {number} 削除した件数
         */
        function deleteEmptyLayers(doc) {
            var removedCount = 0;
            for (var i = doc.layers.length - 1; i >= 0; i--) {
                var topLayer = doc.layers[i];
                /* 先に空のサブレイヤーを削除 / Remove empty sublayers first */
                removedCount += removeEmptySublayers(topLayer);
                if (PROTECTED_LAYER_NAMES[topLayer.name]) {
                    continue;
                }
                /* トップレベルは最低1つ必要 / At least one top-level layer must remain */
                if (topLayer.pageItems.length === 0 && topLayer.layers.length === 0 && doc.layers.length > 1) {
                    removedCount += removeLayerUnlocked(topLayer);
                }
            }
            return removedCount;
        }

        /**
         * サブレイヤーを再帰的に処理し、空のものを削除する
         * @param {Layer} parentLayer - 親レイヤー
         * @returns {number} 削除した件数
         */
        function removeEmptySublayers(parentLayer) {
            var removedCount = 0;
            for (var i = parentLayer.layers.length - 1; i >= 0; i--) {
                var subLayer = parentLayer.layers[i];
                removedCount += removeEmptySublayers(subLayer);
                if (PROTECTED_LAYER_NAMES[subLayer.name]) {
                    continue;
                }
                if (subLayer.pageItems.length === 0 && subLayer.layers.length === 0) {
                    removedCount += removeLayerUnlocked(subLayer);
                }
            }
            return removedCount;
        }

        /**
         * ロックを一時解除してレイヤーを削除する。失敗した場合はロック状態を元に戻す
         * @param {Layer} targetLayer - 削除するレイヤー
         * @returns {number} 削除できた数（0 または 1）
         */
        function removeLayerUnlocked(targetLayer) {
            var wasLocked = false;
            try {
                wasLocked = targetLayer.locked;
                targetLayer.locked = false;
                targetLayer.remove();
                return 1;
            } catch (e) {
                /* 削除できなかったのでロックを戻す（意図しないロック解除を残さない）/ Removal failed, so restore the lock instead of leaving it cleared */
                if (wasLocked) {
                    try {
                        targetLayer.locked = true;
                    } catch (e2) {
                        /* 復元できない場合は無視 / Ignore when it can't be restored */
                    }
                }
                return 0;
            }
        }

        // ==================================================
        // パネル項目の削除 / Delete panel items
        // ==================================================

        /**
         * コレクションの項目を末尾から削除する（先頭の keepLeadingCount 件は残す）。削除できないものは飛ばす
         * @param {Object} collection - シンボル・ブラシ・スタイルなどのコレクション
         * @param {number} keepLeadingCount - 残す先頭の件数
         * @returns {number} 削除した件数
         */
        function removeCollectionItems(collection, keepLeadingCount) {
            var removedCount = 0;
            for (var i = collection.length - 1; i >= keepLeadingCount; i--) {
                try {
                    collection[i].remove();
                    removedCount++;
                } catch (e) {
                    /* 使用中・既定など削除不可 / In use, default, or otherwise not removable */
                }
            }
            return removedCount;
        }

        /**
         * 未使用スウォッチを削除する。通常はアクションで未使用のみ、強制時は保護対象以外を全削除
         * @param {Document} doc - 対象ドキュメント
         * @param {boolean} force - 使用中も削除するか
         * @returns {number} 削除した件数
         */
        function deleteUnusedSwatches(doc, force) {
            var removedCount;
            if (!force) {
                removedCount = pruneUnusedViaAction(doc.swatches, PRUNE_SPECS.swatch, "swatches");
                removeEmptySwatchGroups(doc);
                return removedCount;
            }

            /* 強制時：削除してはいけない既定スウォッチ以外を総当たり削除 / Force: remove everything except the built-in swatches */
            var protectedSwatchNames = {
                "[None]": true,
                "[Registration]": true,
                "[Black]": true,
                "[White]": true
            };

            removedCount = 0;
            for (var i = doc.swatches.length - 1; i >= 0; i--) {
                var swatch = doc.swatches[i];
                if (protectedSwatchNames[swatch.name]) {
                    continue;
                }
                try {
                    swatch.remove();
                    removedCount++;
                } catch (e) {
                    /* 削除不可 / Not removable */
                }
            }
            removeEmptySwatchGroups(doc);
            return removedCount;
        }

        /**
         * スウォッチを消したあとに中身が空になったスウォッチグループを片付ける。スウォッチそのものではないので件数には数えない
         * @param {Document} doc - 対象ドキュメント
         * @returns {void}
         */
        function removeEmptySwatchGroups(doc) {
            for (var i = doc.swatchGroups.length - 1; i >= 0; i--) {
                try {
                    if (doc.swatchGroups[i].getAllSwatches().length === 0) {
                        doc.swatchGroups[i].remove();
                    }
                } catch (e) {
                    /* 空判定も削除もできない場合はそのまま残す / Leave it alone when it can't be tested or removed */
                }
            }
        }

        /**
         * 未使用グラフィックスタイルを削除する。通常はアクションで未使用のみ、強制時は既定（最後の1つ）以外を全削除
         * @param {Document} doc - 対象ドキュメント
         * @param {boolean} force - 使用中も削除するか
         * @returns {number} 削除した件数
         */
        function deleteUnusedGraphicStyles(doc, force) {
            if (!force) {
                return pruneUnusedViaAction(doc.graphicStyles, PRUNE_SPECS.graphicstyle, "graphicStyles");
            }

            var removedCount = 0;
            for (var i = doc.graphicStyles.length - 1; i >= 0; i--) {
                /* 最後の1つ（既定スタイル）は削除不可 / The last one (default style) cannot be removed */
                if (doc.graphicStyles.length <= 1) {
                    break;
                }
                try {
                    doc.graphicStyles[i].remove();
                    removedCount++;
                } catch (e) {
                    /* 削除不可 / Not removable */
                }
            }
            return removedCount;
        }

        /**
         * 未使用シンボルを削除する。通常はアクションで未使用のみ、強制時はすべて削除（使用中は Illustrator が拒むため残る）
         * @param {Document} doc - 対象ドキュメント
         * @param {boolean} force - 使用中も削除するか
         * @returns {number} 削除した件数
         */
        function deleteUnusedSymbols(doc, force) {
            if (!force) {
                return pruneUnusedViaAction(doc.symbols, PRUNE_SPECS.symbol, "symbols");
            }
            return removeCollectionItems(doc.symbols, 0);
        }

        /**
         * 未使用ブラシを削除する。通常はアクションで未使用のみ、強制時は削除できるものをすべて削除（使用中・基本ブラシは不可）
         * @param {Document} doc - 対象ドキュメント
         * @param {boolean} force - 使用中も削除するか
         * @returns {number} 削除した件数
         */
        function deleteUnusedBrushes(doc, force) {
            if (!force) {
                return pruneUnusedViaAction(doc.brushes, PRUNE_SPECS.brush, "brushes");
            }
            return removeCollectionItems(doc.brushes, 0);
        }

        /**
         * 段落スタイルを削除する。使用情報を取得できないため強制時のみ、既定（先頭の [標準段落スタイル]）以外を削除
         * @param {Document} doc - 対象ドキュメント
         * @param {boolean} force - 使用中も削除するか
         * @returns {number} 削除した件数
         */
        function deleteUnusedParagraphStyles(doc, force) {
            if (!force) {
                return 0;
            }
            return removeCollectionItems(doc.paragraphStyles, 1);
        }

        /**
         * 文字スタイルを削除する。使用情報を取得できないため強制時のみ、既定（先頭の [標準文字スタイル]）以外を削除
         * @param {Document} doc - 対象ドキュメント
         * @param {boolean} force - 使用中も削除するか
         * @returns {number} 削除した件数
         */
        function deleteUnusedCharacterStyles(doc, force) {
            if (!force) {
                return 0;
            }
            return removeCollectionItems(doc.characterStyles, 1);
        }

        // ==================================================
        // 空のアートボード削除 / Delete empty artboards
        // ==================================================

        /**
         * 空のアートボードを削除する（最低1つは残す）
         * @param {Document} doc - 対象ドキュメント
         * @returns {number} 削除した件数
         */
        function deleteUnusedArtboards(doc) {
            var removedCount = 0;
            /* アートボードを消してもアートワークは変わらないので、外接矩形は最初に1回だけ集める
               Removing artboards doesn't touch the artwork, so the bounds are collected once up front */
            var artworkBounds = collectArtworkBounds(doc);

            for (var i = doc.artboards.length - 1; i >= 0; i--) {
                /* アートボードは最低1つ必要 / At least one artboard must remain */
                if (doc.artboards.length <= 1) {
                    break;
                }

                /* 「使用中のパネル項目も削除」はパネル項目だけの設定なので、アートボードは常に空のものだけを削除する
                   The force option covers panel items only, so artboards are always limited to the empty ones */
                if (intersectsAnyRect(doc.artboards[i].artboardRect, artworkBounds)) {
                    continue;
                }

                try {
                    doc.artboards.remove(i);
                    removedCount++;
                } catch (e) {
                    /* 削除不可 / Not removable */
                }
            }

            return removedCount;
        }

    })();

})();
