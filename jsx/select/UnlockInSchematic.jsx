#target illustrator
#targetengine "UnlockInSchematicEngine"
app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.UnlockInSchematic
Meta-Default-language=ja
Name=模式図をクリックしてロック／ロック解除
Name[en]=Lock and unlock objects by clicking them in a schematic
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.1.0
Release-Date=2026-12-30
Tags=selection,選択
X-com.swwwitch-Script-Name=UnlockInSchematic
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/UnlockInSchematic.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/UnlockInSchematic.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/select/UnlockInSchematic.jsx
Description-BEGIN
[ja]
現在のアートボードにあるオブジェクトの模式図をダイアログボックスに表示し、ロックされているものに錠前のアイコンを付けます。クリックで、ロックとロック解除を切り替えます。
[en]
Shows a schematic of the objects on the active artboard in a dialog and marks the locked ones with a padlock. Click an object to lock or unlock it.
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
    "Version": "1.1.0",
    "Name": "模式図をクリックしてロック／ロック解除",
    "X-com.swwwitch-Script-Name": "UnlockInSchematic",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/UnlockInSchematic.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/UnlockInSchematic.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/select/UnlockInSchematic.jsx"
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

    var CANVAS_MAX_SIZE = [480, 400];  /* 模式図の最大の大きさ（px） / largest schematic size */
    var CANVAS_MIN_SIZE = [300, 80];   /* 模式図の最小の大きさ（px）。細長いアートボード用 / smallest schematic size, for elongated artboards */
    var LOCK_TILE_SIZE = [16, 18];     /* 錠前のアイコンの下地（px） / tile behind the padlock icon */
    var LOCK_TILE_INSET = 2;           /* 図形の端に寄せたときの、端とアイコンの間隔（px） / gap between the edge of a shape and its icon */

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
            title: { ja: "模式図でロック／ロック解除", en: "Lock and Unlock in Schematic" }
        },
        message: {
            howToToggle: { ja: "クリックでロック／ロック解除", en: "Click an object to lock or unlock it" }
        },
        fieldLabel: {
            lockedCount: { ja: "ロックされているオブジェクト", en: "Locked objects" }
        },
        button: {
            cancel: { ja: "キャンセル", en: "Cancel" },
            ok: { ja: "OK", en: "OK" }
        },
        tooltip: {
            howToToggle: {
                ja: "ロックされているレイヤーにあるオブジェクトをクリックすると、レイヤーのロックも解除する",
                en: "Clicking an object on a locked layer unlocks the layer as well"
            }
        },
        alert: {
            noDocument: { ja: "ドキュメントを開いてください。", en: "Please open a document." },
            noObjects: { ja: "現在のアートボードに、表示されているオブジェクトがありません。", en: "There are no visible objects on the active artboard." },
            failed: { ja: "ロックを変更できませんでした。\n", en: "Could not change the locks.\n" }
        }
    };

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

    // 縮小図（再利用パーツ） / Thumbnail canvas (reusable)

    var thumbnailFontCache = {}; /* 文字サイズごとの書体 / fonts per size */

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
     * 文字列の幅と高さを測る（measureString は配列か {width, height} で返る）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {string} text - 文字列
     * @param {ScriptUIFont} font - 書体
     * @returns {number[]} [幅, 高さ]（px）
     */
    function measureThumbnailText(canvasGraphics, text, font) {
        var measured = canvasGraphics.measureString(text, font);
        if (measured.width !== undefined) return [measured.width, measured.height];
        return [measured[0], measured[1]];
    }

    // 縮小図（再利用パーツ）ここまで / End of the reusable thumbnail canvas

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

    var SCHEMATIC_MEASURED_FONT_SIZE = 13;    /* measureString が文字サイズの指定を無視するときに、実際に測っている文字サイズ（px） / size measureString really uses when it ignores the font size */
    var schematicIgnoresFontSize = null;      /* measureString が文字サイズの指定を無視するか（最初に測るときに調べる） / whether measureString ignores the font size; checked on first use */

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
     * 指定した文字サイズでの、文字列の幅と高さを返す。
     * Illustrator の measureString は文字サイズの指定を無視して 13px 相当で測るので、比率で直す
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {string} text - 文字列
     * @param {number} fontSize - 文字サイズ（px）
     * @returns {number[]} [幅, 高さ]（px）
     */
    function measureSchematicText(canvasGraphics, text, fontSize) {
        if (schematicIgnoresFontSize === null) {
            schematicIgnoresFontSize = measureThumbnailText(canvasGraphics, "MMMM", getThumbnailFont(canvasGraphics, 10))[0] ===
                measureThumbnailText(canvasGraphics, "MMMM", getThumbnailFont(canvasGraphics, 20))[0];
        }
        var measuredSize = measureThumbnailText(canvasGraphics, text, getThumbnailFont(canvasGraphics, fontSize));
        var sizeRatio = schematicIgnoresFontSize ? fontSize / SCHEMATIC_MEASURED_FONT_SIZE : 1;
        return [measuredSize[0] * sizeRatio, measuredSize[1] * sizeRatio];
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
            var textSize = measureSchematicText(canvasGraphics, text, fontSize);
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
        var badgeTextSize = measureSchematicText(canvasGraphics, badgeText, SCHEMATIC_BADGE_FONT_SIZE);
        var badgeWidth = badgeTextSize[0] + SCHEMATIC_BADGE_PADDING[0] * 2, badgeHeight = badgeTextSize[1] + SCHEMATIC_BADGE_PADDING[1] * 2;
        if (unit.canvasBox.right - unit.canvasBox.left < badgeWidth && unit.canvasBox.bottom - unit.canvasBox.top < badgeHeight) return;
        var badgeLeft = unit.canvasBox.left + shiftX, badgeTop = unit.canvasBox.top + shiftY;
        fillThumbnailRect(canvasGraphics, badgeLeft, badgeTop, badgeWidth, badgeHeight, unit.isGroup ? colors.groupFrame : colors.outline);
        canvasGraphics.drawString(badgeText, canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, colors.background, 1),
            badgeLeft + SCHEMATIC_BADGE_PADDING[0], badgeTop + SCHEMATIC_BADGE_PADDING[1], badgeFont);
    }

    // 模式図（再利用パーツ）ここまで / End of the reusable schematic

    // =========================================
    // ロックの読み取り / Reading the locks
    // =========================================

    /* ロック（lock）：{ owner: ロックの対象のレイヤーかオブジェクト, parentLock: それを含むロック（なければ null）,
                        wasLocked: 最初の状態, isLocked: いまの状態 }。レイヤーは、ロックされているものだけを記録する
       対象（target）：{ lock: 自分のロック, container: ロックされたオブジェクトを含むグループの対象（最上位なら null）,
                        shapes: 模式図の部品, isGroup, canvasBox: 模式図での範囲, iconBox: アイコンの範囲 }
       A lock holds the initial and current state of a layer or object; a target is one clickable thing in the schematic */

    /**
     * アートボードにかかる、表示中のオブジェクトを集める
     * @param {Document} doc - 対象ドキュメント
     * @param {number[]} artboardRect - アートボードの範囲 [左, 上, 右, 下]（pt）
     * @returns {{targets: Object[], locks: Object[]}} 対象（背面→前面の順）と、ロック（外側→内側の順）
     */
    function collectLockTargets(doc, artboardRect) {
        var collected = { targets: [], locks: [], artboardRect: artboardRect, progress: { itemCount: 0 } };
        for (var i = doc.layers.length - 1; i >= 0; i--) appendLayerTargets(doc.layers[i], null, collected);
        return collected;
    }

    /**
     * レイヤーの中のオブジェクトを対象に加える（サブレイヤーもたどる）
     * @param {Layer} layer - レイヤー
     * @param {Object|null} parentLock - 親のレイヤーのロック
     * @param {Object} collected - 加える先
     * @returns {void}
     */
    function appendLayerTargets(layer, parentLock, collected) {
        if (!layer.visible) return;
        var layerLock = layer.locked ? addLock(layer, parentLock, collected) : parentLock;
        var items = layer.pageItems;
        var itemIndex = items.length - 1;
        for (var i = layer.layers.length - 1; i >= 0; i--) {
            /* サブレイヤーより背面のオブジェクトを先に加える / add the objects behind the sublayer first */
            var firstBehind = findFirstItemBehind(items, itemIndex, layer.layers[i]);
            for (; itemIndex >= firstBehind; itemIndex--) appendItemTarget(items[itemIndex], layerLock, collected);
            appendLayerTargets(layer.layers[i], layerLock, collected);
        }
        for (; itemIndex >= 0; itemIndex--) appendItemTarget(items[itemIndex], layerLock, collected);
    }

    /**
     * サブレイヤーより背面にある、最初のオブジェクトの番号を返す。
     * zOrderPosition はレイヤーとオブジェクトで番号がそろわず、最背面では例外になるので使わない。読み取りが遅いため二分探索で回数を減らす
     * @param {PageItems} items - 同じレイヤー直下のオブジェクト（前面→背面の順）
     * @param {number} lastIndex - 調べる範囲の最後の番号
     * @param {Layer} sublayer - サブレイヤー
     * @returns {number} 番号（なければ lastIndex + 1）
     */
    function findFirstItemBehind(items, lastIndex, sublayer) {
        if (lastIndex < 0) return 0;
        var sublayerPosition = sublayer.absoluteZOrderPosition;
        var low = 0, high = lastIndex + 1;
        while (low < high) {
            var middle = Math.floor((low + high) / 2);
            if (items[middle].absoluteZOrderPosition < sublayerPosition) high = middle;
            else low = middle + 1;
        }
        return low;
    }

    /**
     * ロックの状態を1つ記録する
     * @param {Layer|PageItem} owner - レイヤーかオブジェクト
     * @param {Object|null} parentLock - それを含むロック
     * @param {Object} collected - 加える先
     * @returns {Object} ロック
     */
    function addLock(owner, parentLock, collected) {
        var isOwnerLocked = owner.locked;
        var lock = { owner: owner, parentLock: parentLock, wasLocked: isOwnerLocked, isLocked: isOwnerLocked };
        collected.locks.push(lock);
        return lock;
    }

    /**
     * レイヤー直下のオブジェクトを対象に加える（非表示・ガイド・アートボードの外は除く）
     * @param {PageItem} item - オブジェクト
     * @param {Object|null} layerLock - レイヤーのロック
     * @param {Object} collected - 加える先
     * @returns {void}
     */
    function appendItemTarget(item, layerLock, collected) {
        if (item.hidden === true || item.guides === true) return;
        var itemBounds = getClipAwareBounds(item, false);
        if (!itemBounds || !intersectBounds(itemBounds, collected.artboardRect)) return;
        var shapes = [];
        appendSchematicShapes(item, shapes, collected.progress);
        if (shapes.length === 0) return;
        var target = {
            lock: addLock(item, layerLock, collected),
            container: null, shapes: shapes, isGroup: isPlainSchematicGroup(item), canvasBox: null, iconBox: null
        };
        collected.targets.push(target);
        if (item.typename === "GroupItem") {
            appendNestedTargets(item, target.lock, target, getClipMaskItem(item) ? itemBounds : null, collected);
        }
    }

    /**
     * グループの中で個別にロックされているオブジェクトを、対象に加える
     * @param {GroupItem} groupItem - グループ
     * @param {Object|null} parentLock - グループにかかっているロック
     * @param {Object} container - グループの対象
     * @param {number[]|null} clipBounds - クリップグループの中なら、マスクの範囲
     * @param {Object} collected - 加える先
     * @returns {void}
     */
    function appendNestedTargets(groupItem, parentLock, container, clipBounds, collected) {
        for (var i = groupItem.pageItems.length - 1; i >= 0; i--) {
            var child = groupItem.pageItems[i];
            var isGroupItem = child.typename === "GroupItem";
            if ((!child.locked && !isGroupItem) || child.hidden === true || child.guides === true) continue;
            var childBounds = getClipAwareBounds(child, false);
            /* マスクの外に隠れている部分は含めない / leave out what the mask hides */
            var visibleBounds = childBounds && clipBounds ? intersectBounds(childBounds, clipBounds) : childBounds;
            if (!visibleBounds || !intersectBounds(visibleBounds, collected.artboardRect)) continue;

            var childLock = parentLock;
            var childContainer = container;
            if (child.locked) {
                var shapes = [];
                if (clipBounds) shapes.push(createBoundsShape(visibleBounds));
                else appendSchematicShapes(child, shapes, collected.progress);
                if (shapes.length === 0) continue;
                childLock = addLock(child, parentLock, collected);
                childContainer = {
                    lock: childLock, container: container, shapes: shapes,
                    isGroup: !clipBounds && isPlainSchematicGroup(child), canvasBox: null, iconBox: null
                };
                collected.targets.push(childContainer);
            }
            if (isGroupItem) {
                appendNestedTargets(child, childLock, childContainer, (clipBounds || getClipMaskItem(child)) ? visibleBounds : null, collected);
            }
        }
    }

    /**
     * 範囲を示す矩形の部品を作る
     * @param {number[]} bounds - [左, 上, 右, 下]（pt）
     * @returns {Object} 模式図の部品
     */
    function createBoundsShape(bounds) {
        var corners = [[bounds[0], bounds[1]], [bounds[2], bounds[1]], [bounds[2], bounds[3]], [bounds[0], bounds[3]]];
        return { kind: "box", outlines: [{ points: corners, closed: true }], filled: true, text: "" };
    }

    /**
     * 2つの範囲が重なる部分を返す（直線のように幅か高さが 0 でもよい）
     * @param {number[]} boundsA - [左, 上, 右, 下]（pt、上向きが正）
     * @param {number[]} boundsB - [左, 上, 右, 下]
     * @returns {number[]|null} 重なる部分（なければ null）
     */
    function intersectBounds(boundsA, boundsB) {
        if (boundsA[0] >= boundsB[2] || boundsA[2] <= boundsB[0] || boundsA[3] >= boundsB[1] || boundsA[1] <= boundsB[3]) return null;
        return [
            Math.max(boundsA[0], boundsB[0]), Math.min(boundsA[1], boundsB[1]),
            Math.min(boundsA[2], boundsB[2]), Math.max(boundsA[3], boundsB[3])
        ];
    }

    // =========================================
    // ロックの切り替え / Toggling the locks
    // =========================================

    /**
     * 対象がロックされているかを、含んでいるグループ・レイヤーまでたどって判定する
     * @param {Object} target - 対象
     * @returns {boolean} ロックされていれば true
     */
    function isTargetLocked(target) {
        for (var lock = target.lock; lock; lock = lock.parentLock) {
            if (lock.isLocked) return true;
        }
        return false;
    }

    /**
     * 対象をクリックできるかを返す。グループの中のものは、グループのロックを解除してから
     * @param {Object} target - 対象
     * @returns {boolean} クリックできるなら true
     */
    function isTargetReachable(target) {
        return !target.container || !isTargetLocked(target.container);
    }

    /**
     * 対象のロックを切り替える。ロックされているときは、含んでいるレイヤーも合わせて解除する
     * @param {Object} target - 対象
     * @returns {void}
     */
    function toggleTargetLock(target) {
        if (!isTargetLocked(target)) {
            target.lock.isLocked = true;
            return;
        }
        for (var lock = target.lock; lock; lock = lock.parentLock) lock.isLocked = false;
    }

    /**
     * 対象が最初にロックされていたかを、含んでいるグループ・レイヤーまでたどって判定する
     * @param {Object} target - 対象
     * @returns {boolean} ロックされていたなら true
     */
    function wasTargetLocked(target) {
        for (var lock = target.lock; lock; lock = lock.parentLock) {
            if (lock.wasLocked) return true;
        }
        return false;
    }

    /**
     * 錠前のアイコンを出すかを返す。ロックされているものと、ダイアログで解除したものに出す
     * @param {Object} target - 対象
     * @returns {boolean} 出すなら true
     */
    function hasVisibleIcon(target) {
        return isTargetReachable(target) && (isTargetLocked(target) || wasTargetLocked(target));
    }

    /**
     * ロックされていて、いまクリックできる対象の数を返す
     * @param {Object[]} targets - 対象
     * @returns {number} 数
     */
    function countLockedTargets(targets) {
        var lockedCount = 0;
        for (var i = 0; i < targets.length; i++) {
            if (isTargetReachable(targets[i]) && isTargetLocked(targets[i])) lockedCount++;
        }
        return lockedCount;
    }

    /**
     * ダイアログで切り替えたロックを、ドキュメントに反映する。
     * 外側がロックされていると中を変えられないので、外側から順に解除したあと、内側から順にロックする
     * @param {Object[]} locks - すべてのロック（外側→内側の順）
     * @returns {void}
     */
    function applyLockChanges(locks) {
        var i;
        for (i = 0; i < locks.length; i++) {
            if (locks[i].isLocked === locks[i].wasLocked) continue;
            for (var lock = locks[i]; lock; lock = lock.parentLock) lock.needsUnlock = lock.wasLocked;
        }
        for (i = 0; i < locks.length; i++) {
            if (locks[i].needsUnlock) locks[i].owner.locked = false;
        }
        for (i = locks.length - 1; i >= 0; i--) {
            if (locks[i].isLocked && (locks[i].needsUnlock || !locks[i].wasLocked)) locks[i].owner.locked = true;
        }
    }

    // =========================================
    // 模式図 / Schematic
    // =========================================

    /**
     * アートボードの縦横比に合わせて、模式図の大きさと、アートボードの位置を決める
     * @param {number[]} artboardRect - [左, 上, 右, 下]（pt）
     * @returns {{canvasSize: number[], scale: number, artboardBox: Object}} 大きさ（px）、倍率（px / pt）、模式図でのアートボードの範囲
     */
    function createSchematicView(artboardRect) {
        var artboardWidth = artboardRect[2] - artboardRect[0];
        var artboardHeight = artboardRect[1] - artboardRect[3];
        var scale = Math.min(CANVAS_MAX_SIZE[0] / artboardWidth, CANVAS_MAX_SIZE[1] / artboardHeight);
        var width = Math.max(1, Math.round(artboardWidth * scale));
        var height = Math.max(1, Math.round(artboardHeight * scale));
        var canvasSize = [Math.max(CANVAS_MIN_SIZE[0], width), Math.max(CANVAS_MIN_SIZE[1], height)];
        var left = Math.round((canvasSize[0] - width) / 2);
        var top = Math.round((canvasSize[1] - height) / 2);
        return { canvasSize: canvasSize, scale: scale, artboardBox: { left: left, top: top, right: left + width, bottom: top + height } };
    }

    /**
     * 対象の座標を模式図の px に換算し、アイコンの位置を決める
     * @param {Object[]} targets - 対象（背面→前面の順）
     * @param {number[]} artboardRect - アートボードの範囲（pt）
     * @param {Object} view - createSchematicView() の戻り値
     * @returns {void}
     */
    function layoutTargets(targets, artboardRect, view) {
        var placedIcons = {};
        var i;
        /* 前面のものから中央に置き、背景など背面の大きいものは空いている端に回す
           Front objects get their center first; large objects behind them move to a free edge */
        for (i = targets.length - 1; i >= 0; i--) {
            var target = targets[i];
            eachSchematicOutline(target.shapes, function (outline) {
                for (var j = 0; j < outline.points.length; j++) {
                    outline.points[j] = [
                        view.artboardBox.left + (outline.points[j][0] - artboardRect[0]) * view.scale,
                        view.artboardBox.top + (artboardRect[1] - outline.points[j][1]) * view.scale
                    ];
                }
            });
            target.canvasBox = getSchematicCanvasBox(target.shapes, target.isGroup);
            if (wasTargetLocked(target)) target.iconBox = placeLockIcon(target.canvasBox, view.artboardBox, placedIcons);
        }
        /* ロックされていないものの位置は、残りの空いているところに決めておく / objects not locked yet take the remaining space */
        for (i = targets.length - 1; i >= 0; i--) {
            if (!targets[i].iconBox) targets[i].iconBox = placeLockIcon(targets[i].canvasBox, view.artboardBox, placedIcons);
        }
    }

    /**
     * アイコンの位置を、図形の中央・四隅・四辺のうち、ほかのアイコンと重ならないところに決める
     * @param {Object} canvasBox - 図形の範囲（px）
     * @param {Object} artboardBox - アートボードの範囲（px）
     * @param {Object} placedIcons - 置いたアイコン（マス目の番号 → 範囲の配列）。決めた位置を書き加える
     * @returns {{left: number, top: number, right: number, bottom: number}} アイコンの範囲（px）
     */
    function placeLockIcon(canvasBox, artboardBox, placedIcons) {
        var anchors = [[0.5, 0.5], [0, 0], [1, 0], [0, 1], [1, 1], [0.5, 0], [0.5, 1], [0, 0.5], [1, 0.5]];
        /* アートボードの中に見えている部分に置く / stay within the part visible on the artboard */
        var left = Math.max(canvasBox.left, artboardBox.left), right = Math.min(canvasBox.right, artboardBox.right);
        var top = Math.max(canvasBox.top, artboardBox.top), bottom = Math.min(canvasBox.bottom, artboardBox.bottom);
        var centerBox = null;
        for (var i = 0; i < anchors.length; i++) {
            var iconLeft = getIconPosition(left, right, LOCK_TILE_SIZE[0], anchors[i][0]);
            var iconTop = getIconPosition(top, bottom, LOCK_TILE_SIZE[1], anchors[i][1]);
            var iconBox = { left: iconLeft, top: iconTop, right: iconLeft + LOCK_TILE_SIZE[0], bottom: iconTop + LOCK_TILE_SIZE[1] };
            if (!centerBox) centerBox = iconBox;
            if (reserveIconBox(iconBox, placedIcons)) return iconBox;
        }
        return centerBox;
    }

    /**
     * 範囲の中での、アイコンの左端（または上端）を返す。範囲がアイコンより小さいときは中央に置く
     * @param {number} start - 範囲の左端（上端）
     * @param {number} end - 範囲の右端（下端）
     * @param {number} iconLength - アイコンの幅（高さ）
     * @param {number} ratio - 0＝始め、0.5＝中央、1＝終わり
     * @returns {number} 位置（px、整数）
     */
    function getIconPosition(start, end, iconLength, ratio) {
        var freeLength = end - start - iconLength - LOCK_TILE_INSET * 2;
        if (freeLength <= 0) return Math.round((start + end - iconLength) / 2);
        return Math.round(start + LOCK_TILE_INSET + freeLength * ratio);
    }

    /**
     * ほかのアイコンと重ならなければ、その位置を予約する（近くのマス目だけを調べる）
     * @param {Object} iconBox - アイコンの範囲（px）
     * @param {Object} placedIcons - 置いたアイコン
     * @returns {boolean} 予約できたら true
     */
    function reserveIconBox(iconBox, placedIcons) {
        var column = Math.floor(iconBox.left / LOCK_TILE_SIZE[0]);
        var row = Math.floor(iconBox.top / LOCK_TILE_SIZE[1]);
        for (var i = column - 1; i <= column + 1; i++) {
            for (var j = row - 1; j <= row + 1; j++) {
                var nearIcons = placedIcons[i + "," + j] || [];
                for (var k = 0; k < nearIcons.length; k++) {
                    if (iconBox.left < nearIcons[k].right && iconBox.right > nearIcons[k].left &&
                        iconBox.top < nearIcons[k].bottom && iconBox.bottom > nearIcons[k].top) return false;
                }
            }
        }
        var cellKey = column + "," + row;
        if (!placedIcons[cellKey]) placedIcons[cellKey] = [];
        placedIcons[cellKey].push(iconBox);
        return true;
    }

    /**
     * ロックされているものの配色を返す（図形の配色をオレンジ色に替える）
     * @param {Object} baseColors - getSchematicColors() の戻り値
     * @returns {Object} 名前 → RGBA
     */
    function getLockedColors(baseColors) {
        var lockedColors = {};
        for (var colorName in baseColors) {
            if (baseColors.hasOwnProperty(colorName)) lockedColors[colorName] = baseColors[colorName];
        }
        var fillColor = isDarkUI() ? [0.42, 0.3, 0.13, 1] : [1, 0.89, 0.7, 1];
        lockedColors.path = lockedColors.text = lockedColors.image = lockedColors.box = fillColor;
        lockedColors.outline = lockedColors.groupFrame = isDarkUI() ? [0.95, 0.65, 0.25, 1] : [0.82, 0.48, 0.05, 1];
        return lockedColors;
    }

    /**
     * 錠前のアイコンを描く。ロック中はオレンジ色の下地、解除したものは白抜きで、つるの右側が開いた形にする
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Object} iconBox - アイコンの範囲（px）
     * @param {boolean} isLocked - ロックされているか
     * @returns {void}
     */
    function drawLockIcon(canvasGraphics, iconBox, isLocked) {
        var tileColor = isLocked ? [0.82, 0.48, 0.05, 1] : [1, 1, 1, 1];
        var iconColor = isLocked ? [1, 1, 1, 1] : [0.45, 0.45, 0.45, 1];
        var left = iconBox.left + 3;
        var top = iconBox.top + 3;
        fillThumbnailRect(canvasGraphics, iconBox.left, iconBox.top, LOCK_TILE_SIZE[0], LOCK_TILE_SIZE[1], tileColor);
        strokeThumbnailRect(canvasGraphics, iconBox.left, iconBox.top, LOCK_TILE_SIZE[0], LOCK_TILE_SIZE[1], isLocked ? tileColor : iconColor);
        fillThumbnailRect(canvasGraphics, left + 3, top, 4, 1, iconColor);                     /* つるの上 / top of the shackle */
        fillThumbnailRect(canvasGraphics, left + 2, top + 1, 1, 4, iconColor);                 /* つるの左 / left of the shackle */
        fillThumbnailRect(canvasGraphics, left + 7, top + 1, 1, isLocked ? 4 : 2, iconColor);  /* つるの右 / right of the shackle */
        fillThumbnailRect(canvasGraphics, left, top + 5, 10, 7, iconColor);                    /* 本体 / body */
    }

    /**
     * アートボードの模式図を追加する。クリックでロックとロック解除を切り替える
     * @param {Window} parent - 追加先
     * @param {{targets: Object[], locks: Object[]}} collected - collectLockTargets() の戻り値
     * @param {Object} view - createSchematicView() の戻り値
     * @param {Function} onChange - ロックが変わったときに呼ぶ関数
     * @returns {Group} 描画域
     */
    function addLockCanvas(parent, collected, view, onChange) {
        var targets = collected.targets;
        var baseColors = getSchematicColors();
        var lockedColors = getLockedColors(baseColors);
        baseColors.groupFrame = baseColors.outline; /* オレンジ色はロック中だけに使う / keep orange for locked objects only */
        var artboardBox = view.artboardBox;

        /* 対象を1つ描く。グループの中のものは、ほかを隠さないように輪郭だけにする
           Draw one target; those inside a group are outlined only, so they hide nothing */
        function drawTarget(canvasGraphics, target) {
            var isLocked = isTargetLocked(target);
            if (target.container && (!isLocked || !isTargetReachable(target))) return;
            var colors = isLocked ? lockedColors : baseColors;
            if (target.isGroup) drawSchematicGroupFrame(canvasGraphics, target, 0, 0, colors, 1);
            for (var i = 0; i < target.shapes.length; i++) {
                var shape = target.shapes[i];
                if (target.container) shape = { kind: shape.kind, outlines: shape.outlines, filled: false, text: "" };
                drawSchematicShape(canvasGraphics, shape, colors, 1, colors.outline);
            }
        }

        var lockCanvas = addThumbnailCanvas(parent, view.canvasSize, function (canvasGraphics, canvasWidth, canvasHeight) {
            var i;
            fillThumbnailRect(canvasGraphics, 0, 0, canvasWidth, canvasHeight, baseColors.background);
            for (i = 0; i < targets.length; i++) drawTarget(canvasGraphics, targets[i]);
            /* アートボードの外にはみ出した部分を覆う / cover what sticks out of the artboard */
            if (artboardBox.left > 0) {
                fillThumbnailRect(canvasGraphics, 0, 0, artboardBox.left, canvasHeight, baseColors.lineFill);
                fillThumbnailRect(canvasGraphics, artboardBox.right, 0, canvasWidth - artboardBox.right, canvasHeight, baseColors.lineFill);
            }
            if (artboardBox.top > 0) {
                fillThumbnailRect(canvasGraphics, 0, 0, canvasWidth, artboardBox.top, baseColors.lineFill);
                fillThumbnailRect(canvasGraphics, 0, artboardBox.bottom, canvasWidth, canvasHeight - artboardBox.bottom, baseColors.lineFill);
            }
            strokeThumbnailRect(canvasGraphics, artboardBox.left, artboardBox.top,
                artboardBox.right - artboardBox.left, artboardBox.bottom - artboardBox.top, baseColors.frame);
            for (i = 0; i < targets.length; i++) {
                if (hasVisibleIcon(targets[i])) drawLockIcon(canvasGraphics, targets[i].iconBox, isTargetLocked(targets[i]));
            }
        });
        lockCanvas.addEventListener("mousedown", function (mouseEvent) {
            var clickedTarget = findTargetAtPoint(targets, mouseEvent.clientX, mouseEvent.clientY);
            if (!clickedTarget) return;
            toggleTargetLock(clickedTarget);
            redrawThumbnailCanvas(lockCanvas);
            onChange();
        });
        return lockCanvas;
    }

    /**
     * クリックした位置の対象を返す。アイコンを優先し、なければ前面の図形から探す
     * @param {Object[]} targets - 対象（背面→前面の順）
     * @param {number} x - 横の位置（px）
     * @param {number} y - 縦の位置（px）
     * @returns {Object|null} 対象（なければ null）
     */
    function findTargetAtPoint(targets, x, y) {
        var i;
        for (i = targets.length - 1; i >= 0; i--) {
            var iconBox = targets[i].iconBox;
            if (hasVisibleIcon(targets[i]) &&
                x >= iconBox.left && x <= iconBox.right && y >= iconBox.top && y <= iconBox.bottom) return targets[i];
        }
        for (i = targets.length - 1; i >= 0; i--) {
            if (!isTargetReachable(targets[i])) continue;
            for (var j = 0; j < targets[i].shapes.length; j++) {
                if (isPointNearSchematicShape(targets[i].shapes[j], x, y)) return targets[i];
            }
        }
        return null;
    }

    // =========================================
    // ダイアログ / Dialog
    // =========================================

    /**
     * 模式図のダイアログを表示する
     * @param {{targets: Object[], locks: Object[]}} collected - collectLockTargets() の戻り値。クリックの結果を locks に書き込む
     * @param {number[]} artboardRect - アートボードの範囲（pt）
     * @returns {boolean} ［OK］なら true
     */
    function showLockDialog(collected, artboardRect) {
        var view = createSchematicView(artboardRect);
        layoutTargets(collected.targets, artboardRect, view);

        var lockDialog = new Window("dialog", getLabel(LABELS.dialog.title));
        setupWindow(lockDialog);

        var schematicGroup = lockDialog.add("group");
        schematicGroup.orientation = "column";
        schematicGroup.alignChildren = ["center", "top"];
        addLockCanvas(schematicGroup, collected, view, updateLockedCount);

        var howToText = lockDialog.add("statictext", undefined, getLabel(LABELS.message.howToToggle));
        howToText.helpTip = getLabel(LABELS.tooltip.howToToggle); /* 模式図に付けると図形を隠すので、説明文に付ける / a tip on the schematic would cover the shapes */
        /* ロックすると数が増えるので、広めに確保する / leave room for the count to grow */
        var lockedCountText = lockDialog.add("statictext", undefined, labelValueText(LABELS.fieldLabel.lockedCount, "00000"));

        var buttonRow = addButtonRow(lockDialog);
        buttonRow.rightGroup.add("button", undefined, getLabel(LABELS.button.cancel), { name: "cancel" });
        buttonRow.rightGroup.add("button", undefined, getLabel(LABELS.button.ok), { name: "ok" });

        function updateLockedCount() {
            lockedCountText.text = labelValueText(LABELS.fieldLabel.lockedCount, countLockedTargets(collected.targets));
        }
        lockDialog.onShow = updateLockedCount;

        alignRightOnlyButtonRow(buttonRow);
        addVersionFooter(lockDialog);
        prepareDialogWindow(lockDialog, SCRIPT_NAME);
        return lockDialog.show() === 1;
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 現在のアートボードを読み取り、ダイアログで切り替えたロックを反映する
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel(LABELS.alert.noDocument));
            return;
        }
        var doc = app.activeDocument;
        var artboardRect, collected;
        /* アートボードとオブジェクトの座標をそろえて読む / read the artboard and the objects in the same coordinate system */
        var savedCoordinateSystem = app.coordinateSystem;
        app.coordinateSystem = CoordinateSystem.DOCUMENTCOORDINATESYSTEM;
        try {
            artboardRect = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
            collected = collectLockTargets(doc, artboardRect);
        } finally {
            app.coordinateSystem = savedCoordinateSystem;
        }
        if (collected.targets.length === 0) {
            alert(getLabel(LABELS.alert.noObjects));
            return;
        }
        if (!showLockDialog(collected, artboardRect)) return;
        try {
            applyLockChanges(collected.locks);
        } catch (e) {
            alert(getLabel(LABELS.alert.failed) + e);
        }
    }

    main();

})();
