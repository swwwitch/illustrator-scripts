#target illustrator
#targetengine "SmartTextSplitterEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.SmartTextSplitter
Meta-Default-language=ja
Name=書式を保ったまま1文字ずつのテキストフレームに分割
Name[en]=Split a text frame into one frame per character
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=2.0.17
Release-Date=2026-02-16
Tags=text,テキスト
X-com.swwwitch-Script-Name=SmartTextSplitter
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartTextSplitter.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SmartTextSplitter.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/SmartTextSplitter.jsx
Description-BEGIN
[ja]
選択したテキストフレームを、書式を保ったまま1文字ごとのテキストフレームへ分割します。
[en]
Splits the selected text frame into one text frame per character, preserving the formatting.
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
    "Version": "2.0.17",
    "Name": "書式を保ったまま1文字ずつのテキストフレームに分割",
    "X-com.swwwitch-Script-Name": "SmartTextSplitter",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartTextSplitter.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SmartTextSplitter.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/SmartTextSplitter.jsx"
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

    /* ダイアログを開いたときの初期状態 / Initial state of the dialog */
    var DEFAULT_KEEP_STYLE           = true;   /* 書式を保持 / Keep style */
    var DEFAULT_KEEP_SPACES          = false;  /* スペースを残す / Keep spaces */
    var DEFAULT_CONVERT_TO_AREA_TEXT = false;  /* エリア内文字に変換 / Convert to area type */
    var DEFAULT_MERGE_AREA_TEXT      = false;  /* エリア内文字を連結 / Merge area text */
    var DEFAULT_GROUP_MODE           = "all";  /* グループ化："none" / "line" / "all" / Grouping */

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
            title: { ja: "テキスト分割", en: "Text Split" }
        },
        panel: {
            options: { ja: "オプション", en: "Options" },
            grouping: { ja: "グループ化", en: "Grouping" }
        },
        checkbox: {
            keepStyle: { ja: "書式を保持", en: "Keep style" },
            keepSpaces: { ja: "スペースを残す", en: "Keep spaces" },
            convertToAreaText: { ja: "エリア内文字に変換", en: "Convert to area type" },
            mergeAreaText: { ja: "エリア内文字を連結", en: "Merge area text" }
        },
        radio: {
            groupNone: { ja: "グループ化しない", en: "Do not group" },
            groupLine: { ja: "行ごとにグループ化", en: "Group each line" },
            groupAll: { ja: "全体をグループ化", en: "Group all" }
        },
        button: {
            ok: { ja: "OK", en: "OK" },
            cancel: { ja: "キャンセル", en: "Cancel" }
        },
        tooltip: {
            keepStyle: { ja: "分割前の文字の書式を、分けたあとのテキストにも引き継ぎます。", en: "Carries the character formatting over to the split text." },
            keepSpaces: { ja: "区切りに使ったスペースを、分けたテキストに残します。", en: "Keeps the separating spaces in the split text." },
            convertToAreaText: { ja: "分けたテキストをポイント文字ではなくエリア内文字にします。", en: "Makes the split text area type instead of point type." },
            mergeAreaText: { ja: "エリア内文字どうしを1つのテキストにつなげます。", en: "Joins area text frames into a single text object." },
            groupNone: { ja: "分けたテキストをそのまま並べます。", en: "Leaves the split text ungrouped." },
            groupLine: { ja: "同じ行から分けたテキストを、行ごとにグループにします。", en: "Groups the pieces from each line together." },
            groupAll: { ja: "分けたテキストをすべて1つのグループにします。", en: "Puts all the split text into one group." }
        }
    };

    // =========================================
    // 分割の設定 / Split options
    // =========================================

    /* ダイアログの［OK］で上書きする分割の設定 / Split options, overwritten by the dialog's OK */
    var splitOptions = {
        keepStyle: DEFAULT_KEEP_STYLE,
        keepSpaces: DEFAULT_KEEP_SPACES,
        convertToAreaText: DEFAULT_CONVERT_TO_AREA_TEXT,
        mergeAreaText: DEFAULT_MERGE_AREA_TEXT,
        groupMode: DEFAULT_GROUP_MODE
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

    // =========================================
    // ダイアログ / Dialog
    // =========================================

    /**
     * パネルを追加する
     * @param {Window} parentWindow - 追加先のダイアログ
     * @param {string} titlePath - パネル見出しのラベルキー
     * @returns {Panel} 追加したパネル
     */
    function addPanel(parentWindow, titlePath) {
        var addedPanel = parentWindow.add("panel", undefined, getLabel(titlePath));
        setupPanel(addedPanel, 6);
        addedPanel.alignChildren = ["left", "top"];
        return addedPanel;
    }

    /**
     * チェックボックスかラジオボタンを、LABELS のキーで tooltip 付きで追加する
     * @param {Panel|Group} parentContainer - 追加先
     * @param {string} controlType - "checkbox" / "radiobutton"
     * @param {string} labelKey - LABELS.checkbox（または LABELS.radio）と LABELS.tooltip のキー
     * @returns {Checkbox|RadioButton} 追加したコントロール
     */
    function addLabeledControl(parentContainer, controlType, labelKey) {
        var labelCategory = (controlType === "radiobutton") ? "radio." : "checkbox.";
        var addedControl = parentContainer.add(controlType, undefined, getLabel(labelCategory + labelKey));
        addedControl.helpTip = getLabel("tooltip." + labelKey);
        return addedControl;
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
     * ダイアログを組み立てる（イベントは showSplitDialog() で結び付ける）
     * @returns {Object} ダイアログと各コントロール
     */
    function buildDialog() {
        var splitDialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(splitDialog);

        /* パネルの並び：オプション → グループ化 / Panel order: Options → Grouping */
        var optionsPanel = addPanel(splitDialog, "panel.options");
        var keepStyleCheckbox = addLabeledControl(optionsPanel, "checkbox", "keepStyle");
        keepStyleCheckbox.value = DEFAULT_KEEP_STYLE;
        var keepSpacesCheckbox = addLabeledControl(optionsPanel, "checkbox", "keepSpaces");
        keepSpacesCheckbox.value = DEFAULT_KEEP_SPACES;
        var convertToAreaTextCheckbox = addLabeledControl(optionsPanel, "checkbox", "convertToAreaText");
        convertToAreaTextCheckbox.value = DEFAULT_CONVERT_TO_AREA_TEXT;
        var mergeAreaTextCheckbox = addLabeledControl(optionsPanel, "checkbox", "mergeAreaText");
        mergeAreaTextCheckbox.value = DEFAULT_MERGE_AREA_TEXT;

        var groupingPanel = addPanel(splitDialog, "panel.grouping");
        var groupNoneRadio = addLabeledControl(groupingPanel, "radiobutton", "groupNone");
        var groupLineRadio = addLabeledControl(groupingPanel, "radiobutton", "groupLine");
        var groupAllRadio = addLabeledControl(groupingPanel, "radiobutton", "groupAll");
        groupNoneRadio.value = (DEFAULT_GROUP_MODE === "none");
        groupLineRadio.value = (DEFAULT_GROUP_MODE === "line");
        groupAllRadio.value = (DEFAULT_GROUP_MODE === "all");

        var buttonRow = addButtonRow(splitDialog);
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);

        return {
            splitDialog: splitDialog,
            keepStyleCheckbox: keepStyleCheckbox,
            keepSpacesCheckbox: keepSpacesCheckbox,
            convertToAreaTextCheckbox: convertToAreaTextCheckbox,
            mergeAreaTextCheckbox: mergeAreaTextCheckbox,
            groupNoneRadio: groupNoneRadio,
            groupLineRadio: groupLineRadio,
            btnOK: btnOK,
            btnCancel: btnCancel
        };
    }

    /**
     * ダイアログの状態を分割の設定にまとめる
     * @param {Object} dialogControls - buildDialog() の戻り値
     * @returns {Object} 分割の設定（keepStyle / keepSpaces / convertToAreaText / mergeAreaText / groupMode）
     */
    function readSplitOptions(dialogControls) {
        var convertToAreaText = !!dialogControls.convertToAreaTextCheckbox.value;
        return {
            keepStyle: !!dialogControls.keepStyleCheckbox.value,
            keepSpaces: !!dialogControls.keepSpacesCheckbox.value,
            convertToAreaText: convertToAreaText,
            mergeAreaText: convertToAreaText && !!dialogControls.mergeAreaTextCheckbox.value,
            groupMode: dialogControls.groupNoneRadio.value ? "none" : (dialogControls.groupLineRadio.value ? "line" : "all")
        };
    }

    /**
     * ダイアログを表示し、［OK］で選択中のテキストを分割する（分割はダイアログを閉じる前に行う）
     * @returns {void}
     */
    function showSplitDialog() {
        var dialogControls = buildDialog();
        var splitDialog = dialogControls.splitDialog;
        var convertToAreaTextCheckbox = dialogControls.convertToAreaTextCheckbox;
        var mergeAreaTextCheckbox = dialogControls.mergeAreaTextCheckbox;

        /**
         * 連結は「エリア内文字に変換」がONのときだけ有効にする
         * @returns {void}
         */
        function syncAreaOptionsEnabled() {
            mergeAreaTextCheckbox.enabled = !!convertToAreaTextCheckbox.value;
            if (!mergeAreaTextCheckbox.enabled) mergeAreaTextCheckbox.value = false;
        }

        convertToAreaTextCheckbox.onClick = syncAreaOptionsEnabled;
        syncAreaOptionsEnabled();

        dialogControls.btnOK.onClick = function () {
            splitOptions = readSplitOptions(dialogControls);
            /* 分割中の失敗は黙って閉じる / Any failure during the split is ignored */
            try { splitSelectedTextFrames(); } catch (e) { }
            splitDialog.close(1);
        };
        dialogControls.btnCancel.onClick = function () {
            splitDialog.close(0);
        };

        addVersionFooter(splitDialog);
        prepareDialogWindow(splitDialog, SCRIPT_NAME);
        splitDialog.show();
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 選択中のテキストフレームを1文字ずつに分割する
     * @returns {void}
     */
    function splitSelectedTextFrames() {
        if (app.documents.length === 0) return;

        var doc = app.activeDocument;
        var currentSelection = doc.selection;
        if (!currentSelection || currentSelection.length === 0) return;

        /* TextFrame のみ抽出 / Collect TextFrames only */
        var targetFrames = [];
        for (var i = 0; i < currentSelection.length; i++) {
            var selectedItem = currentSelection[i];
            if (selectedItem && selectedItem.typename === "TextFrame") targetFrames.push(selectedItem);
        }

        for (var k = 0; k < targetFrames.length; k++) {
            // 「書式を保持」OFF: 分割前に書式を整理（先頭文字のフォント情報のみ保持）
            if (!splitOptions.keepStyle) {
                try { stripStyleKeepFirstFont(targetFrames[k]); } catch (e) { }
            }
            /* 1つのフレームで失敗しても残りを処理する / One failing frame must not stop the rest */
            try { splitTextFrameHighPrecision(targetFrames[k]); } catch (e2) { }
        }
    }

    // =========================================
    // 属性の読み書き / Attribute helpers
    // =========================================

    /**
     * 文字属性を1つ書き込む（失敗しても続ける）
     * @param {CharacterAttributes} targetAttributes - 書き込み先
     * @param {string} propertyName - 属性名
     * @param {*} value - 書き込む値
     * @returns {void}
     */
    function setAttributeSafely(targetAttributes, propertyName, value) {
        try { targetAttributes[propertyName] = value; } catch (e) { }
    }

    /**
     * 文字属性を1つコピーする（失敗しても続ける）
     * @param {CharacterAttributes} targetAttributes - コピー先
     * @param {CharacterAttributes} sourceAttributes - コピー元
     * @param {string} propertyName - 属性名
     * @returns {void}
     */
    function copyAttributeSafely(targetAttributes, sourceAttributes, propertyName) {
        try { targetAttributes[propertyName] = sourceAttributes[propertyName]; } catch (e) { }
    }

    /**
     * 文字属性を1つ読む
     * @param {CharacterAttributes} sourceAttributes - 読み取り元
     * @param {string} propertyName - 属性名
     * @returns {*} 属性の値（読めなければ null）
     */
    function readAttributeSafely(sourceAttributes, propertyName) {
        var attributeValue = null;
        try { attributeValue = sourceAttributes[propertyName]; } catch (e) { attributeValue = null; }
        return attributeValue;
    }

    /**
     * エリア内文字かを返す（種類が読めなければ false）
     * @param {TextFrame} textFrame - 調べるテキストフレーム
     * @returns {boolean} エリア内文字なら true
     */
    function isAreaTextSafely(textFrame) {
        try { return textFrame.kind === TextType.AREATEXT; } catch (e) { return false; }
    }

    // =========================================
    // 書式削除（先頭文字のフォント情報だけ保持）/ Style reset
    // =========================================

    /**
     * 文字属性を先頭文字のフォント・サイズ、黒（K100）にそろえ、それ以外を初期化する（できる範囲で）
     * @param {CharacterAttributes} targetAttributes - 対象の文字属性
     * @param {TextFont|null} keepFont - そろえるフォント
     * @param {number|null} keepSize - そろえるサイズ
     * @returns {void}
     */
    function resetCharacterFormatting(targetAttributes, keepFont, keepSize) {
        if (keepFont) setAttributeSafely(targetAttributes, "textFont", keepFont);
        if (keepSize != null) setAttributeSafely(targetAttributes, "size", keepSize);

        // テキストカラーを黒に統一
        try {
            var blackColor = new GrayColor();
            blackColor.gray = 100; // K100
            targetAttributes.fillColor = blackColor;
        } catch (e) { }

        setAttributeSafely(targetAttributes, "baselineShift", 0);
        setAttributeSafely(targetAttributes, "horizontalScale", 100);
        setAttributeSafely(targetAttributes, "verticalScale", 100);
        setAttributeSafely(targetAttributes, "rotation", 0);
        setAttributeSafely(targetAttributes, "tracking", 0);

        // カーニング/行送り
        /* メトリクスは AutoKernType.AUTO（KerningMethod は Illustrator に無い）/ Metrics is AutoKernType.AUTO; Illustrator has no KerningMethod */
        try { targetAttributes.kerningMethod = AutoKernType.AUTO; } catch (e2) { }
        setAttributeSafely(targetAttributes, "autoLeading", true);
    }

    /**
     * 書式を削除する（先頭文字のフォントとサイズだけ残す）
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {void}
     */
    function stripStyleKeepFirstFont(textFrame) {
        if (!textFrame || textFrame.typename !== "TextFrame") return;

        var textCharacters = null;
        var firstAttributes = null;
        var frameAttributes = null;
        /* 読めなければ何もしない / Give up when the text cannot be read */
        try {
            var fullRange = textFrame.textRange;
            textCharacters = fullRange.characters;
            if (!textCharacters || textCharacters.length < 1) return;
            firstAttributes = textCharacters[0].characterAttributes;
            frameAttributes = fullRange.characterAttributes;
        } catch (e) { return; }
        if (!firstAttributes || !frameAttributes) return;

        // 先頭文字のフォント情報を保持（実用上、サイズも保持）
        var keepFont = readAttributeSafely(firstAttributes, "textFont");
        var keepSize = readAttributeSafely(firstAttributes, "size");

        resetCharacterFormatting(frameAttributes, keepFont, keepSize);

        // 文字単位の回転/変形が残るケースがあるので、個別にも念押し
        for (var i = 0; i < textCharacters.length; i++) {
            var characterAttributes = null;
            try { characterAttributes = textCharacters[i].characterAttributes; } catch (e2) { characterAttributes = null; }
            if (!characterAttributes) continue;
            resetCharacterFormatting(characterAttributes, keepFont, keepSize);
        }
    }

    // =========================================
    // 高精度分割 / High precision split
    // =========================================

    /**
     * 作ったテキストフレームを後処理する（エリア内文字に変換・連結・グループ化）し、計算用アウトラインと元のフレームを消す
     * @param {TextFrame[]} createdFrames - 分割で作ったテキストフレーム
     * @param {TextFrame} sourceFrame - 分割元のテキストフレーム
     * @param {Object} [outlineInfo] - buildOutlineCharBounds() の戻り値（高精度分割のときだけ）
     * @returns {void}
     */
    function finishSplit(createdFrames, sourceFrame, outlineInfo) {
        var finishedFrames = createdFrames;

        // エリア内文字に変換（UI設定 or マージ時）
        try { if (splitOptions.convertToAreaText || splitOptions.mergeAreaText) finishedFrames = convertTextFramesToAreaText(finishedFrames); } catch (e) { }

        // エリア内文字を連結（スレッド化）
        try { if (splitOptions.mergeAreaText) finishedFrames = threadAreaTextFrames(finishedFrames); } catch (e2) { }

        // グループ化（UI設定）
        try { applyGroupingByMode(finishedFrames, splitOptions.groupMode); } catch (e3) { }

        // 計算用アウトラインを削除
        removeOutlineInfo(outlineInfo);

        // 元のTextFrameを削除
        try { sourceFrame.remove(); } catch (e4) { }
    }

    /**
     * 高精度分割をやめて、作りかけのフレームと計算用アウトラインを片付け、幅の積算による分割に切り替える
     * @param {TextFrame[]} createdFrames - ここまでに作ったテキストフレーム
     * @param {Object} outlineInfo - buildOutlineCharBounds() の戻り値
     * @param {TextFrame} textFrame - 分割元のテキストフレーム
     * @returns {void}
     */
    function fallBackToWidthSplit(createdFrames, outlineInfo, textFrame) {
        removeItems(createdFrames);
        removeOutlineInfo(outlineInfo);
        splitTextFrameFallback(textFrame);
    }

    /**
     * テキストフレームを、アウトラインで測った文字の位置に合わせて1文字ずつに分割する
     * （スペースを残すとき・アウトラインが取れないときは幅の積算による分割）
     * @param {TextFrame} textFrame - 分割するテキストフレーム
     * @returns {void}
     */
    function splitTextFrameHighPrecision(textFrame) {
        if (!textFrame || textFrame.typename !== "TextFrame") return;

        // スペースを残す場合、アウトラインbounds方式ではスペース位置を保持できないためフォールバックに切替
        if (splitOptions.keepSpaces) {
            splitTextFrameFallback(textFrame);
            return;
        }

        var textCharacters = null;
        var characterCount = 0;
        /* 読めなければ何もしない / Give up when the text cannot be read */
        try {
            textCharacters = textFrame.textRange.characters;
            characterCount = textCharacters.length;
        } catch (e) { return; }
        if (!characterCount || characterCount <= 0) return;

        /* アウトライン bounds を利用 / Use outline bounds */
        var outlineInfo = null;
        try {
            outlineInfo = buildOutlineCharBounds(textFrame);
        } catch (e2) {
            outlineInfo = null;
        }

        if (!(outlineInfo && outlineInfo.ok && outlineInfo.boundsList && outlineInfo.boundsList.length > 0)) {
            /* フォールバック / Fallback */
            splitTextFrameFallback(textFrame);
            return;
        }

        var boundsList = outlineInfo.boundsList;
        var targetLayer = textFrame.layer;

        // スペースはアウトライン側に存在しないため、boundsList は「可視文字のみ」として扱う
        // textCharacters は元テキストの全文字（スペース含む）なので、インデックスを分けて走査する
        var createdFrames = [];
        var boundsIndex = 0; // boundsList index（可視文字用）

        for (var i = 0; i < characterCount; i++) {
            var sourceCharacter = null;
            var characterText = "";
            /* 読めない文字は飛ばす / Skip characters that cannot be read */
            try {
                sourceCharacter = textCharacters[i];
                characterText = sourceCharacter.contents;
            } catch (e3) { continue; }
            if (!sourceCharacter || characterText === "") continue;

            // スペース/タブ/改行などは完全に無視（生成しない / boundsも消費しない）
            if (isIgnoredSpaceChar(characterText)) continue;

            // 可視文字に対して bounds が不足したら、この方式は成立しないのでフォールバック
            if (boundsIndex >= boundsList.length) {
                fallBackToWidthSplit(createdFrames, outlineInfo, textFrame);
                return;
            }

            // 1文字TextFrameを作成
            var characterFrame = null;
            try {
                characterFrame = targetLayer.textFrames.add();
                characterFrame.contents = characterText;
            } catch (e4) {
                fallBackToWidthSplit(createdFrames, outlineInfo, textFrame);
                return;
            }

            // 文字属性をコピー
            copyCharacterAttributes(characterFrame, sourceCharacter);

            // 元TextFrameの変形（回転/拡縮など）を適用（TextFrame.matrix は読み取り専用のことがある / matrix may be read-only）
            try { characterFrame.matrix = textFrame.matrix; } catch (e5) { }

            // まず元フレーム近傍に置く（大外れ回避）
            try { characterFrame.left = textFrame.left; characterFrame.top = textFrame.top; } catch (e6) { }

            // 目標 bounds に一致するように characterFrame を移動
            try {
                moveTextFrameToMatchBounds(characterFrame, boundsList[boundsIndex]);
            } catch (e7) {
                try { characterFrame.remove(); } catch (e8) { }
                fallBackToWidthSplit(createdFrames, outlineInfo, textFrame);
                return;
            }

            createdFrames.push(characterFrame);
            boundsIndex++;
        }

        finishSplit(createdFrames, textFrame, outlineInfo);
    }

    // =========================================
    // アウトラインboundsの取得 / Outline bounds builder
    // =========================================

    /**
     * テキストフレームを複製してアウトライン化する（複製は消費されるので後片付けする）
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {GroupItem|null} アウトライン（作れなければ null）
     */
    function createOutlineOfDuplicate(textFrame) {
        var duplicateFrame = null;
        try {
            duplicateFrame = textFrame.duplicate(textFrame.parent, ElementPlacement.PLACEATBEGINNING);
        } catch (e) {
            try { duplicateFrame = textFrame.duplicate(textFrame.layer, ElementPlacement.PLACEATBEGINNING); } catch (e2) { duplicateFrame = null; }
        }
        if (!duplicateFrame) return null;

        // アウトライン化
        var outlinedGroup = null;
        try {
            outlinedGroup = duplicateFrame.createOutline();
        } catch (e3) {
            try { duplicateFrame.remove(); } catch (e4) { }
            return null;
        }

        // createOutline 後に複製自体が残る環境があるので消す（消費済みなら例外）
        try { duplicateFrame.remove(); } catch (e5) { }

        return outlinedGroup || null;
    }

    /**
     * アウトラインから1文字ずつの bounds を読み順で取り出す
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {{ok: boolean, outlinedRoot: GroupItem, boundsList: number[][]}} 取り出した bounds（失敗時は ok: false）
     */
    function buildOutlineCharBounds(textFrame) {
        var outlinedGroup = createOutlineOfDuplicate(textFrame);
        if (!outlinedGroup) return { ok: false };

        // outlinedGroup は GroupItem で返ることが多い
        var charItems = [];
        collectCharLikeItems(outlinedGroup, charItems);

        // 取得順は不定なので、座標から読み順に並べ替える
        sortItemsByTextDirection(charItems);

        if (charItems.length === 0) {
            try { outlinedGroup.remove(); } catch (e) { }
            return { ok: false };
        }

        var boundsList = [];
        for (var i = 0; i < charItems.length; i++) {
            /* 字形の無い文字は空のグループで、bounds が例外になる / Glyphless characters throw on geometricBounds */
            try { boundsList.push(charItems[i].geometricBounds); } catch (e2) { }
        }

        return {
            ok: boundsList.length > 0,
            outlinedRoot: outlinedGroup,
            boundsList: boundsList
        };
    }

    /**
     * アウトラインから文字単位のオブジェクトを集める
     * @param {GroupItem} outlinedRoot - アウトラインのグループ
     * @param {PageItem[]} collectedItems - 集めたオブジェクトの入れ物（破壊的に追加）
     * @returns {void}
     */
    function collectCharLikeItems(outlinedRoot, collectedItems) {
        if (!outlinedRoot) return;

        var directItems = [];
        try {
            var rootItems = outlinedRoot.pageItems;
            for (var i = 0; i < rootItems.length; i++) directItems.push(rootItems[i]);
        } catch (e) { }

        if (directItems.length === 1 && directItems[0] && directItems[0].typename === "GroupItem") {
            try {
                var innerItems = directItems[0].pageItems;
                if (innerItems && innerItems.length > 0) {
                    for (var j = 0; j < innerItems.length; j++) collectedItems.push(innerItems[j]);
                    return;
                }
            } catch (e2) { }
        }

        for (var k = 0; k < directItems.length; k++) collectedItems.push(directItems[k]);
    }

    // =========================================
    // 読み順の並べ替え / Reading order
    // =========================================

    /**
     * オブジェクトの bounds と中心・高さをまとめる（bounds が読めないものは除く）
     * @param {PageItem[]} pageItems - 対象のオブジェクト
     * @returns {Object[]} it / L / T / R / B / cx / cy / h / idx を持つ配列
     */
    function collectBoundsEntries(pageItems) {
        var boundsEntries = [];
        for (var i = 0; i < pageItems.length; i++) {
            var pageItem = pageItems[i];
            if (!pageItem) continue;
            var itemBounds = null;
            try { itemBounds = pageItem.geometricBounds; } catch (e) { itemBounds = null; }
            if (!itemBounds || itemBounds.length !== 4) continue;

            var L = itemBounds[0], T = itemBounds[1], R = itemBounds[2], B = itemBounds[3];
            var cx = (L + R) / 2;
            var cy = (T + B) / 2;
            var h = Math.abs(T - B);
            boundsEntries.push({ it: pageItem, L: L, T: T, R: R, B: B, cx: cx, cy: cy, h: h, idx: i });
        }
        return boundsEntries;
    }

    /**
     * bounds のまとまりを Y 方向でクラスタリングし、上→下の行に分ける
     * @param {Object[]} boundsEntries - collectBoundsEntries() の戻り値
     * @returns {{cy: number, items: Object[]}[]} 上→下に並べた行（行内は未整列）
     */
    function clusterEntriesIntoRows(boundsEntries) {
        var rowThreshold = estimateRowThreshold(boundsEntries);

        // 上→下（cy降順）
        boundsEntries.sort(function (p, q) {
            var dy = q.cy - p.cy;
            if (Math.abs(dy) > 0.001) return (dy < 0) ? -1 : 1;
            var dL = p.L - q.L;
            if (Math.abs(dL) > 0.001) return (dL < 0) ? -1 : 1;
            return p.idx - q.idx;
        });

        var rows = [];
        for (var a = 0; a < boundsEntries.length; a++) {
            var currentEntry = boundsEntries[a];
            var placed = false;
            for (var r = 0; r < rows.length; r++) {
                if (Math.abs(currentEntry.cy - rows[r].cy) <= rowThreshold) {
                    rows[r].items.push(currentEntry);
                    rows[r].cy = (rows[r].cy * (rows[r].items.length - 1) + currentEntry.cy) / rows[r].items.length;
                    placed = true;
                    break;
                }
            }
            if (!placed) rows.push({ cy: currentEntry.cy, items: [currentEntry] });
        }

        // 行を上→下
        rows.sort(function (p, q) {
            var dy2 = q.cy - p.cy;
            if (Math.abs(dy2) > 0.001) return (dy2 < 0) ? -1 : 1;
            return 0;
        });
        return rows;
    }

    /**
     * アウトライン側の items を「読み順」に並べ替える（複数行対応。items を書き換える）
     * - まずY（行）でクラスタリングして上→下に並べる
     * - 各行の中は「左端(L)」で左→右
     * - TextFrame.matrix は参照せず、見た目の座標だけで決める
     * @param {PageItem[]} charItems - 並べ替えるオブジェクト
     * @returns {void}
     */
    function sortItemsByTextDirection(charItems) {
        if (!charItems || charItems.length <= 1) return;

        var boundsEntries = collectBoundsEntries(charItems);
        if (boundsEntries.length <= 1) return;

        var rows = clusterEntriesIntoRows(boundsEntries);

        var sortedItems = [];
        for (var ri = 0; ri < rows.length; ri++) {
            var rowItems = rows[ri].items;
            rowItems.sort(function (p, q) {
                var dL2 = p.L - q.L;
                if (Math.abs(dL2) > 0.5) return (dL2 < 0) ? -1 : 1;

                var dT = p.T - q.T;
                if (Math.abs(dT) > 0.5) return (dT < 0) ? 1 : -1;

                var dcx = p.cx - q.cx;
                if (Math.abs(dcx) > 0.5) return (dcx < 0) ? -1 : 1;

                var dcy = p.cy - q.cy;
                if (Math.abs(dcy) > 0.5) return (dcy < 0) ? 1 : -1;

                return p.idx - q.idx;
            });

            for (var j = 0; j < rowItems.length; j++) sortedItems.push(rowItems[j].it);
        }

        for (var k = 0; k < sortedItems.length; k++) charItems[k] = sortedItems[k];
    }

    /**
     * 行分けのしきい値を、高さの中央値の 0.6 倍（最小 2）として求める
     * @param {Object[]} boundsEntries - collectBoundsEntries() の戻り値
     * @returns {number} しきい値（pt）
     */
    function estimateRowThreshold(boundsEntries) {
        var heights = [];
        for (var i = 0; i < boundsEntries.length; i++) {
            if (boundsEntries[i].h && boundsEntries[i].h > 0) heights.push(boundsEntries[i].h);
        }
        if (heights.length === 0) return 8;
        heights.sort(function (firstHeight, secondHeight) { return firstHeight - secondHeight; });
        var medianHeight = heights[Math.floor(heights.length / 2)];
        if (!medianHeight || medianHeight <= 0) medianHeight = heights[0];
        var rowThreshold = medianHeight * 0.6;
        if (rowThreshold < 2) rowThreshold = 2;
        return rowThreshold;
    }

    /**
     * テキストフレームを読み順の行に分ける
     * @param {TextFrame[]} textFrames - 対象のテキストフレーム
     * @returns {TextFrame[][]} 上→下の行ごとに、左→右に並べたテキストフレーム
     */
    function framesToRowsInReadingOrder(textFrames) {
        var boundsEntries = collectBoundsEntries(textFrames);
        if (boundsEntries.length === 0) return [];

        var rows = clusterEntriesIntoRows(boundsEntries);

        // 行内 左→右
        var outRows = [];
        for (var ri = 0; ri < rows.length; ri++) {
            var rowItems = rows[ri].items;
            rowItems.sort(function (p, q) {
                var dL2 = p.L - q.L;
                if (Math.abs(dL2) > 0.5) return (dL2 < 0) ? -1 : 1;

                var dT = p.T - q.T;
                if (Math.abs(dT) > 0.5) return (dT < 0) ? 1 : -1;

                return p.idx - q.idx;
            });

            var rowFrames = [];
            for (var j = 0; j < rowItems.length; j++) rowFrames.push(rowItems[j].it);
            outRows.push(rowFrames);
        }

        return outRows;
    }

    // =========================================
    // 文字の判定 / Character checks
    // =========================================

    /**
     * 半角／全角スペースかを返す
     * @param {string} characterText - 調べる文字
     * @returns {boolean} スペースなら true
     */
    function isSpaceChar(characterText) {
        return (characterText === " " || characterText === "\u3000"); // 半角/全角スペース
    }

    /**
     * 分割で無視する文字かを返す（改行は常に、スペース・タブは「スペースを残す」OFFのとき）
     * @param {string} characterText - 調べる文字
     * @returns {boolean} 無視するなら true
     */
    function isIgnoredSpaceChar(characterText) {
        // 改行（段落終端）は常に無視
        if (characterText === "\r" || characterText === "\n") return true;

        // 「スペースを残す」ONのときは半角/全角スペースは無視しない
        if (splitOptions.keepSpaces && (characterText === " " || characterText === "\u3000")) return false;

        // 既定（OFF）: 半角/全角スペース/タブを無視
        return (characterText === " " || characterText === "\t" || characterText === "\u3000");
    }

    // =========================================
    // ユーティリティ / Utils
    // =========================================

    /**
     * 計算用アウトラインを削除する
     * @param {Object|null} outlineInfo - buildOutlineCharBounds() の戻り値
     * @returns {void}
     */
    function removeOutlineInfo(outlineInfo) {
        if (!outlineInfo) return;
        try { if (outlineInfo.outlinedRoot) outlineInfo.outlinedRoot.remove(); } catch (e) { }
    }

    /**
     * オブジェクトをまとめて削除する（消せないものは飛ばす）
     * @param {PageItem[]} pageItems - 削除するオブジェクト
     * @returns {void}
     */
    function removeItems(pageItems) {
        for (var i = 0; i < pageItems.length; i++) {
            try { pageItems[i].remove(); } catch (e) { }
        }
    }

    /**
     * アウトライン化して測った中心が目標 bounds の中心に来るよう、テキストフレームを移動する
     * @param {TextFrame} characterFrame - 移動するテキストフレーム
     * @param {number[]} targetBounds - 目標の bounds [左, 上, 右, 下]
     * @returns {void}
     */
    function moveTextFrameToMatchBounds(characterFrame, targetBounds) {
        if (!characterFrame || characterFrame.typename !== "TextFrame") return;
        if (!targetBounds || targetBounds.length !== 4) return;

        var outlinedGroup = createOutlineOfDuplicate(characterFrame);
        if (!outlinedGroup) return;

        var currentBounds = null;
        try { currentBounds = outlinedGroup.geometricBounds; } catch (e) { currentBounds = null; }
        try { outlinedGroup.remove(); } catch (e2) { }

        if (!currentBounds || currentBounds.length !== 4) return;

        var currentCenter = boundsCenter(currentBounds);
        var targetCenter = boundsCenter(targetBounds);

        var dx = targetCenter[0] - currentCenter[0];
        var dy = targetCenter[1] - currentCenter[1];

        try {
            characterFrame.left += dx;
            characterFrame.top += dy;
        } catch (e3) {
            try { characterFrame.translate(dx, dy); } catch (e4) { }
        }
    }

    /**
     * bounds の中心を返す
     * @param {number[]} itemBounds - [左, 上, 右, 下]
     * @returns {number[]} 中心 [x, y]
     */
    function boundsCenter(itemBounds) {
        var cx = (itemBounds[0] + itemBounds[2]) / 2;
        var cy = (itemBounds[1] + itemBounds[3]) / 2;
        return [cx, cy];
    }

    /* そのままコピーする文字属性 / Character attributes copied as-is */
    var COPIED_CHARACTER_ATTRIBUTES = ["textFont", "size", "horizontalScale", "verticalScale", "tracking", "baselineShift", "rotation"];

    /**
     * 文字属性をコピーする（属性ごとに失敗しても続ける）
     * @param {TextFrame} targetFrame - コピー先のテキストフレーム
     * @param {TextRange} sourceRange - コピー元の文字（またはテキスト範囲）
     * @returns {void}
     */
    function copyCharacterAttributes(targetFrame, sourceRange) {
        if (!targetFrame || targetFrame.typename !== "TextFrame") return;
        if (!sourceRange) return;

        var sourceAttributes = null;
        try { sourceAttributes = sourceRange.characterAttributes; } catch (e) { sourceAttributes = null; }
        if (!sourceAttributes) return;

        var targetAttributes = null;
        try { targetAttributes = targetFrame.textRange.characterAttributes; } catch (e2) { targetAttributes = null; }
        if (!targetAttributes) return;

        for (var i = 0; i < COPIED_CHARACTER_ATTRIBUTES.length; i++) {
            copyAttributeSafely(targetAttributes, sourceAttributes, COPIED_CHARACTER_ATTRIBUTES[i]);
        }

        try {
            if (sourceAttributes.fillColor && sourceAttributes.fillColor.typename !== "NoColor") targetAttributes.fillColor = sourceAttributes.fillColor;
        } catch (e3) { }
        try {
            if (sourceAttributes.strokeColor && sourceAttributes.strokeColor.typename !== "NoColor") {
                targetAttributes.strokeColor = sourceAttributes.strokeColor;
                targetAttributes.strokeWeight = sourceAttributes.strokeWeight;
            }
        } catch (e4) { }

        copyAttributeSafely(targetAttributes, sourceAttributes, "autoLeading");
        try { if (!sourceAttributes.autoLeading) targetAttributes.leading = sourceAttributes.leading; } catch (e5) { }
        copyAttributeSafely(targetAttributes, sourceAttributes, "kerningMethod");
    }

    // =========================================
    // フォールバック：幅を積算して配置 / Fallback: accumulate widths
    // =========================================

    /**
     * 文字の属性を控える（フォールバック分割で新しいフレームに書き戻す用）
     * @param {TextRange} sourceCharacter - 対象の文字
     * @returns {Object} 文字属性のスナップショット（塗り・線がなしのときは null）
     */
    function snapshotCharacterAttributes(sourceCharacter) {
        var sourceAttributes = sourceCharacter.characterAttributes;
        return {
            textFont: sourceAttributes.textFont,
            size: sourceAttributes.size,
            horizontalScale: sourceAttributes.horizontalScale,
            verticalScale: sourceAttributes.verticalScale,
            tracking: sourceAttributes.tracking,
            baselineShift: sourceAttributes.baselineShift,
            rotation: sourceAttributes.rotation,
            fillColor: (sourceAttributes.fillColor.typename === "NoColor") ? null : sourceAttributes.fillColor,
            strokeColor: (sourceAttributes.strokeColor.typename === "NoColor") ? null : sourceAttributes.strokeColor,
            strokeWeight: sourceAttributes.strokeWeight,
            autoLeading: sourceAttributes.autoLeading,
            leading: sourceAttributes.leading,
            kerningMethod: sourceAttributes.kerningMethod
        };
    }

    /**
     * 1文字分のテキストフレームを作り、先行する文字の幅を積算した位置に置く（失敗すると例外）
     * @param {TextFrame} textFrame - 分割元のテキストフレーム
     * @param {Layer} targetLayer - 作成先のレイヤー
     * @param {number} charIndex - 文字の位置
     * @param {TextRange} sourceCharacter - 対象の文字
     * @param {string} characterText - 対象の文字の内容
     * @returns {TextFrame} 作成したテキストフレーム
     */
    function createCharacterFrame(textFrame, targetLayer, charIndex, sourceCharacter, characterText) {
        var characterAttributes = snapshotCharacterAttributes(sourceCharacter);
        var sourceMatrix = textFrame.matrix;

        var characterFrame = targetLayer.textFrames.add();
        characterFrame.contents = characterText;
        applyAttributes(characterFrame, characterAttributes);

        characterFrame.top = textFrame.top;
        characterFrame.left = textFrame.left;
        characterFrame.matrix = sourceMatrix;

        // 先行文字の幅を積算してオフセットを作る（改行/タブなど無視する文字は数えない）
        var offsetX = 0;
        for (var j = 0; j < charIndex; j++) {
            var precedingCharacter = textFrame.textRange.characters[j];
            var precedingText = precedingCharacter.contents;
            if (isIgnoredSpaceChar(precedingText)) continue;

            var measureFrame = targetLayer.textFrames.add();
            measureFrame.contents = precedingText;
            applyAttributes(measureFrame, {
                textFont: precedingCharacter.characterAttributes.textFont,
                size: precedingCharacter.characterAttributes.size,
                horizontalScale: precedingCharacter.characterAttributes.horizontalScale,
                verticalScale: precedingCharacter.characterAttributes.verticalScale,
                tracking: precedingCharacter.characterAttributes.tracking
            });
            offsetX += measureFrame.width;
            measureFrame.remove();
        }

        var angle = getRotationFromMatrix(sourceMatrix);
        var radians = angle * Math.PI / 180;
        var cosA = Math.cos(radians);
        var sinA = Math.sin(radians);

        characterFrame.left = textFrame.left + offsetX * cosA;
        characterFrame.top = textFrame.top - offsetX * sinA;
        return characterFrame;
    }

    /**
     * 文字の幅を積算して1文字ずつのテキストフレームに分割する
     * @param {TextFrame} textFrame - 分割するテキストフレーム
     * @returns {void}
     */
    function splitTextFrameFallback(textFrame) {
        if (!textFrame || textFrame.typename !== "TextFrame") return;

        var textLength = 0;
        try { textLength = textFrame.textRange.characters.length; } catch (e) { textLength = 0; }
        if (!textLength) return;

        var targetLayer = null;
        try { targetLayer = textFrame.layer; } catch (e2) { targetLayer = null; }
        if (!targetLayer) return;

        var createdFrames = [];
        var i, sourceCharacter, characterText;

        if (splitOptions.keepSpaces) {
            // 「スペースを残す」ONのときは、左→右に走査してスペースを直前の文字に結合する
            var lastFrame = null;
            for (i = 0; i < textLength; i++) {
                /* 1文字で失敗しても残りを処理する / One failing character must not stop the rest */
                try {
                    sourceCharacter = textFrame.textRange.characters[i];
                    characterText = sourceCharacter.contents;

                    // 改行/タブは常に無視
                    if (isIgnoredSpaceChar(characterText)) continue;

                    // スペースは直前の文字に結合
                    if (isSpaceChar(characterText)) {
                        if (lastFrame) {
                            try { lastFrame.contents += characterText; } catch (e3) { }
                        }
                        continue;
                    }

                    // 通常文字: TextFrameを作成して配置
                    lastFrame = createCharacterFrame(textFrame, targetLayer, i, sourceCharacter, characterText);
                    createdFrames.push(lastFrame);
                } catch (e4) { }
            }
        } else {
            for (i = textLength - 1; i >= 0; i--) {
                /* 1文字で失敗しても残りを処理する / One failing character must not stop the rest */
                try {
                    sourceCharacter = textFrame.textRange.characters[i];
                    characterText = sourceCharacter.contents;
                    if (isIgnoredSpaceChar(characterText)) continue;
                    createdFrames.push(createCharacterFrame(textFrame, targetLayer, i, sourceCharacter, characterText));
                } catch (e5) { }
            }
        }

        finishSplit(createdFrames, textFrame);
    }

    /**
     * 控えた文字属性をテキストフレームに書き戻す
     * @param {TextFrame} textFrame - 書き戻し先
     * @param {Object} attributeSnapshot - 文字属性（省略した比率・トラッキングなどは既定値）
     * @returns {void}
     */
    function applyAttributes(textFrame, attributeSnapshot) {
        /* 途中で失敗したらそこまで / Stop at the first failure */
        try {
            var targetAttributes = textFrame.textRange.characterAttributes;
            if (!targetAttributes) return;

            if (attributeSnapshot.textFont) targetAttributes.textFont = attributeSnapshot.textFont;
            if (attributeSnapshot.size) targetAttributes.size = attributeSnapshot.size;
            targetAttributes.horizontalScale = (attributeSnapshot.horizontalScale !== undefined) ? attributeSnapshot.horizontalScale : 100;
            targetAttributes.verticalScale = (attributeSnapshot.verticalScale !== undefined) ? attributeSnapshot.verticalScale : 100;
            targetAttributes.tracking = (attributeSnapshot.tracking !== undefined) ? attributeSnapshot.tracking : 0;
            targetAttributes.baselineShift = (attributeSnapshot.baselineShift !== undefined) ? attributeSnapshot.baselineShift : 0;
            targetAttributes.rotation = (attributeSnapshot.rotation !== undefined) ? attributeSnapshot.rotation : 0;

            if (attributeSnapshot.fillColor) targetAttributes.fillColor = attributeSnapshot.fillColor;
            if (attributeSnapshot.strokeColor) {
                targetAttributes.strokeColor = attributeSnapshot.strokeColor;
                targetAttributes.strokeWeight = attributeSnapshot.strokeWeight;
            }

            if (attributeSnapshot.autoLeading !== undefined) {
                targetAttributes.autoLeading = attributeSnapshot.autoLeading;
                if (!attributeSnapshot.autoLeading && attributeSnapshot.leading) {
                    targetAttributes.leading = attributeSnapshot.leading;
                }
            }

            if (attributeSnapshot.kerningMethod) targetAttributes.kerningMethod = attributeSnapshot.kerningMethod;
        } catch (e) { }
    }

    /**
     * 変形行列から回転角を求める
     * @param {Matrix} sourceMatrix - 変形行列
     * @returns {number} 回転角（度。求められなければ 0）
     */
    function getRotationFromMatrix(sourceMatrix) {
        /* 行列が取れないことがある / The matrix may be unavailable */
        try {
            return Math.atan2(sourceMatrix.mValueB, sourceMatrix.mValueA) * 180 / Math.PI;
        } catch (e) {
            return 0;
        }
    }

    // =========================================
    // エリア内文字への変換 / Area text conversion
    // =========================================

    /**
     * ポイント文字の bounds を枠にしてエリア内文字を作り、内容と主な属性を移す（元は削除）
     * @param {TextFrame} sourceFrame - 変換するテキストフレーム
     * @returns {TextFrame} 作成したエリア内文字（作れなければ sourceFrame）
     */
    function rebuildAsAreaText(sourceFrame) {
        /* 失敗したらそのまま / Keep the original on failure */
        try {
            var frameBounds = sourceFrame.geometricBounds; // [L,T,R,B]
            var L = frameBounds[0], T = frameBounds[1], R = frameBounds[2], B = frameBounds[3];
            var frameWidth = R - L;
            var frameHeight = T - B;
            if (frameWidth <= 0 || frameHeight <= 0) return sourceFrame;

            var sourceLayer = sourceFrame.layer;
            var frameRect = sourceLayer.pathItems.rectangle(T, L, frameWidth, frameHeight);
            frameRect.stroked = false;
            frameRect.filled = false;

            var areaFrame = null;
            try { areaFrame = sourceLayer.textFrames.areaText(frameRect); } catch (e) { areaFrame = null; }
            if (!areaFrame) {
                try { frameRect.remove(); } catch (e2) { }
                return sourceFrame;
            }

            // 内容と主要属性を移植
            try { areaFrame.contents = sourceFrame.contents; } catch (e3) { }
            try { areaFrame.matrix = sourceFrame.matrix; } catch (e4) { }

            // フォント/サイズ/スケール/トラッキング等（可能な範囲）
            var sourceRange = null;
            try { sourceRange = sourceFrame.textRange; } catch (e5) { sourceRange = null; }
            copyCharacterAttributes(areaFrame, sourceRange);

            // 元を削除（frameRect は areaText の枠として保持される）
            try { sourceFrame.remove(); } catch (e6) { }

            return areaFrame;
        } catch (e7) {
            return sourceFrame;
        }
    }

    /**
     * テキストフレームをエリア内文字に変換する（ネイティブAPI → メニューコマンド → bounds から作り直し の順に試す）
     * @param {TextFrame[]} textFrames - 変換するテキストフレーム
     * @returns {TextFrame[]} 変換後のテキストフレーム（変換できなかったものは元のまま）
     */
    function convertTextFramesToAreaText(textFrames) {
        if (!textFrames || textFrames.length === 0) return textFrames;

        // 変換結果のTextFrame配列を返す（失敗時は元を返す）
        var convertedFrames = [];

        // selection を汚さないよう退避
        var doc = null;
        var previousSelection = null;
        try {
            doc = app.activeDocument;
            previousSelection = doc.selection;
        } catch (e) { }

        for (var i = 0; i < textFrames.length; i++) {
            var textFrame = textFrames[i];
            if (!textFrame || textFrame.typename !== "TextFrame") {
                continue;
            }

            // すでにエリア内文字ならそのまま
            if (isAreaTextSafely(textFrame)) {
                convertedFrames.push(textFrame);
                continue;
            }

            // ポイントテキストなら、ネイティブAPIでエリア内文字へ変換（最優先）
            try {
                if (textFrame.kind === TextType.POINTTEXT && textFrame.convertPointObjectToAreaObject) {
                    textFrame.convertPointObjectToAreaObject();
                }
            } catch (e2) { }

            // 変換できたらそのまま採用
            if (isAreaTextSafely(textFrame)) {
                convertedFrames.push(textFrame);
                continue;
            }

            // まずはメニューコマンドで変換を試す（最も見た目を保持できる）
            var menuConvertedFrame = null;
            try {
                if (doc) {
                    doc.selection = [textFrame];
                    try { app.executeMenuCommand('ConvertToAreaType'); } catch (e3) {
                        // 環境差のため別名も試す
                        try { app.executeMenuCommand('ConvertToAreaText'); } catch (e4) { }
                    }
                    if (doc.selection && doc.selection.length === 1 && doc.selection[0].typename === "TextFrame") {
                        menuConvertedFrame = doc.selection[0];
                    }
                }
            } catch (e5) {
                menuConvertedFrame = null;
            }

            if (menuConvertedFrame && menuConvertedFrame.typename === "TextFrame") {
                convertedFrames.push(menuConvertedFrame);
                continue;
            }

            // うまくいかなければ簡易フォールバック: bounds を枠にして areaText を作る
            convertedFrames.push(rebuildAsAreaText(textFrame));
        }

        // selection 復元
        try { if (doc) doc.selection = previousSelection; } catch (e6) { }

        return convertedFrames;
    }

    // =========================================
    // エリア内文字のスレッド化 / Area text threading
    // =========================================

    /**
     * エリア内文字を読み順に連結（スレッド化）する
     * @param {TextFrame[]} textFrames - 対象のテキストフレーム
     * @returns {TextFrame[]} 読み順に並べたエリア内文字（連結しなかったときは textFrames）
     */
    function threadAreaTextFrames(textFrames) {
        if (!textFrames || textFrames.length < 2) return textFrames;

        var doc = null;
        try { doc = app.activeDocument; } catch (e) { doc = null; }
        if (!doc) return textFrames;

        // 読み順で並べ替え（複数行対応）
        var rows = framesToRowsInReadingOrder(textFrames);

        var orderedFrames = [];
        if (rows.length > 0) {
            for (var r = 0; r < rows.length; r++) {
                for (var i = 0; i < rows[r].length; i++) orderedFrames.push(rows[r][i]);
            }
        } else {
            // フォールバック: 入力順
            for (var j = 0; j < textFrames.length; j++) orderedFrames.push(textFrames[j]);
        }

        // エリア内文字だけに絞る（念のため）
        var areaFrames = [];
        for (var k = 0; k < orderedFrames.length; k++) {
            var orderedFrame = orderedFrames[k];
            if (!orderedFrame || orderedFrame.typename !== "TextFrame") continue;
            if (isAreaTextSafely(orderedFrame)) areaFrames.push(orderedFrame);
        }
        if (areaFrames.length < 2) return textFrames;

        // selection を退避して threadTextCreate を実行
        var previousSelection = null;
        try { previousSelection = doc.selection; } catch (e2) { previousSelection = null; }

        try {
            doc.selection = areaFrames;
            // スレッド（連結）
            app.executeMenuCommand('threadTextCreate');
        } catch (e3) {
            // 失敗しても無視
        }

        try { doc.selection = previousSelection; } catch (e4) { }

        // 連結後も参照はそのまま使えるため、並び順（areaFrames）を返す
        return areaFrames;
    }

    // =========================================
    // グループ化 / Grouping
    // =========================================

    /**
     * 設定に応じて、分けたテキストを行ごと・全体でグループにする
     * @param {TextFrame[]} textFrames - 対象のテキストフレーム
     * @param {string} groupMode - "none" / "line" / "all"
     * @returns {void}
     */
    function applyGroupingByMode(textFrames, groupMode) {
        if (!textFrames || textFrames.length < 2) return;
        if (!groupMode || groupMode === "none") return;

        // 読み順で並べ替えた行リストを作る
        var rows = framesToRowsInReadingOrder(textFrames);
        if (rows.length === 0) return;

        if (groupMode === "all") {
            // 全体を1グループ
            var allFrames = [];
            for (var r = 0; r < rows.length; r++) {
                for (var i = 0; i < rows[r].length; i++) allFrames.push(rows[r][i]);
            }
            groupItems(allFrames);
            return;
        }

        if (groupMode === "line") {
            // 各行ごとにグループ
            for (var rr = 0; rr < rows.length; rr++) {
                if (rows[rr].length >= 2) groupItems(rows[rr]);
            }
        }
    }

    /**
     * オブジェクトを同じ階層に作ったグループへ、並び順のまま移す
     * @param {PageItem[]} pageItems - グループにするオブジェクト
     * @returns {GroupItem|null} 作成したグループ（作れなければ null）
     */
    function groupItems(pageItems) {
        if (!pageItems || pageItems.length < 2) return null;

        var parentContainer = null;
        try { parentContainer = pageItems[0].parent; } catch (e) { parentContainer = null; }
        if (!parentContainer) return null;

        var newGroup = null;
        try {
            // 同階層にグループを作る
            if (parentContainer.typename === "Layer") newGroup = parentContainer.groupItems.add();
            else if (parentContainer.groupItems) newGroup = parentContainer.groupItems.add();
            else newGroup = pageItems[0].layer.groupItems.add();
        } catch (e2) {
            try { newGroup = pageItems[0].layer.groupItems.add(); } catch (e3) { newGroup = null; }
        }
        if (!newGroup) return null;

        // 読み順のままグループへ移動
        for (var i = 0; i < pageItems.length; i++) {
            try { pageItems[i].move(newGroup, ElementPlacement.PLACEATEND); } catch (e4) { }
        }

        return newGroup;
    }

    showSplitDialog();

})();
