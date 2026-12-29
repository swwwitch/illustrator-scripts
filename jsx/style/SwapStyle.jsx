#target illustrator
#targetengine "SwapStyleEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.SwapStyle
Meta-Default-language=ja
Name=2つのオブジェクトの見た目または文字列を交換
Name[en]=Swap the appearance or the text between two objects
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.1.12
Release-Date=2026-05-21
Tags=style,スタイル
X-com.swwwitch-Script-Name=SwapStyle
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SwapStyle.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SwapStyle.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/style/SwapStyle.jsx
Description-BEGIN
[ja]
選択した2つのオブジェクトの間で、見た目または文字列を交換します。
スタイル交換では、グラフィックスタイル・基本的な塗りや線・文字属性を組み合わせて指定できます。
[en]
Swaps the appearance, or the text content, between two selected objects.
Style swapping can combine the graphic style, the basic fill and stroke, and the character attributes.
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
    "Version": "1.1.12",
    "Name": "2つのオブジェクトの見た目または文字列を交換",
    "X-com.swwwitch-Script-Name": "SwapStyle",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SwapStyle.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SwapStyle.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/style/SwapStyle.jsx"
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
        // UI labels
        dialogTitle: {
            ja: "スタイル・文字列の交換",
            en: "Swap Style / Content"
        },
        modePanel: {
            ja: "交換方式",
            en: "Swap Mode"
        },
        modeStyle: {
            ja: "スタイル",
            en: "Style"
        },
        modeContent: {
            ja: "文字列",
            en: "Content"
        },
        modeCoordinate: {
            ja: "座標",
            en: "Position"
        },
        formatPanel: {
            ja: "文字書式",
            en: "Text Formatting"
        },
        fontAndStyle: {
            ja: "フォントとスタイル",
            en: "Font & Style"
        },
        fontSize: {
            ja: "フォントサイズ",
            en: "Font Size"
        },
        basicFillStrokePanel: {
            ja: "基本的な塗りや線",
            en: "Basic Fill & Stroke"
        },
        swapFill: {
            ja: "塗り",
            en: "Fill"
        },
        swapStrokeColor: {
            ja: "線のカラー",
            en: "Stroke Color"
        },
        swapStrokeWidth: {
            ja: "線幅",
            en: "Stroke Width"
        },
        graphicStylePanel: {
            ja: "グラフィックスタイル",
            en: "Graphic Style"
        },
        coordinatePanel: {
            ja: "座標",
            en: "Position"
        },
        tipAnchor: {
            ja: "選択した基準点で2つのオブジェクトの座標を交換します。",
            en: "Swap positions of the two objects by the selected reference point."
        },
        axisLabel: {
            ja: "交換する軸",
            en: "Axis"
        },
        axisBoth: {
            ja: "両方",
            en: "Both"
        },
        axisX: {
            ja: "横（X）",
            en: "X"
        },
        axisY: {
            ja: "縦（Y）",
            en: "Y"
        },
        swapZOrder: {
            ja: "重ね順",
            en: "Stacking order"
        },
        swapGraphicStyles: {
            ja: "交換する",
            en: "Swap"
        },
        deleteStyles: {
            ja: "一時スタイルを削除",
            en: "Delete Temporary Styles"
        },
        cancel: {
            ja: "キャンセル",
            en: "Cancel"
        },
        preview: {
            ja: "プレビュー",
            en: "Preview"
        },

        // Tooltips
        tipContentSwap: {
            ja: "文字列交換はテキストオブジェクト同士でのみ実行できます。",
            en: "Content swap is available only between text objects."
        },
        tipDeleteStyles: {
            ja: "削除しても適用済みのアピアランスは各オブジェクトに残ります。",
            en: "Deleting styles does not remove the applied appearance from objects."
        },
        tipGraphicStyle: {
            ja: "現在のアピアランスを一時スタイルとして登録し、相互に適用します。",
            en: "Registers current appearances as temporary styles and applies them crosswise."
        },

        // Alerts
        alertNoDocument: {
            ja: "ドキュメントが開かれていません。",
            en: "No document is open."
        },
        alertSelectTwo: {
            ja: "オブジェクトをちょうど2つ選択してください。",
            en: "Please select exactly two objects."
        },
        alertContentTextOnly: {
            ja: "文字列交換はテキストオブジェクト同士でのみ実行できます。",
            en: "Content swap requires both objects to be text frames."
        },
        alertNoFreePair: {
            ja: "使用できるスタイル名（_swapStyleA〜_swapStyleZ）の空きがありません。",
            en: "No free style name pair available (_swapStyleA–_swapStyleZ)."
        },
        alertSwapFailed: {
            ja: "スタイルの登録に失敗しました。処理を中止します。",
            en: "Graphic style registration failed. Aborting."
        }
    };

    // =========================================
    // ダイアログ / Dialog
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

    /* 交換方式パネルを作成 / Build the swap mode panel */
    function buildModePanel(dialog, bothAreText) {
        var modePanel = dialog.add('panel', undefined, getLabel('modePanel'));
        setupPanel(modePanel);
        modePanel.orientation = "row";
        modePanel.alignChildren = ['center', 'center'];

        var contentSwapRadio = modePanel.add('radiobutton', undefined, getLabel('modeContent'));
        var styleSwapRadio = modePanel.add('radiobutton', undefined, getLabel('modeStyle'));
        var coordinateSwapRadio = modePanel.add('radiobutton', undefined, getLabel('modeCoordinate'));
        contentSwapRadio.enabled = bothAreText;
        contentSwapRadio.helpTip = getLabel('tipContentSwap');
        styleSwapRadio.value = true;

        return {
            panel: modePanel,
            styleSwapRadio: styleSwapRadio,
            contentSwapRadio: contentSwapRadio,
            coordinateSwapRadio: coordinateSwapRadio
        };
    }

    /* 文字書式パネルを作成 / Build the text formatting panel */
    function buildFormatPanel(dialog) {
        var formatPanel = dialog.add('panel', undefined, getLabel('formatPanel'));
        setupPanel(formatPanel, 6);

        var fontAndStyleCheckbox = formatPanel.add('checkbox', undefined, getLabel('fontAndStyle'));
        var fontSizeCheckbox = formatPanel.add('checkbox', undefined, getLabel('fontSize'));
        fontAndStyleCheckbox.value = false;
        fontSizeCheckbox.value = false;

        return {
            panel: formatPanel,
            fontAndStyleCheckbox: fontAndStyleCheckbox,
            fontSizeCheckbox: fontSizeCheckbox
        };
    }

    /* 基本的な塗りや線パネルを作成 / Build the basic fill & stroke panel */
    function buildBasicFillStrokePanel(dialog) {
        var basicFillStrokePanel = dialog.add('panel', undefined, getLabel('basicFillStrokePanel'));
        setupPanel(basicFillStrokePanel, 6);

        var fillCheckbox = basicFillStrokePanel.add('checkbox', undefined, getLabel('swapFill'));
        var strokeColorCheckbox = basicFillStrokePanel.add('checkbox', undefined, getLabel('swapStrokeColor'));
        var strokeWidthCheckbox = basicFillStrokePanel.add('checkbox', undefined, getLabel('swapStrokeWidth'));
        fillCheckbox.value = false;
        strokeColorCheckbox.value = false;
        strokeWidthCheckbox.value = false;

        return {
            panel: basicFillStrokePanel,
            fillCheckbox: fillCheckbox,
            strokeColorCheckbox: strokeColorCheckbox,
            strokeWidthCheckbox: strokeWidthCheckbox
        };
    }

    /* グラフィックスタイルパネルを作成 / Build the graphic style panel */
    function buildGraphicStylePanel(dialog) {
        var graphicStylePanel = dialog.add('panel', undefined, getLabel('graphicStylePanel'));
        setupPanel(graphicStylePanel, 6);
        graphicStylePanel.helpTip = getLabel('tipGraphicStyle');

        var swapGraphicStylesCheckbox = graphicStylePanel.add('checkbox', undefined, getLabel('swapGraphicStyles'));
        var deleteStylesCheckbox = graphicStylePanel.add('checkbox', undefined, getLabel('deleteStyles'));
        swapGraphicStylesCheckbox.value = true;
        deleteStylesCheckbox.value = true;
        deleteStylesCheckbox.helpTip = getLabel('tipDeleteStyles');

        return {
            panel: graphicStylePanel,
            swapGraphicStylesCheckbox: swapGraphicStylesCheckbox,
            deleteStylesCheckbox: deleteStylesCheckbox
        };
    }

    /* 座標パネルを作成（3×3 の基準点ラジオ） / Build the position panel (3x3 reference-point radios) */
    function buildCoordinatePanel(parent) {
        var coordinatePanel = parent.add('panel', undefined, getLabel('coordinatePanel'));
        setupPanel(coordinatePanel);
        coordinatePanel.alignChildren = ['center', 'top'];
        coordinatePanel.helpTip = getLabel('tipAnchor');

        var grid = coordinatePanel.add('group');
        grid.orientation = 'column';
        grid.spacing = 4;
        grid.alignChildren = ['center', 'center'];

        // 行優先（row-major）の 9 個。index 0=左上 … 4=中央 … 8=右下
        var anchorRadios = [];
        for (var row = 0; row < 3; row++) {
            var rowGroup = grid.add('group');
            rowGroup.orientation = 'row';
            rowGroup.spacing = 4;
            for (var col = 0; col < 3; col++) {
                anchorRadios.push(rowGroup.add('radiobutton', undefined, ''));
            }
        }
        anchorRadios[4].value = true; // 中央を初期値

        // 軸ロック（両方／横X／縦Y）。同一グループ内なので自動排他
        var axisGroup = coordinatePanel.add('group');
        axisGroup.orientation = 'column';
        axisGroup.alignChildren = ['left', 'center'];
        axisGroup.spacing = 6;
        axisGroup.add('statictext', undefined, getLabel('axisLabel'));
        var axisBothRadio = axisGroup.add('radiobutton', undefined, getLabel('axisBoth'));
        var axisXRadio = axisGroup.add('radiobutton', undefined, getLabel('axisX'));
        var axisYRadio = axisGroup.add('radiobutton', undefined, getLabel('axisY'));
        axisBothRadio.value = true;

        // 重なり順（前後関係）も交換
        var zOrderCheckbox = coordinatePanel.add('checkbox', undefined, getLabel('swapZOrder'));
        zOrderCheckbox.value = false;

        return {
            panel: coordinatePanel,
            anchorRadios: anchorRadios,
            axisBothRadio: axisBothRadio,
            axisXRadio: axisXRadio,
            axisYRadio: axisYRadio,
            zOrderCheckbox: zOrderCheckbox
        };
    }

    /* 選択中の基準点インデックス（0〜8、未選択時は中央=4） / Selected reference-point index */
    function getSelectedAnchorIndex(anchorRadios) {
        for (var i = 0; i < anchorRadios.length; i++) {
            if (anchorRadios[i].value) return i;
        }
        return 4;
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

    /* フッター行を作成（左：プレビュー／中央：スペーサー／右：ボタン） / Build the footer row (left: preview / center: spacer / right: buttons) */
    function buildFooter(dialog) {
        var buttonRow = addButtonRow(dialog);

        /* 左：プレビュー / Left: preview */
        var previewCheckbox = buttonRow.leftGroup.add('checkbox', undefined, getLabel('preview'));
        previewCheckbox.value = false;

        /* 右：キャンセル／OK / Right: Cancel / OK */
        var btnCancel = buttonRow.rightGroup.add('button', undefined, getLabel('cancel'), { name: 'cancel' });
        var btnOK = buttonRow.rightGroup.add('button', undefined, 'OK', { name: 'ok' });
        alignRightOnlyButtonRow(buttonRow);

        return {
            group: buttonRow.rowGroup,
            previewCheckbox: previewCheckbox,
            cancelButton: btnCancel,
            okButton: btnOK
        };
    }

    /* ダイアログの有効／無効状態を更新 / Update dialog enabled states */
    function updateDialogEnabled(ui, bothAreText) {
        var isStyleSwap = ui.mode.styleSwapRadio.value;
        var isCoordinateSwap = ui.mode.coordinateSwapRadio.value;
        var anyBasicOn = ui.basicFillStroke.fillCheckbox.value
            || ui.basicFillStroke.strokeColorCheckbox.value
            || ui.basicFillStroke.strokeWidthCheckbox.value;
        ui.format.panel.enabled = isStyleSwap && bothAreText;
        ui.basicFillStroke.panel.enabled = isStyleSwap;
        ui.graphicStyle.panel.enabled = isStyleSwap && !anyBasicOn;
        // 座標パネルは「座標」選択時のみ有効（それ以外はディム）
        ui.coordinate.panel.enabled = isCoordinateSwap;
        if (isStyleSwap) {
            ui.graphicStyle.deleteStylesCheckbox.enabled = ui.graphicStyle.swapGraphicStylesCheckbox.value;
        }
    }

    /* ダイアログの選択内容を読む / Read dialog choices */
    function readDialogOptions(ui) {
        var anyBasicOn = ui.basicFillStroke.fillCheckbox.value
            || ui.basicFillStroke.strokeColorCheckbox.value
            || ui.basicFillStroke.strokeWidthCheckbox.value;
        return {
            mode: ui.mode.styleSwapRadio.value ? 'style'
                : (ui.mode.coordinateSwapRadio.value ? 'coordinate' : 'content'),
            swapGraphicStyles: ui.graphicStyle.swapGraphicStylesCheckbox.value && !anyBasicOn,
            deleteStyles: ui.graphicStyle.deleteStylesCheckbox.value,
            includeFontAndStyle: ui.format.fontAndStyleCheckbox.value,
            includeFontSize: ui.format.fontSizeCheckbox.value,
            includeFill: ui.basicFillStroke.fillCheckbox.value,
            includeStrokeColor: ui.basicFillStroke.strokeColorCheckbox.value,
            includeStrokeWidth: ui.basicFillStroke.strokeWidthCheckbox.value,
            anchor: getSelectedAnchorIndex(ui.coordinate.anchorRadios),
            axis: ui.coordinate.axisXRadio.value ? 'x'
                : (ui.coordinate.axisYRadio.value ? 'y' : 'both'),
            swapZOrder: ui.coordinate.zOrderCheckbox.value
        };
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

    /* オプションダイアログを表示し、プレビューと確定を駆動 / Show the options dialog and drive preview / commit */
    function showOptionsDialog(bothAreText, performSwapFn) {
        var dialog = new Window('dialog', getLabel('dialogTitle'));
        setupWindow(dialog);

        var modeUi = buildModePanel(dialog, bothAreText);

        // 本体を2カラムに：左＝スタイル系、右＝座標 / Two-column body: left = style panels, right = position
        var columns = dialog.add('group');
        columns.orientation = 'row';
        columns.alignment = 'fill';
        columns.alignChildren = ['fill', 'top'];
        columns.spacing = COLUMN_SPACING;

        var leftColumn = columns.add('group');
        leftColumn.orientation = 'column';
        leftColumn.alignChildren = ['fill', 'top'];

        var rightColumn = columns.add('group');
        rightColumn.orientation = 'column';
        rightColumn.alignChildren = ['fill', 'top'];

        var ui = {
            mode: modeUi,
            format: buildFormatPanel(leftColumn),
            basicFillStroke: buildBasicFillStrokePanel(leftColumn),
            graphicStyle: buildGraphicStylePanel(leftColumn),
            coordinate: buildCoordinatePanel(rightColumn)
        };
        var footer = buildFooter(dialog);
        var previewUi = { previewCheckbox: footer.previewCheckbox };
        var buttons = footer;

        var previewState = { isUndo: false };

        /* UI 変更時：有効状態を更新し、プレビューを再描画 / On UI change: refresh enabled state and re-render preview */
        var refresh = function () {
            updateDialogEnabled(ui, bothAreText);
            runPreview(previewState, function () {
                performSwapFn(readDialogOptions(ui), true);
            }, previewUi.previewCheckbox.value);
        };

        ui.mode.styleSwapRadio.onClick = refresh;
        ui.mode.contentSwapRadio.onClick = refresh;
        ui.mode.coordinateSwapRadio.onClick = refresh;
        ui.graphicStyle.swapGraphicStylesCheckbox.onClick = refresh;
        ui.graphicStyle.deleteStylesCheckbox.onClick = refresh;
        ui.basicFillStroke.fillCheckbox.onClick = refresh;
        ui.basicFillStroke.strokeColorCheckbox.onClick = refresh;
        ui.basicFillStroke.strokeWidthCheckbox.onClick = refresh;
        ui.format.fontAndStyleCheckbox.onClick = refresh;
        ui.format.fontSizeCheckbox.onClick = refresh;
        // 3×3 ラジオは行ごとにグループが分かれ自動排他が効かないため、手動で排他制御
        var anchorRadios = ui.coordinate.anchorRadios;
        for (var ai = 0; ai < anchorRadios.length; ai++) {
            (function (index) {
                anchorRadios[index].onClick = function () {
                    for (var k = 0; k < anchorRadios.length; k++) {
                        anchorRadios[k].value = (k === index);
                    }
                    refresh();
                };
            })(ai);
        }
        ui.coordinate.axisBothRadio.onClick = refresh;
        ui.coordinate.axisXRadio.onClick = refresh;
        ui.coordinate.axisYRadio.onClick = refresh;
        ui.coordinate.zOrderCheckbox.onClick = refresh;
        previewUi.previewCheckbox.onClick = refresh;

        updateDialogEnabled(ui, bothAreText);

        /* OK：プレビュー分を巻き戻してから本番として再実行 / OK: undo preview then commit cleanly */
        buttons.okButton.onClick = function () {
            undoPreview(previewState);
            performSwapFn(readDialogOptions(ui), false);
            dialog.close(1);
        };

        /* キャンセル含むクローズ時：残ったプレビューを巻き戻す / On any close (incl. cancel): undo leftover preview */
        dialog.onClose = function () {
            cleanupPreview(previewState, app.activeDocument);
        };

        addVersionFooter(dialog);
        prepareDialogWindow(dialog, SCRIPT_NAME);
        return dialog.show() === 1;
    }

    // =========================================
    // グラフィックスタイル関連 / Graphic Style Helpers
    // =========================================

    /* 指定名のグラフィックスタイルが存在するか / Check if a graphic style with the given name exists */
    function hasGraphicStyle(graphicStyles, styleName) {
        try {
            graphicStyles.getByName(styleName);
            return true;
        } catch (e) {
            return false;
        }
    }

    /* 未使用の _swapStyleX/_swapStyleY ペアを返す（A/B → C/D → … → Y/Z） / Return the next unused _swapStyleX/_swapStyleY pair */
    function findNextStyleNamePair(graphicStyles) {
        var suffixLetters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
        for (var i = 0; i < suffixLetters.length - 1; i += 2) {
            var firstStyleName = '_swapStyle' + suffixLetters.charAt(i);
            var secondStyleName = '_swapStyle' + suffixLetters.charAt(i + 1);
            if (!hasGraphicStyle(graphicStyles, firstStyleName) && !hasGraphicStyle(graphicStyles, secondStyleName)) {
                return [firstStyleName, secondStyleName];
            }
        }
        return null;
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

    // 既存のユーザーアクションセットと衝突しないようユニークな名前を使う
    var TEMP_ACTION_SET_NAME = '__SwapStyleGS';
    var TEMP_ACTION_NAME = 'AddNewWithoutName';

    /* 無名グラフィックスタイルを追加するアクション定義を返す / Build the force-new-style action definition */
    function buildForceNewGraphicStyleAction() {
        // hex の `[ 13 5f5f537761705374796c654753 ]` はセット名 "__SwapStyleGS" (UTF-8) を表す
        return '/version 3 /name [ 13 5f5f537761705374796c654753 ] /isOpen 1 /actionCount 1 /action-1 { /name [ 17 4164644e6577576974686f75744e616d65 ] /keyIndex 0 /colorIndex 0 /isOpen 1 /eventCount 1 /event-1 { /useRulersIn1stQuadrant 0 /internalName (ai_plugin_styles) /localizedName [ 30 e382b0e383a9e38395e382a3e38383e382afe382b9e382bfe382a4e383ab ] /isOpen 1 /isOn 1 /hasDialog 1 /showDialog 0 /parameterCount 1 /parameter-1 { /key 1835363957 /showInPalette 4294967295 /type (enumerated) /name [ 36 e696b0e8a68fe382b0e383a9e38395e382a3e38383e382afe382b9e382bfe382a4e383ab ] /value 1 } } }';
    }

    // =========================================
    // 座標の交換 / Position Swap
    // =========================================

    /* geometricBounds と基準点インデックスから基準点座標を返す / Reference point from geometricBounds + anchor index */
    function anchorPoint(bounds, anchorIndex) {
        // geometricBounds = [left, top, right, bottom]、index は行優先（0=左上 … 4=中央 … 8=右下）
        var col = anchorIndex % 3;
        var row = Math.floor(anchorIndex / 3);
        var x = (col === 0) ? bounds[0] : (col === 2 ? bounds[2] : (bounds[0] + bounds[2]) / 2);
        var y = (row === 0) ? bounds[1] : (row === 2 ? bounds[3] : (bounds[1] + bounds[3]) / 2);
        return [x, y];
    }

    /* 2つのオブジェクトの位置を入れ替える（基準点・軸ロックを反映） / Swap positions by reference point with axis lock */
    function swapPositions(itemA, itemB, options) {
        var anchorIndex = (typeof options.anchor === 'number') ? options.anchor : 4;
        var axis = options.axis || 'both';
        var moveX = (axis === 'both' || axis === 'x');
        var moveY = (axis === 'both' || axis === 'y');
        var boundsA = itemA.geometricBounds;
        var boundsB = itemB.geometricBounds;
        var pointA = anchorPoint(boundsA, anchorIndex);
        var pointB = anchorPoint(boundsB, anchorIndex);
        // translate(deltaX, deltaY)：deltaY は上方向が正なので geometricBounds と整合
        itemA.translate(moveX ? (pointB[0] - pointA[0]) : 0, moveY ? (pointB[1] - pointA[1]) : 0);
        itemB.translate(moveX ? (pointA[0] - pointB[0]) : 0, moveY ? (pointA[1] - pointB[1]) : 0);
    }

    /* 2つのオブジェクトの重なり順を入れ替える / Swap the stacking order of two objects */
    function swapZOrder(itemA, itemB) {
        try {
            // 各オブジェクトの直前にマーカーを置いて元位置を記録し、相手側のマーカー位置へ移動
            var markerA = itemA.parent.pathItems.add();
            markerA.move(itemA, ElementPlacement.PLACEBEFORE);
            var markerB = itemB.parent.pathItems.add();
            markerB.move(itemB, ElementPlacement.PLACEBEFORE);
            itemA.move(markerB, ElementPlacement.PLACEBEFORE);
            itemB.move(markerA, ElementPlacement.PLACEBEFORE);
            markerA.remove();
            markerB.remove();
        } catch (e) { }
    }

    // =========================================
    // 基本属性の交換 / Basic Fill & Stroke Swap
    // =========================================

    /* 基本的な塗りや線をクロス入れ替え（TextFrame は characterAttributes 経由） / Cross-swap basic fill & stroke */
    function swapBasicFillStroke(itemA, itemB, options) {
        var bothAreText = itemA.typename === 'TextFrame' && itemB.typename === 'TextFrame';
        if (bothAreText) {
            swapTextCharacterFillStroke(itemA, itemB, options);
        } else {
            swapPageItemFillStroke(itemA, itemB, options);
        }
    }

    /* PageItem 系（PathItem など）の塗り・線をクロス入れ替え / Cross-swap fill & stroke at PageItem level */
    function swapPageItemFillStroke(itemA, itemB, options) {
        if (options.includeFill) {
            try {
                var fillColorA = itemA.fillColor;
                var fillColorB = itemB.fillColor;
                var filledA = itemA.filled;
                var filledB = itemB.filled;
                itemA.fillColor = fillColorB;
                itemB.fillColor = fillColorA;
                itemA.filled = filledB;
                itemB.filled = filledA;
            } catch (e) { }
        }
        if (options.includeStrokeColor) {
            try {
                var strokeColorA = itemA.strokeColor;
                var strokeColorB = itemB.strokeColor;
                var strokedA = itemA.stroked;
                var strokedB = itemB.stroked;
                itemA.strokeColor = strokeColorB;
                itemB.strokeColor = strokeColorA;
                itemA.stroked = strokedB;
                itemB.stroked = strokedA;
            } catch (e) { }
        }
        if (options.includeStrokeWidth) {
            try {
                var strokeWidthA = itemA.strokeWidth;
                var strokeWidthB = itemB.strokeWidth;
                /* 線幅を書くと線が付くことがあるので、線の有無は書いたあとに戻す / setting a width may turn the stroke on, so restore it afterwards */
                var hasStrokeA = itemA.stroked;
                var hasStrokeB = itemB.stroked;
                itemA.strokeWidth = strokeWidthB;
                itemB.strokeWidth = strokeWidthA;
                itemA.stroked = hasStrokeA;
                itemB.stroked = hasStrokeB;
            } catch (e) { }
        }
    }

    /* TextFrame の characterAttributes 経由で塗り・線をクロス入れ替え / Cross-swap text fill & stroke via characterAttributes */
    function swapTextCharacterFillStroke(textFrameA, textFrameB, options) {
        var charAttrsA = textFrameA.textRange.characterAttributes;
        var charAttrsB = textFrameB.textRange.characterAttributes;
        if (options.includeFill) {
            try {
                var fillColorA = charAttrsA.fillColor;
                var fillColorB = charAttrsB.fillColor;
                charAttrsA.fillColor = fillColorB;
                charAttrsB.fillColor = fillColorA;
            } catch (e) { }
        }
        if (options.includeStrokeColor || options.includeStrokeWidth) {
            swapTextCharacterStroke(textFrameA, textFrameB, options);
        }
    }

    /**
     * テキストの線をクロス入れ替えする。
     * 線のないテキストに線の色（なし）や線幅を書くと、黒い線が付いてしまう（strokeColor は NoColor のまま）ので、線のあるものにだけ書く
     * Writing a NoColor stroke or a weight to unstroked text makes a black stroke appear, so only touch text that has a stroke
     * @param {TextFrame} textFrameA - テキスト
     * @param {TextFrame} textFrameB - テキスト
     * @param {Object} options - includeStrokeColor・includeStrokeWidth
     * @returns {void}
     */
    function swapTextCharacterStroke(textFrameA, textFrameB, options) {
        var strokeA = readTextStroke(textFrameA);
        var strokeB = readTextStroke(textFrameB);
        if (options.includeStrokeColor) {
            writeTextStrokeColor(textFrameA, strokeB.color);
            writeTextStrokeColor(textFrameB, strokeA.color);
        }
        if (options.includeStrokeWidth) {
            writeTextStrokeWeight(textFrameA, strokeB.weight);
            writeTextStrokeWeight(textFrameB, strokeA.weight);
        }
    }

    /**
     * 文字に線が付いているか
     * @param {CharacterAttributes} charAttrs - 文字の属性
     * @returns {boolean} 線があれば true
     */
    function hasCharacterStroke(charAttrs) {
        try {
            var strokeColor = charAttrs.strokeColor;
            return !!strokeColor && strokeColor.typename !== 'NoColor';
        } catch (e) {
            return false;
        }
    }

    /**
     * テキストの線の色と線幅を読み取る
     * @param {TextFrame} textFrame - テキスト
     * @returns {{color: Color|null, weight: number|null}} 線がなければ color は null
     */
    function readTextStroke(textFrame) {
        var charAttrs = textFrame.textRange.characterAttributes;
        var textStroke = { color: hasCharacterStroke(charAttrs) ? charAttrs.strokeColor : null, weight: null };
        try { textStroke.weight = charAttrs.strokeWeight; } catch (e) { /* CharacterAttributes は strokeWidth ではなく strokeWeight */ }
        return textStroke;
    }

    /**
     * テキストに線の色を書き込む。相手に線がなければ、線のある文字だけをなしにする
     * @param {TextFrame} textFrame - テキスト
     * @param {Color|null} strokeColor - 線の色（null なら線なし）
     * @returns {void}
     */
    function writeTextStrokeColor(textFrame, strokeColor) {
        if (strokeColor) {
            try { textFrame.textRange.characterAttributes.strokeColor = strokeColor; } catch (e) { }
            return;
        }
        for (var i = 0; i < textFrame.characters.length; i++) {
            var charAttrs = textFrame.characters[i].characterAttributes;
            if (hasCharacterStroke(charAttrs)) charAttrs.strokeColor = new NoColor();
        }
    }

    /**
     * 線のあるテキストにだけ、線幅を書き込む
     * @param {TextFrame} textFrame - テキスト
     * @param {number|null} strokeWeight - 線幅（null なら書かない）
     * @returns {void}
     */
    function writeTextStrokeWeight(textFrame, strokeWeight) {
        var charAttrs = textFrame.textRange.characterAttributes;
        if (strokeWeight === null || !hasCharacterStroke(charAttrs)) return;
        try { charAttrs.strokeWeight = strokeWeight; } catch (e) { }
    }

    // =========================================
    // プレビュー undo ヘルパー / Preview Undo Helpers
    // =========================================
    /*
     * 設定変更のたびに「仮配置 → undo → 再生成」する典型パターンを
     * 共通化したユーティリティ。
     * Reusable preview/undo pattern for Illustrator dialog scripts.
     *
     * 使い方の概略 / Usage:
     *   var previewState = { isUndo: false };
     *   // UI 変更ごとに: runPreview(previewState, process, isPreview.value);
     *   // OK 時に:       undoPreview(previewState); process(); win.close();
     *   // onClose 時:    cleanupPreview(previewState, app.activeDocument);
     *
     * 注意 / Notes:
     *  - process() 内で graphicStyles.add() / layers.add() など
     *    app.undo() で戻らない副作用を起こす場合、cleanupPreview だけでは
     *    残骸が残る可能性がある（呼び出し側で手動 .remove() を検討）。
     *  - process() は ScriptUI の選択値を参照する純粋な再描画関数として
     *    書くと、内部状態を保持しない実装にしやすい。
     */

    /* プレビューを再描画する / Re-render preview */
    function runPreview(state, processFn, isEnabled) {
        try {
            if (isEnabled) {
                if (state.isUndo) app.undo();
                else state.isUndo = true;
                processFn();
                app.redraw();
            } else if (state.isUndo) {
                app.undo();
                app.redraw();
                state.isUndo = false;
            }
        } catch (err) { }
    }

    /* 確定処理の直前にプレビュー分を巻き戻す / Undo preview before the final commit */
    function undoPreview(state) {
        try {
            if (state.isUndo) app.undo();
        } catch (err) { }
        state.isUndo = false;
    }

    /* ダイアログクローズ時のクリーンアップ / Cleanup on dialog close */
    function cleanupPreview(state, doc, tempLayerName) {
        try {
            if (state.isUndo) app.undo();
            state.isUndo = false;
        } catch (err) { }
        if (tempLayerName) {
            try {
                var tmpLay = doc.layers.getByName(tempLayerName);
                tmpLay.remove();
            } catch (err) { }
        }
    }

    // =========================================
    // 交換処理本体 / Swap Operation
    // =========================================

    /* スタイル／文字列の交換を実行（プレビュー・本番共通） / Run the swap (used for both preview and commit) */
    function performSwap(activeDoc, graphicStyles, targetItems, options, isPreview) {
        // 文字列交換モード：テキストオブジェクト同士で contents を入れ替えるだけ
        if (options.mode === 'content') {
            if (targetItems[0].typename !== 'TextFrame' || targetItems[1].typename !== 'TextFrame') {
                if (!isPreview) alert(getLabel('alertContentTextOnly'));
                return;
            }
            var contentA = targetItems[0].contents;
            targetItems[0].contents = targetItems[1].contents;
            targetItems[1].contents = contentA;
            activeDoc.selection = targetItems;
            return;
        }

        // 座標交換モード：2つのオブジェクトの位置（左上基準）を入れ替える
        if (options.mode === 'coordinate') {
            swapPositions(targetItems[0], targetItems[1], options);
            if (options.swapZOrder) {
                swapZOrder(targetItems[0], targetItems[1]);
            }
            activeDoc.selection = targetItems;
            return;
        }

        if (options.swapGraphicStyles) {
            var tempStyleNamePair = findNextStyleNamePair(graphicStyles);
            if (!tempStyleNamePair) {
                if (!isPreview) alert(getLabel('alertNoFreePair'));
                return;
            }

            // 途中失敗時の掃除のため、実際に登録できた名前だけを別配列で追跡
            var registeredStyleNames = [];
            if (!loadTemporaryActionSet(buildForceNewGraphicStyleAction(), TEMP_ACTION_SET_NAME)) {
                if (!isPreview) alert(getLabel('alertSwapFailed'));
                return;
            }
            try {
                for (var i = 0; i < targetItems.length; i++) {
                    activeDoc.selection = null;
                    targetItems[i].selected = true;
                    var styleCountBefore = graphicStyles.length;
                    app.doScript(TEMP_ACTION_NAME, TEMP_ACTION_SET_NAME, false);
                    // doScript が無音で失敗した場合、最後尾を取ると既存スタイルをリネームしてしまう
                    if (graphicStyles.length <= styleCountBefore) {
                        throw new Error('registration failed');
                    }
                    graphicStyles[graphicStyles.length - 1].name = tempStyleNamePair[i];
                    registeredStyleNames.push(tempStyleNamePair[i]);
                }

                // A に styleB、B に styleA を適用（クロス）
                graphicStyles.getByName(tempStyleNamePair[1]).applyTo(targetItems[0]);
                graphicStyles.getByName(tempStyleNamePair[0]).applyTo(targetItems[1]);

                // ON のとき登録したスタイルを削除（アピアランス自体は各オブジェクトに残る）
                if (options.deleteStyles) {
                    for (var j = 0; j < registeredStyleNames.length; j++) {
                        try { graphicStyles.getByName(registeredStyleNames[j]).remove(); }
                        catch (e) { }
                    }
                    registeredStyleNames = [];
                }
            } catch (mainErr) {
                // 失敗時は登録済みの一時スタイルを掃除してから抜ける
                for (var k = 0; k < registeredStyleNames.length; k++) {
                    try { graphicStyles.getByName(registeredStyleNames[k]).remove(); }
                    catch (e) { }
                }
                if (!isPreview) alert(getLabel('alertSwapFailed'));
                return;
            } finally {
                unloadTemporaryActionSet(TEMP_ACTION_SET_NAME);
            }
        }

        // 基本的な塗りや線のクロス入れ替え
        if (options.includeFill || options.includeStrokeColor || options.includeStrokeWidth) {
            swapBasicFillStroke(targetItems[0], targetItems[1], options);
        }

        // 書式情報のクロス入れ替え（両方ともテキストオブジェクトのとき）
        if ((options.includeFontAndStyle || options.includeFontSize)
            && targetItems[0].typename === 'TextFrame'
            && targetItems[1].typename === 'TextFrame') {
            var charAttrsA = targetItems[0].textRange.characterAttributes;
            var charAttrsB = targetItems[1].textRange.characterAttributes;
            var fontA = charAttrsA.textFont;
            var fontB = charAttrsB.textFont;
            var sizeA = charAttrsA.size;
            var sizeB = charAttrsB.size;

            if (options.includeFontAndStyle) {
                charAttrsA.textFont = fontB;
                charAttrsB.textFont = fontA;
            }
            if (options.includeFontSize) {
                charAttrsA.size = sizeB;
                charAttrsB.size = sizeA;
            }
        }

        // 選択を元の2つに戻す
        activeDoc.selection = targetItems;
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    (function () {
        if (app.documents.length === 0) {
            alert(getLabel('alertNoDocument'));
            return;
        }
        var activeDoc = app.activeDocument;
        var graphicStyles = activeDoc.graphicStyles;

        var selectedItems = activeDoc.selection;
        if (selectedItems.length !== 2) {
            alert(getLabel('alertSelectTwo'));
            return;
        }

        // selection は後続処理で変更するため、対象2件を配列として保持 / Keep the two targets as an array because selection changes later
        var targetItems = [selectedItems[0], selectedItems[1]];

        var bothAreText = (targetItems[0].typename === 'TextFrame'
            && targetItems[1].typename === 'TextFrame');

        var performSwapFn = function (options, isPreview) {
            performSwap(activeDoc, graphicStyles, targetItems, options, isPreview);
        };

        showOptionsDialog(bothAreText, performSwapFn);
    })();

})();
