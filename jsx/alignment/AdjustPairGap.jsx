#target illustrator
#targetengine "AdjustPairGap"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.AdjustPairGap
Meta-Default-language=ja
Name=基準にする側を決めて、間隔と位置をそろえる
Name[en]=Set the gap and position from a side you fix
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.4.18
Release-Date=2026-06-08
Tags=alignment,整列
X-com.swwwitch-Script-Name=AdjustPairGap
X-com.swwwitch-Updated=2027-01-02
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AdjustPairGap.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AdjustPairGap.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/nc8fab19d8164
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/AdjustPairGap.jsx
Description-BEGIN
[ja]
選択したオブジェクトの間隔と位置を、指定した値にそろえます。
グループ内の等間隔配置・最も近いもの同士のペア・アートボード端からのマージンの3モードがあり、
［固定］で選んだ側は動かさず、残りをライブプレビューで確認しながら動かします。
[en]
Sets the gap and the position of the selected objects to a value you specify.
Three modes — even spacing inside a group, nearest-neighbour pairs, and margins from an
artboard edge — hold the side picked as the key object and move the rest, with a live preview.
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
    "Version": "1.4.18",
    "Name": "基準にする側を決めて、間隔と位置をそろえる",
    "X-com.swwwitch-Script-Name": "AdjustPairGap",
    "X-com.swwwitch-Updated": "2027-01-02",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AdjustPairGap.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AdjustPairGap.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/nc8fab19d8164",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/AdjustPairGap.jsx"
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
    var DEFAULT_GAP = 30; /* 平均間隔を測れないときのフォールバック（pt）/ Fallback gap when no average can be measured (pt) */

    // =========================================
    // レイアウト / Layout
    // =========================================
    var JUSTIFY_BUTTON_SIZE = [26, 26];         /* 行揃えボタンの幅・高さ (px) / Justification button width, height (px) */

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

    /* ダイアログの数値は定規の単位で表示し、pt に換算して使う / Dialog values are shown in the ruler unit and converted to pt */
    var rulerUnit = getUnitInfo();
    var rulerUnitSuffix = " " + rulerUnit.label; /* 入力欄の中で数値に続ける単位（「10 mm」の形）/ unit shown inside the fields */

    /**
     * pt の値を定規の単位の表示文字列にする（小数第2位で丸め、単位を付ける）
     * @param {number} points - pt の値
     * @returns {string} 表示文字列（例「10 mm」）
     */
    function pointsToDisplayText(points) {
        return String(Math.round(ptToUnit(points, rulerUnit) * 100) / 100) + rulerUnitSuffix;
    }

    /**
     * 表示文字列（定規の単位）を pt に換算する。空・不正は 0
     * @param {string} displayText - 入力欄の文字列
     * @returns {number} pt の値
     */
    function displayTextToPoints(displayText) {
        var value = parseFloat(displayText);
        if (isNaN(value)) value = 0;
        return unitToPt(value, rulerUnit);
    }

    /**
     * 保存した pt の文字列を定規の単位の表示文字列へ戻す。無効なら null
     * @param {string} pointsText - 保存済みの pt の文字列
     * @returns {string|null} 表示文字列
     */
    function savedPointsToDisplayText(pointsText) {
        if (pointsText === undefined || pointsText === null || pointsText === "") return null;
        var points = parseFloat(pointsText);
        if (isNaN(points)) return null;
        return pointsToDisplayText(points);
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

    var LABELS = {
        dialog: {
            title: { ja: "ペア配置の調整", en: "Adjust Pair Layout" }
        },
        panel: {
            mode: { ja: "モード", en: "Mode" },
            fixedSide: { ja: "固定", en: "Key Object" },
            offset: { ja: "オフセット", en: "Offset" },
            artboardMargin: { ja: "アートボード", en: "Artboard" },
            position: { ja: "位置調整", en: "Position" },
            justify: { ja: "テキストの行揃え", en: "Text alignment" }
        },
        radio: {
            modeGroup: { ja: "グループ", en: "Group" },
            modeAutoPair: { ja: "自動ペア認識", en: "Auto Pair Detection" },
            modeArtboard: { ja: "アートボード", en: "Artboard" },
            alignNone: { ja: "なし", en: "None" },
            alignLeft: { ja: "左", en: "Left" },
            alignTop: { ja: "上", en: "Top" },
            alignCenter: { ja: "中央", en: "Center" },
            alignRight: { ja: "右", en: "Right" },
            alignBottom: { ja: "下", en: "Bottom" }
        },
        checkbox: {
            previewBounds: { ja: "プレビュー境界", en: "Preview Bounds" }
        },
        fieldLabel: {
            spacing: { ja: "間隔", en: "Gap" },
            margin: { ja: "距離", en: "Distance" },
            align: { ja: "整列", en: "Align" },
            position: { ja: "位置", en: "Position" }
        },
        /* OK はローカライズしない / "OK" is not localized */
        button: {
            justifyAuto: { ja: "自動", en: "Auto" },
            justifyLeft: { ja: "左", en: "Left" },
            justifyCenter: { ja: "中央", en: "Center" },
            justifyRight: { ja: "右", en: "Right" },
            justifyFull: { ja: "均等配置", en: "Justify" },
            cancel: { ja: "キャンセル", en: "Cancel" }
        },
        tooltip: {
            stepUp: {
                ja: "値を増やす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Increase (Shift-click to snap to 10s, Option-click by 0.1)"
            },
            stepDown: {
                ja: "値を減らす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Decrease (Shift-click to snap to 10s, Option-click by 0.1)"
            },
            stepUpInteger: { ja: "値を増やす（shift＋クリックで10の倍数へ）", en: "Increase (Shift-click to snap to 10s)" },
            stepDownInteger: { ja: "値を減らす（shift＋クリックで10の倍数へ）", en: "Decrease (Shift-click to snap to 10s)" },
            modeGroup: {
                ja: "選択した各グループの中身を、隣り合う間隔がすべて同じになるように並べます（3個以上も対応）。",
                en: "Distributes the contents of each selected group so every adjacent gap is equal (3+ objects supported)."
            },
            modeAutoPair: {
                ja: "選択オブジェクトを最も近いもの同士でペアにし、各ペアの間隔をそろえます。",
                en: "Pairs the selected objects by nearest neighbor and sets the gap of each pair."
            },
            modeArtboard: {
                ja: "アートボードの端（キーオブジェクトで選んだ上／左／右／下）から各選択オブジェクトまでの距離を、［アートボード］の値にそろえます。",
                en: "Sets the distance from the artboard edge chosen in Key Object (top/left/right/bottom) to each selected object to the Artboard value."
            },
            fixedSide: {
                ja: "基準にする側。選んだ側は動かさず残りを移動します（左右＝水平、上下＝垂直）。",
                en: "The anchor side. The chosen side stays put while the rest move (Left/Right = horizontal, Top/Bottom = vertical)."
            },
            spacing: {
                ja: "オブジェクト間の間隔。マイナスにすると重なります。↑↓キーで±1、Shiftで±10、Optionで±0.1。",
                en: "Gap between objects; a negative value overlaps them. Arrow keys ±1, Shift ±10, Option ±0.1."
            },
            margin: {
                ja: "アートボードモードで有効。［固定］で選んだアートボードの端からの距離。↑↓キーで±1、Shiftで±10、Optionで±0.1。",
                en: "Active in Artboard mode. Distance from the artboard edge chosen in Key Object. Arrow keys ±1, Shift ±10, Option ±0.1."
            },
            offsetHorizontal: {
                ja: "上下をキーにしたとき有効。整列後の移動側を左右へ追加でずらします（正＝右）。↑↓キーで±1、Shiftで±10、Optionで±0.1。",
                en: "Active when the key is top/bottom. Nudges the moved side horizontally after alignment (positive = right). Arrow keys ±1, Shift ±10, Option ±0.1."
            },
            offsetVertical: {
                ja: "左右をキーにしたとき有効。整列後の移動側を上下へ追加でずらします（正＝下）。↑↓キーで±1、Shiftで±10、Optionで±0.1。",
                en: "Active when the key is left/right. Nudges the moved side vertically after alignment (positive = down). Arrow keys ±1, Shift ±10, Option ±0.1."
            },
            alignH: {
                ja: "縦に並べたとき（上下をキーに）、動く側をキーオブジェクトの左端／中央／右端にそろえます。",
                en: "When stacking vertically (top/bottom key), aligns moved objects to the key object's left/center/right."
            },
            alignV: {
                ja: "横に並べたとき（左右をキーに）、動く側をキーオブジェクトの上端／中央／下端にそろえます。",
                en: "When laying out horizontally (left/right key), aligns moved objects to the key object's top/center/bottom."
            },
            previewBounds: {
                ja: "オンで線幅や効果を含む見た目の境界、オフで幾何境界を基準に間隔を測ります。",
                en: "On: measure by visible bounds (incl. stroke/effects). Off: geometric bounds."
            },
            justifyAuto: {
                ja: "整列・キーに連動。エリア内文字は均等配置、ポイント文字は縦並びなら水平整列・横並びならキー側に合わせます。",
                en: "Linked to align/key: area text is justified; point text follows the horizontal align (vertical stack) or the key side (horizontal row)."
            },
            justifyLeft: { ja: "テキストを左揃えにします。", en: "Left-aligns the text." },
            justifyCenter: { ja: "テキストを中央揃えにします。", en: "Center-aligns the text." },
            justifyRight: { ja: "テキストを右揃えにします。", en: "Right-aligns the text." },
            justifyFull: { ja: "テキストを均等配置（最終行左）にします。", en: "Justifies the text (last line left-aligned)." }
        },
        alert: {
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            selectTwo: { ja: "オブジェクトを2つ以上選択してください。", en: "Select at least two objects." }
        }
    };

    // =========================================
    // キー操作 / Keyboard
    // =========================================

    /**
     * 整列のキーボードショートカットをダイアログに付ける。整列パネルは1枚なので、同じラジオを
     * 今の向きで読み替える。水平（上下キー時）：L=左 / C=中央 / R=右、垂直（左右キー時）：T=上 / M=中央 / B=下。
     * Cmd+C などの修飾キー付きの入力は横取りしない。数値欄にフォーカスがあっても効く
     * @param {Window} targetDialog - キー入力を受けるダイアログ
     * @param {Object} alignRadios - 整列ラジオ（none / start / center / end）
     * @param {Function} isHorizontalAlignActive - 水平の整列が有効なら true を返す関数
     * @param {EditText[]} numericFields - 数値だけの欄（フォーカス中もショートカットを効かせる）
     * @returns {void}
     */
    function addAlignmentKeyHandler(targetDialog, alignRadios, isHorizontalAlignActive, numericFields) {
        /**
         * 向きが合うときだけ整列ラジオを返すショートカットを作る
         * @param {string} radioKey - alignRadios のキー（start / center / end）
         * @param {boolean} forHorizontal - 水平の整列のキーなら true
         * @returns {Function} ショートカットの処理（向きが違えば false、選択済みなら true、それ以外はラジオを返す）
         */
        function pickAlignRadio(radioKey, forHorizontal) {
            return function () {
                /* 今の向きのキーでなければ文字をそのまま通す / Pass the key through for the other orientation */
                if (!!isHorizontalAlignActive() !== forHorizontal) return false;
                var targetRadio = alignRadios[radioKey];
                /* 既に選択済みならキーだけ使って何もしない / Already selected: consume the key only */
                if (targetRadio.value) return true;
                return targetRadio;
            };
        }
        /* ラジオの onClick（onAlignChange）で更新する / The radios' onClick refreshes the dialog */
        addKeyShortcuts(targetDialog, {
            "L": pickAlignRadio("start", true),
            "C": pickAlignRadio("center", true),
            "R": pickAlignRadio("end", true),
            "T": pickAlignRadio("start", false),
            "M": pickAlignRadio("center", false),
            "B": pickAlignRadio("end", false)
        }, { numericFields: numericFields });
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
     * モードパネル（グループ／自動ペア認識／アートボード）を生成する。イベント結線は呼び出し側で行う
     * @param {Window} parentGroup - 追加先
     * @returns {{panel: Panel, modeRadios: RadioButton[], getMode: Function, setMode: Function}} パネル・モードのラジオと読み書きの関数
     */
    function buildModePanel(parentGroup) {
        var modePanel = parentGroup.add("panel", undefined, getLabel("panel.mode"));
        setupPanel(modePanel, 6);
        modePanel.alignChildren = ["left", "top"]; // ラジオ縦並び / radios stacked
        var modeGroupRadio = modePanel.add("radiobutton", undefined, getLabel("radio.modeGroup"));
        var modeAutoPairRadio = modePanel.add("radiobutton", undefined, getLabel("radio.modeAutoPair"));
        var modeArtboardRadio = modePanel.add("radiobutton", undefined, getLabel("radio.modeArtboard"));
        modeGroupRadio.helpTip = getLabel("tooltip.modeGroup");
        modeAutoPairRadio.helpTip = getLabel("tooltip.modeAutoPair");
        modeArtboardRadio.helpTip = getLabel("tooltip.modeArtboard");

        /**
         * 現在のモードを返す
         * @returns {string} "group" / "artboard" / "auto"
         */
        function getMode() {
            if (modeGroupRadio.value) return "group";
            if (modeArtboardRadio.value) return "artboard";
            return "auto";
        }

        /**
         * モードを選ぶ。"group" / "artboard" 以外は自動ペア認識
         * @param {string} mode - モード
         * @returns {void}
         */
        function setMode(mode) {
            if (mode === "group") modeGroupRadio.value = true;
            else if (mode === "artboard") modeArtboardRadio.value = true;
            else modeAutoPairRadio.value = true;
        }

        return {
            panel: modePanel,
            modeRadios: [modeGroupRadio, modeAutoPairRadio, modeArtboardRadio],
            getMode: getMode,
            setMode: setMode
        };
    }

    /**
     * 固定オブジェクト（上 / 左 / 右 / 下）パネルを生成する。
     * 基準点ウィジェット（9軸）で選び、上下左右の4セルだけ選べる（中央・四隅は選べない）。
     * 既定は「右」を固定（左が動く＝水平）。クリック時の処理は呼び出し側で setOnChange() から結線する
     * @param {Group} parentGroup - 追加先
     * @returns {{panel: Panel, fixedSideWidget: Button, getFixedSide: Function, setFixedSide: Function, setOnChange: Function}} パネルと操作用の関数
     */
    function buildFixedSidePanel(parentGroup) {
        var fixedSidePanel = parentGroup.add("panel", undefined, getLabel("panel.fixedSide"));
        setupPanel(fixedSidePanel, 2);
        fixedSidePanel.alignChildren = ["center", "center"];

        var changeHandler = null;
        /* 中央(4)と四隅(0, 2, 6, 8)は選べない / The center and corners cannot be chosen */
        var fixedSideWidget = addAnchorWidget(fixedSidePanel, "right", function () {
            if (changeHandler) changeHandler();
        }, { disabledCells: [0, 2, 4, 6, 8] });
        fixedSideWidget.helpTip = getLabel("tooltip.fixedSide");

        /**
         * 現在固定する側を返す
         * @returns {string} "top" / "left" / "right" / "bottom"
         */
        function getFixedSide() {
            var side = getAnchorWidgetName(fixedSideWidget);
            return isFixedSideName(side) ? side : "right";
        }

        /**
         * 固定する側を設定する。未知の値は無視
         * @param {string} side - "top" / "left" / "right" / "bottom"
         * @returns {void}
         */
        function setFixedSide(side) {
            if (isFixedSideName(side)) setAnchorWidgetValue(fixedSideWidget, side);
        }

        /**
         * クリックで固定する側が変わったときの処理を登録する
         * @param {Function} handler - 呼ぶ関数
         * @returns {void}
         */
        function setOnChange(handler) {
            changeHandler = handler;
        }

        return {
            panel: fixedSidePanel,
            fixedSideWidget: fixedSideWidget,
            getFixedSide: getFixedSide,
            setFixedSide: setFixedSide,
            setOnChange: setOnChange
        };
    }

    /**
     * 固定する側として使える名前か（上・左・右・下）を判定する
     * @param {string} side - 判定する名前
     * @returns {boolean} 使えるなら true
     */
    function isFixedSideName(side) {
        return side === "top" || side === "left" || side === "right" || side === "bottom";
    }

    /**
     * 入力欄の onChanging を直接呼ぶ（↑↓キーの keydown の中では notify("onChanging") が空振りするため）
     * @param {EditText} numberInput - 対象の入力欄
     * @returns {void}
     */
    function callOnChanging(numberInput) {
        if (typeof numberInput.onChanging === "function") numberInput.onChanging();
    }

    /**
     * 「項目名：∧∨＋入力欄」の1行を追加する。値は定規の単位を付けて欄の中に表示し、getPoints() が pt に換算して返す
     * @param {Panel} parentPanel - 追加先
     * @param {string} labelKey - 項目名の LABELS のキー
     * @param {string} tooltipKey - ツールチップの LABELS のキー
     * @param {number} initialPoints - 初期値・空欄時のフォールバック（pt）
     * @returns {{row: Group, input: EditText, getPoints: Function}} 行・入力欄と pt で読む関数
     */
    function addPointsFieldRow(parentPanel, labelKey, tooltipKey, initialPoints) {
        var fieldRow = parentPanel.add("group");
        setupRow(fieldRow, "left", 8); // 広げず左寄せ / Keep at natural width, packed left
        fieldRow.add("statictext", undefined, labelText(labelKey));
        /* ∧∨と入力欄は隙間0で突き合わせる。負の値も許容 / Stepper butts the field; negatives allowed */
        var fieldGroup = fieldRow.add("group");
        fieldGroup.orientation = "row";
        fieldGroup.alignChildren = ["left", "center"];
        fieldGroup.spacing = 0;
        fieldGroup.margins = 0;
        var fieldInput;
        var fieldStepper = addStepper(fieldGroup, function () { return fieldInput; }, {
            unit: rulerUnitSuffix,
            onStep: callOnChanging /* プレビュー更新 / refresh preview */
        });
        fieldInput = fieldGroup.add("edittext", undefined, pointsToDisplayText(initialPoints));
        fieldInput.characters = 5;
        bindSteppedArrowKeys(fieldInput, fieldStepper);
        fieldInput.helpTip = getLabel(tooltipKey);

        /**
         * 入力値を pt に換算して返す。数値でなければ初期値
         * @returns {number} 値（pt）
         */
        function getPoints() {
            var value = parseFloat(fieldInput.text);
            if (isNaN(value)) { value = ptToUnit(initialPoints, rulerUnit); }
            return unitToPt(value, rulerUnit);
        }

        return { row: fieldRow, input: fieldInput, getPoints: getPoints };
    }

    /**
     * 列ごとにパネルの幅を最も広いものへそろえる。一度 layout してから幅を測り、
     * preferredSize と size の両方を入れて組み直す（preferredSize だけでは再配置されない）
     * @param {Window} targetWindow - 対象のウィンドウ
     * @param {Panel[][]} columns - 列ごとのパネルの配列
     * @returns {void}
     */
    function matchColumnWidths(targetWindow, columns) {
        targetWindow.layout.layout(true);
        for (var i = 0; i < columns.length; i++) {
            var columnWidth = 0;
            var j;
            for (j = 0; j < columns[i].length; j++) {
                columnWidth = Math.max(columnWidth, columns[i][j].size.width);
            }
            for (j = 0; j < columns[i].length; j++) {
                columns[i][j].preferredSize.width = columnWidth;
                columns[i][j].size.width = columnWidth;
            }
        }
        targetWindow.layout.layout(true);
    }

    /**
     * オフセットパネル（オブジェクト同士の間隔・プレビュー境界）を生成する。アートボード端からの距離は
     * ［アートボード］パネルが持つ。イベント結線は呼び出し側で行う
     * @param {Group} parentGroup - 追加先
     * @param {number} initialGapPoints - 間隔の初期値・空欄時のフォールバック（pt）
     * @returns {{panel: Panel, spacingRow: Group, spacingInput: EditText, previewBoundsCheckbox: Checkbox, getSpacingInPoints: Function, getBoundsType: Function}} パネルと操作用の関数
     */
    function buildGapPanel(parentGroup, initialGapPoints) {
        var gapPanel = parentGroup.add("panel", undefined, getLabel("panel.offset"));
        setupPanel(gapPanel, 6);

        // 間隔行（ラベル＋入力）/ Gap row (label + input)
        var spacingField = addPointsFieldRow(gapPanel, "fieldLabel.spacing", "tooltip.spacing", initialGapPoints);

        // チェックボックス：プレビュー境界（左添え）/ Preview-bounds checkbox (left)
        var previewBoundsGroup = gapPanel.add("group");
        previewBoundsGroup.orientation = "row";
        previewBoundsGroup.alignment = "left";
        previewBoundsGroup.margins = [0, 5, 0, 0]; // 上マージン5 / Top margin 5
        var previewBoundsCheckbox = previewBoundsGroup.add("checkbox", undefined, getLabel("checkbox.previewBounds"));
        previewBoundsCheckbox.value = false; // OFF=幾何境界 / ON=プレビュー境界
        previewBoundsCheckbox.helpTip = getLabel("tooltip.previewBounds");

        /**
         * チェックに応じた境界のプロパティ名を返す
         * @returns {string} "visibleBounds" または "geometricBounds"
         */
        function getBoundsType() {
            return previewBoundsCheckbox.value ? "visibleBounds" : "geometricBounds";
        }

        return {
            panel: gapPanel,
            spacingRow: spacingField.row,
            spacingInput: spacingField.input,
            previewBoundsCheckbox: previewBoundsCheckbox,
            getSpacingInPoints: spacingField.getPoints,
            getBoundsType: getBoundsType
        };
    }

    /**
     * アートボードパネル（アートボード端からの距離）を生成する。アートボードモードのときだけ使う。
     * イベント結線は呼び出し側で行う
     * @param {Group} parentGroup - 追加先
     * @param {number} initialMarginPoints - 距離の初期値・空欄時のフォールバック（pt）
     * @returns {{panel: Panel, marginRow: Group, marginInput: EditText, getMarginInPoints: Function}} パネルと操作用の関数
     */
    function buildArtboardMarginPanel(parentGroup, initialMarginPoints) {
        var marginPanel = parentGroup.add("panel", undefined, getLabel("panel.artboardMargin"));
        setupPanel(marginPanel, 6);
        var marginField = addPointsFieldRow(marginPanel, "fieldLabel.margin", "tooltip.margin", initialMarginPoints);
        return {
            panel: marginPanel,
            marginRow: marginField.row,
            marginInput: marginField.input,
            getMarginInPoints: marginField.getPoints
        };
    }

    /**
     * 位置調整パネルを生成する。整列（なし/開始/中央/終端）と位置の2行を1枚にまとめ、［固定］で選んだ側に
     * 応じて setOrientation() で水平／垂直に切り替える（開始/終端のラベルとツールチップが入れ替わる）。
     * どちらの向きかは 左・右／上・下 のラベルで示すので、パネル名は「位置調整」で固定。
     * 向きごとの値の保持と中央時のオフセット無効化は createOrientationSwitcher() が行う。
     * 開始/終端のラベルはレイアウト確定後に差し替えるので、文字数の多いほうで組み立てて幅を確保しておく
     * @param {Window} parentGroup - 追加先
     * @returns {{alignRadios: Object, offsetRow: Group, offsetInput: EditText, setOrientation: Function}} 整列ラジオ・位置の入力欄と切り替え関数
     */
    function buildAlignmentPanel(parentGroup) {
        /**
         * 文字数の多いほうを返す（ラベル領域の確保用）
         * @param {string} firstText - 候補1
         * @param {string} secondText - 候補2
         * @returns {string} 長いほうの文字列
         */
        function longerText(firstText, secondText) {
            return (firstText.length >= secondText.length) ? firstText : secondText;
        }

        var alignmentPanel = parentGroup.add("panel", undefined, getLabel("panel.position"));
        setupPanel(alignmentPanel, 6);

        // 整列行（ラベル＋なし/開始/中央/終端）/ Alignment row (label + none/start/center/end)
        var alignRow = alignmentPanel.add("group");
        setupRow(alignRow, "left", 8);
        var alignLabel = alignRow.add("statictext", undefined, labelText("fieldLabel.align"));
        var alignRadios = {
            none: alignRow.add("radiobutton", undefined, getLabel("radio.alignNone")),
            start: alignRow.add("radiobutton", undefined,
                longerText(getLabel("radio.alignLeft"), getLabel("radio.alignTop"))),
            center: alignRow.add("radiobutton", undefined, getLabel("radio.alignCenter")),
            end: alignRow.add("radiobutton", undefined,
                longerText(getLabel("radio.alignRight"), getLabel("radio.alignBottom")))
        };
        alignRadios.none.value = true; // 既定：整列なし / Default: no alignment

        // 位置行（ラベル＋入力）。単位は欄の中に出す
        // Position row (label + input); the unit is shown inside the field
        var offsetRow = alignmentPanel.add("group");
        setupRow(offsetRow, "left", 8);
        var offsetLabel = offsetRow.add("statictext", undefined, labelText("fieldLabel.position"));
        var offsetFieldGroup = offsetRow.add("group");
        offsetFieldGroup.orientation = "row";
        offsetFieldGroup.alignChildren = ["left", "center"];
        offsetFieldGroup.spacing = 0;
        offsetFieldGroup.margins = 0;
        var offsetInput;
        var offsetStepper = addStepper(offsetFieldGroup, function () { return offsetInput; }, {
            unit: rulerUnitSuffix,
            onStep: callOnChanging /* プレビュー更新 / refresh preview */
        });
        offsetInput = offsetFieldGroup.add("edittext", undefined, pointsToDisplayText(0));
        offsetInput.characters = 5;
        bindSteppedArrowKeys(offsetInput, offsetStepper);

        // ラベル幅をそろえて整列ラジオと入力の開始位置を合わせる / Match label widths
        var labelWidth = Math.max(alignLabel.preferredSize.width, offsetLabel.preferredSize.width);
        alignLabel.preferredSize.width = labelWidth;
        offsetLabel.preferredSize.width = labelWidth;

        /**
         * 水平／垂直を切り替える（開始/終端のラベルとツールチップ）。ラベルの差し替えで
         * レイアウトは組み直さないので、レイアウト確定後（onShow 以降）に呼ぶこと
         * @param {boolean} isHorizontal - 水平の整列にするか
         * @returns {void}
         */
        function setOrientation(isHorizontal) {
            alignRadios.start.text = getLabel(isHorizontal ? "radio.alignLeft" : "radio.alignTop");
            alignRadios.end.text = getLabel(isHorizontal ? "radio.alignRight" : "radio.alignBottom");
            var alignTip = getLabel(isHorizontal ? "tooltip.alignH" : "tooltip.alignV");
            for (var alignKey in alignRadios) { alignRadios[alignKey].helpTip = alignTip; }
            offsetInput.helpTip = getLabel(isHorizontal ? "tooltip.offsetHorizontal" : "tooltip.offsetVertical");
        }

        return {
            alignRadios: alignRadios,
            offsetRow: offsetRow,
            offsetInput: offsetInput,
            setOrientation: setOrientation
        };
    }

    /**
     * 整列ラジオで選択中の値を返す
     * @param {Object} alignRadios - 整列ラジオ（none / start / center / end）
     * @returns {string} "none" / "start" / "center" / "end"
     */
    function getAlignValue(alignRadios) {
        if (alignRadios.start.value) return "start";
        if (alignRadios.center.value) return "center";
        if (alignRadios.end.value) return "end";
        return "none";
    }

    /**
     * 保存済みの整列値をラジオへ反映する。未知の値は無視
     * @param {Object} alignRadios - 整列ラジオ（none / start / center / end）
     * @param {string} alignValue - 整列値
     * @returns {void}
     */
    function applySavedAlign(alignRadios, alignValue) {
        if (!alignRadios || !alignValue) return;
        var targetRadio = alignRadios[alignValue];
        if (targetRadio) targetRadio.value = true;
    }

    /**
     * ［位置調整］パネルの向き（水平／垂直）の切り替えを受け持つ。水平／垂直それぞれの入力内容を控え、
     * ［固定］の側が変わったら退避・復元する。整列「中央」のときはオフセットを 0 にして無効にする。
     * 上下キー（縦並び）→ 水平の整列、左右キー（横並び）→ 垂直の整列
     * @param {Object} fixedSideRefs - buildFixedSidePanel() の戻り値
     * @param {Object} alignmentRefs - buildAlignmentPanel() の戻り値
     * @returns {{orientationValues: Object, isVerticalGap: Function, stashOrientationValues: Function, updateActivePanels: Function}} 向きごとの控えと操作用の関数
     */
    function createOrientationSwitcher(fixedSideRefs, alignmentRefs) {
        var alignRadios = alignmentRefs.alignRadios;
        var offsetInput = alignmentRefs.offsetInput;
        // 水平／垂直それぞれの入力内容。パネルを切り替えるときに退避・復元する
        // Per-orientation values, stashed and restored as the panel switches
        var orientationValues = {
            h: { align: "none", offset: pointsToDisplayText(0) },
            v: { align: "none", offset: pointsToDisplayText(0) }
        };
        var shownOrientation = null; // 今パネルに出ている向き / the orientation currently shown

        /**
         * キーオブジェクトの側からギャップが垂直か（上下キー）を判定する
         * @returns {boolean} 上下をキーにしているなら true
         */
        function isVerticalGap() {
            var side = fixedSideRefs.getFixedSide();
            return side === "top" || side === "bottom";
        }

        /**
         * パネルに出ている内容を、その向きの控えへ退避する
         * @returns {void}
         */
        function stashOrientationValues() {
            if (!shownOrientation) return;
            orientationValues[shownOrientation].align = getAlignValue(alignRadios);
            orientationValues[shownOrientation].offset = offsetInput.text;
        }

        /**
         * キー側に合わせて整列パネルの向きと中身を入れ替え、整列「中央」ならオフセットを 0＋無効にする
         * @returns {void}
         */
        function updateActivePanels() {
            var orientation = isVerticalGap() ? "h" : "v";
            if (orientation !== shownOrientation) {
                stashOrientationValues();
                shownOrientation = orientation;
                alignmentRefs.setOrientation(orientation === "h");
                applySavedAlign(alignRadios, orientationValues[orientation].align);
                offsetInput.text = orientationValues[orientation].offset;
            }
            var isCenter = alignRadios.center.value;
            alignmentRefs.offsetRow.enabled = !isCenter;
            redrawSteppersIn(alignmentRefs.offsetRow); /* ∧∨のディム表示を切り替える / update stepper dimming */
            if (isCenter) offsetInput.text = pointsToDisplayText(0);
        }

        return {
            orientationValues: orientationValues,
            isVerticalGap: isVerticalGap,
            stashOrientationValues: stashOrientationValues,
            updateActivePanels: updateActivePanels
        };
    }

    // =========================================
    // 行揃えボタン / Justification buttons
    // ScriptUI の button では選択状態を表示できないので、背景とアイコンを onDraw で自前描画する。
    // 描画方式は UnifiedTypePalette.jsx にそろえる。
    // ScriptUI buttons cannot show a selected state, so the background and icon are drawn in onDraw;
    // the drawing follows UnifiedTypePalette.jsx.
    // =========================================

    /**
     * 環境設定のUI明るさが明るい側かを返す。
     * uiBrightness は 0（最暗）〜1（最明）。0.5（やや暗め）は暗い側に含めるため 0.5 超で判定
     * @returns {boolean} 明るい側なら true
     */
    function isLightUI() {
        try {
            return app.preferences.getRealPreference("uiBrightness") > 0.5;
        } catch (e) {
            return false;
        }
    }

    /**
     * テーマとアクティブ状態に応じたボタンの配色を返す
     * @param {boolean} isLight - 明るいテーマか
     * @param {boolean} isActive - 選択中か
     * @returns {{bg: number[], border: (number[]|null), line: number[]}} 背景・枠・線の色
     */
    function getJustifyColors(isLight, isActive) {
        if (isLight) {
            return {
                bg: isActive ? [0.40, 0.40, 0.40, 1] : [1, 1, 1, 1],
                border: isActive ? [0.30, 0.30, 0.30, 1] : [0.62, 0.62, 0.62, 1],
                line: isActive ? [1, 1, 1, 1] : [0.25, 0.25, 0.25, 1]
            };
        }
        return {
            bg: isActive ? [0.92, 0.92, 0.92, 1] : [0.30, 0.30, 0.30, 1],
            border: null,
            line: isActive ? [0.16, 0.16, 0.16, 1] : [0.82, 0.82, 0.82, 1]
        };
    }

    /**
     * アイコンの行ごとの線幅を返す。均等配置だけ最終行以外を長くする
     * @param {string} iconType - "left" / "center" / "right" / "full"
     * @param {number} longWidth - 長い行の幅
     * @param {number} shortWidth - 短い行の幅
     * @returns {number[]} 4行分の線幅
     */
    function getJustifyLineWidths(iconType, longWidth, shortWidth) {
        if (iconType === "full") return [longWidth, longWidth, longWidth, shortWidth];
        return [longWidth, shortWidth, longWidth, shortWidth];
    }

    /**
     * 行の開始 X（左／中央／右）を返す
     * @param {string} iconType - "left" / "center" / "right" / "full"
     * @param {number} buttonWidth - ボタンの幅
     * @param {number} lineWidth - 線の幅
     * @returns {number} 線の開始 X
     */
    function getJustifyLineX(iconType, buttonWidth, lineWidth) {
        var margin = 5;
        if (iconType === "right") return buttonWidth - margin - lineWidth;
        if (iconType === "center") return Math.round((buttonWidth - lineWidth) / 2);
        return margin;
    }

    /**
     * 行揃えアイコンの罫線を描く
     * @param {ScriptUIGraphics} graphics - 描画先
     * @param {string} iconType - "left" / "center" / "right" / "full"
     * @param {number} buttonWidth - ボタンの幅
     * @param {number[]} lineColor - 線の色
     * @returns {void}
     */
    function drawJustifyIconLines(graphics, iconType, buttonWidth, lineColor) {
        var linePen = graphics.newPen(graphics.PenType.SOLID_COLOR, lineColor, 1.2);
        var lineYs = [7, 11, 15, 19];
        var lineWidths = getJustifyLineWidths(iconType, 15, 10);
        for (var i = 0; i < lineYs.length; i++) {
            var lineWidth = lineWidths[i];
            var lineStartX = getJustifyLineX(iconType, buttonWidth, lineWidth);
            graphics.newPath();
            graphics.moveTo(lineStartX, lineYs[i]);
            graphics.lineTo(lineStartX + lineWidth, lineYs[i]);
            graphics.strokePath(linePen);
        }
    }

    /**
     * 「自動」のアイコンを描く。他の行揃えと同じ高さに収まる「A」を線で描く
     * （drawString はフォントの解決に環境差があり空欄になることがあるため使わない）
     * @param {ScriptUIGraphics} graphics - 描画先
     * @param {number} buttonWidth - ボタンの幅
     * @param {number[]} lineColor - 線の色
     * @returns {void}
     */
    function drawAutoIcon(graphics, buttonWidth, lineColor) {
        var linePen = graphics.newPen(graphics.PenType.SOLID_COLOR, lineColor, 1.2);
        var centerX = Math.round(buttonWidth / 2);
        var topY = 7;
        var bottomY = 19;
        var halfWidth = 5;
        var crossY = 15; // 横棒。斜線上の位置に合わせて幅を決める / crossbar, width taken from the diagonals
        var crossHalf = Math.round(halfWidth * (crossY - topY) / (bottomY - topY));
        graphics.newPath();
        graphics.moveTo(centerX - halfWidth, bottomY);
        graphics.lineTo(centerX, topY);
        graphics.lineTo(centerX + halfWidth, bottomY);
        graphics.strokePath(linePen);
        graphics.newPath();
        graphics.moveTo(centerX - crossHalf, crossY);
        graphics.lineTo(centerX + crossHalf, crossY);
        graphics.strokePath(linePen);
    }

    /**
     * ボタンの背景とアイコンを描く。描画できない環境では OS 標準のボタン（ラベル付き）に任せる
     * @param {Button} justifyButton - 描くボタン（iconType を持つ）
     * @param {boolean} isActive - 選択中か
     * @param {boolean} isLight - 明るいテーマか
     * @returns {void}
     */
    function drawJustifyButton(justifyButton, isActive, isLight) {
        var graphics = justifyButton.graphics;
        var buttonColors = getJustifyColors(isLight, isActive);
        try {
            graphics.rectPath(0, 0, justifyButton.size[0], justifyButton.size[1]);
            graphics.fillPath(graphics.newBrush(graphics.BrushType.SOLID_COLOR, buttonColors.bg));
            if (buttonColors.border) {
                graphics.rectPath(0, 0, justifyButton.size[0], justifyButton.size[1]);
                graphics.strokePath(graphics.newPen(graphics.PenType.SOLID_COLOR, buttonColors.border, 1));
            }
            if (justifyButton.iconType === "auto") {
                drawAutoIcon(graphics, justifyButton.size[0], buttonColors.line);
            } else {
                drawJustifyIconLines(graphics, justifyButton.iconType, justifyButton.size[0], buttonColors.line);
            }
        } catch (eDraw) {
            // 描画できない環境ではOS標準のボタン（ラベル付き）に任せる / Fall back to the OS control
            try { graphics.drawOSControl(); } catch (eOs) {}
        }
    }

    /**
     * テキストの行揃えパネルを生成する。自動 / 左 / 中央 / 右 / 均等配置（最終行左）をボタンで並べる。
     * 「自動」は整列・キーに連動（エリア内文字は均等配置）。解決は resolveJustification() で行う。
     * イベント結線は呼び出し側で行う
     * @param {Window} parentGroup - 追加先
     * @returns {{panel: Panel, buttons: Button[], getJustifyMode: Function, setJustifyMode: Function}} パネルとボタン、読み書きの関数
     */
    function buildJustifyPanel(parentGroup) {
        var justifyPanel = parentGroup.add("panel", undefined, getLabel("panel.justify"));
        setupPanel(justifyPanel, 4);
        justifyPanel.orientation = "row"; // ボタン横並び / buttons in a row
        justifyPanel.alignChildren = ["center", "center"]; // ボタン列をパネルの左右中央に / Center the button row in the panel

        // アクティブな行揃えと UI 明暗を共有する（onDraw のクロージャから参照）
        // Shared active id + theme, read by the onDraw closures
        var justifyState = { activeId: "auto", isLight: isLightUI() }; // 既定：自動（整列・キーに連動）/ Default: auto
        var justifyOptions = [
            { id: "auto", label: "button.justifyAuto", tip: "tooltip.justifyAuto" },
            { id: "left", label: "button.justifyLeft", tip: "tooltip.justifyLeft" },
            { id: "center", label: "button.justifyCenter", tip: "tooltip.justifyCenter" },
            { id: "right", label: "button.justifyRight", tip: "tooltip.justifyRight" },
            { id: "full", label: "button.justifyFull", tip: "tooltip.justifyFull" }
        ];
        var justifyButtons = [];
        for (var i = 0; i < justifyOptions.length; i++) {
            // ラベルは描画に失敗したときのフォールバック（drawOSControl）でも使う / text is also the fallback label
            var justifyButton = justifyPanel.add("button", undefined, getLabel(justifyOptions[i].label));
            justifyButton.helpTip = getLabel(justifyOptions[i].tip);
            justifyButton.preferredSize = JUSTIFY_BUTTON_SIZE;
            justifyButton.minimumSize = JUSTIFY_BUTTON_SIZE;
            justifyButton.maximumSize = JUSTIFY_BUTTON_SIZE; // 伸ばさない / keep the fixed size
            justifyButton.justifyId = justifyOptions[i].id;
            justifyButton.iconType = justifyOptions[i].id;
            justifyButton.onDraw = function () { drawJustifyButton(this, this.justifyId === justifyState.activeId, justifyState.isLight); };
            justifyButtons.push(justifyButton);
        }

        /**
         * 選択中の行揃えモードを返す
         * @returns {string} "auto" / "left" / "center" / "right" / "full"
         */
        function getJustifyMode() {
            return justifyState.activeId;
        }

        /**
         * 行揃えモードを設定してボタンを描き直す。未知の値は無視
         * @param {string} mode - "auto" / "left" / "center" / "right" / "full"
         * @returns {void}
         */
        function setJustifyMode(mode) {
            var found = false;
            for (var i = 0; i < justifyButtons.length; i++) {
                if (justifyButtons[i].justifyId === mode) { found = true; break; }
            }
            if (!found) return;
            justifyState.activeId = mode;
            for (var j = 0; j < justifyButtons.length; j++) {
                try { justifyButtons[j].notify("onDraw"); } catch (eDraw) {}
            }
            // notify だけでは画面に反映されないことがあるので、ウィンドウの再描画も要求する
            // notify alone may not reach the screen, so ask the window to repaint as well
            try { justifyPanel.window.update(); } catch (eUpdate) {}
        }

        return { panel: justifyPanel, buttons: justifyButtons, getJustifyMode: getJustifyMode, setJustifyMode: setJustifyMode };
    }

    /**
     * 設定ダイアログを組み立てる（イベント結線と値の復元は呼び出し側で行う）
     * @param {number} initialGapPoints - 間隔の初期値（pt）
     * @returns {{settingsDialog: Window, modeRefs: Object, fixedSideRefs: Object, gapRefs: Object, alignmentRefs: Object, justifyRefs: Object, btnCancel: Button, btnOK: Button}} ダイアログと各パネルの参照
     */
    function buildSettingsDialog(initialGapPoints, initialMarginPoints) {
        var settingsDialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(settingsDialog);

        /**
         * 2パネルを左右に並べる行を作る（高さをそろえる）
         * @returns {Group} 行のグループ
         */
        function addColumnsRow() {
            var columnsRow = settingsDialog.add("group");
            columnsRow.orientation = "row";
            columnsRow.alignChildren = ["fill", "fill"]; // 2パネルの高さをそろえる / Match panel heights
            columnsRow.spacing = COLUMN_SPACING;
            return columnsRow;
        }

        // モード と オフセット（オブジェクト同士の間隔）を2カラムで / Mode + Offset (object gap) side by side
        var modeGapColumns = addColumnsRow();
        var modeRefs = buildModePanel(modeGapColumns);
        var gapRefs = buildGapPanel(modeGapColumns, initialGapPoints);

        // キーオブジェクト と アートボード（端からの距離）を2カラムで / Key object + Artboard (edge distance) side by side
        var keyMarginColumns = addColumnsRow();
        // キーオブジェクト（9軸のうち上・左・右・下）/ Key object (top/left/right/bottom of the anchor grid)
        var fixedSideRefs = buildFixedSidePanel(keyMarginColumns);
        var marginRefs = buildArtboardMarginPanel(keyMarginColumns, initialMarginPoints);

        // 各行の2パネルの高さをそろえる / Match the panel heights in each row
        var columnPanels = [modeRefs.panel, gapRefs.panel, fixedSideRefs.panel, marginRefs.panel];
        for (var i = 0; i < columnPanels.length; i++) {
            columnPanels[i].alignment = ["fill", "fill"];
        }

        // 位置調整パネル（整列＋位置）。1枚で、［固定］に応じて水平／垂直に切り替わる
        // One Position panel (alignment + offset); it switches with the Key Object side
        var alignmentRefs = buildAlignmentPanel(settingsDialog);

        // テキストの行揃え（自動 / 左 / 中央 / 右 / 均等配置）/ Text alignment
        var justifyRefs = buildJustifyPanel(settingsDialog);

        // ボタン（Mac 規約：Cancel → OK）/ Buttons (Mac order: Cancel → OK)
        var buttonRow = addButtonRow(settingsDialog);
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, "OK", { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);
        // 行揃えのボタンが増えたので Enter / ESC の行き先を明示する
        // Spell out where Enter / ESC go, now that the justification buttons are pushbuttons too
        settingsDialog.defaultElement = btnOK;
        settingsDialog.cancelElement = btnCancel;

        // 上下2段の左右の列幅をそろえる（全コントロールを追加してから）/ Line up the columns of both rows
        /* フッターは、ウィンドウの大きさを決めるレイアウトより前に足す（後だと表示されない） / Add the footer before the layout that fixes the window size, or it will not show */
        addVersionFooter(settingsDialog);
        matchColumnWidths(settingsDialog, [[modeRefs.panel, fixedSideRefs.panel], [gapRefs.panel, marginRefs.panel]]);

        return {
            settingsDialog: settingsDialog,
            modeRefs: modeRefs,
            fixedSideRefs: fixedSideRefs,
            gapRefs: gapRefs,
            marginRefs: marginRefs,
            alignmentRefs: alignmentRefs,
            justifyRefs: justifyRefs,
            btnCancel: btnCancel,
            btnOK: btnOK
        };
    }

    // =========================================
    // 軸 / Axis
    // =========================================

    /**
     * 水平 / 垂直を共通の「進行方向の座標 p」に抽象化する。p は増えるほど右（水平）または下（垂直）。
     * これで間隔調整のロジックを 1 本で両軸に使える。geometricBounds = [左, 上, 右, 下]。
     * start = 進行方向の先頭側の辺、end = 後ろ側の辺。
     * 垂直は Illustrator の y が上ほど大きいので符号を反転して「下方向で増加」にそろえる
     * @param {boolean} isVertical - 垂直の軸にするか
     * @returns {{vertical: boolean, start: Function, end: Function}} 軸（境界から先頭辺・後ろ辺を取り出す関数）
     */
    function makeAxis(isVertical) {
        if (isVertical) {
            return {
                vertical: true,
                start: function (bounds) { return -bounds[1]; }, // 上端 / top edge
                end: function (bounds) { return -bounds[3]; }  // 下端 / bottom edge
            };
        }
        return {
            vertical: false,
            start: function (bounds) { return bounds[0]; }, // 左端 / left edge
            end: function (bounds) { return bounds[2]; }  // 右端 / right edge
        };
    }

    /**
     * 固定する側から軸を求める（上下→垂直、左右→水平）
     * @param {string} fixedSide - "top" / "left" / "right" / "bottom"
     * @returns {Object} makeAxis() の軸
     */
    function axisForSide(fixedSide) {
        return makeAxis(fixedSide === "top" || fixedSide === "bottom");
    }

    /**
     * 固定側が進行方向の「後ろ側」(右 or 下) かどうかを返す
     * @param {string} fixedSide - "top" / "left" / "right" / "bottom"
     * @returns {boolean} 右・下なら true
     */
    function isAnchorEnd(fixedSide) {
        return fixedSide === "right" || fixedSide === "bottom";
    }

    // =========================================
    // 行揃え / Text justification
    // =========================================

    /**
     * 左右方向の整列値を段落の行揃えへ対応づける（start=左揃え、center=中央揃え、end=右揃え）
     * @param {string} alignMode - "none" / "start" / "center" / "end"
     * @returns {Justification|null} 行揃え。none・不明は null（行揃えを変更しない）
     */
    function justificationForAlign(alignMode) {
        if (alignMode === "start") return Justification.LEFT;
        if (alignMode === "center") return Justification.CENTER;
        if (alignMode === "end") return Justification.RIGHT;
        return null;
    }

    /**
     * 「テキストの行揃え」パネルの選択を、オブジェクトごとの行揃えへ解決する。
     * "left"/"center"/"right"/"full" は一律。"auto" は連動：エリア内文字＝均等配置、
     * ポイント文字＝縦並びなら水平整列に連動（左/中央/右）、横並びならキー側に連動（左→左/右→右）
     * @param {PageItem} targetItem - 対象のオブジェクト
     * @param {Object} spacingContext - applySpacing() の設定（justifyMode / alignAxis / alignMode / fixedSide）
     * @returns {Justification|null} 行揃え。null は変更しない
     */
    function resolveJustification(targetItem, spacingContext) {
        var justifyMode = spacingContext.justifyMode;
        if (justifyMode === "left") return Justification.LEFT;
        if (justifyMode === "center") return Justification.CENTER;
        if (justifyMode === "right") return Justification.RIGHT;
        if (justifyMode === "full") return Justification.FULLJUSTIFYLASTLINELEFT;
        // auto（連動）/ auto (linked)
        if (targetItem.constructor.name === "TextFrame" && targetItem.kind === TextType.AREATEXT) {
            return Justification.FULLJUSTIFYLASTLINELEFT; // エリア内文字は均等配置 / area text → justify
        }
        if (!spacingContext.alignAxis.vertical) return justificationForAlign(spacingContext.alignMode); // 縦並び：水平整列に連動
        var fixedSide = spacingContext.fixedSide;
        /* 横並び：キー側に連動 / horizontal pair: follow the fixed side */
        if (fixedSide === "left") return Justification.LEFT;
        if (fixedSide === "right") return Justification.RIGHT;
        return null;
    }

    /**
     * テキストの段落行揃えを設定する。ポイント文字は行揃えを変えるとアンカー基準で組み直されて
     * フレームが動く。見た目の位置は間隔・整列の計算で決めるので、どの値でも元の位置へ戻す
     * （戻さないと行揃えを往復するたびに字幅の半分ずつずれ、キャンセルしても戻らない）。
     * Justification.LEFT は代入が無視される Illustrator のバグがあるので、一時 resize（200%→50%）で
     * 段落属性をリフレッシュしてから代入する
     * @param {TextFrame} textFrame - 対象のテキスト
     * @param {Justification} justification - 行揃え
     * @returns {void}
     */
    function setParagraphJustification(textFrame, justification) {
        var savedPosition = [textFrame.position[0], textFrame.position[1]];
        if (justification === Justification.LEFT) {
            textFrame.resize(200, 200);
            textFrame.textRange.paragraphAttributes.justification = Justification.LEFT;
            textFrame.resize(50, 50);
        } else {
            textFrame.textRange.paragraphAttributes.justification = justification;
        }
        try { textFrame.position = savedPosition; } catch (ePos) {}
    }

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

    // =========================================
    // ペアリング / Pairing
    // =========================================

    /**
     * 選択オブジェクトを最も近いもの同士でペアにする。
     * ペアリングは常に geometricBounds（中心）で判定する。「プレビュー境界」を ON にしても
     * 間隔計算の基準が変わるだけで、ペアの組み合わせ自体は変わらない
     * @param {PageItem[]} selectedItems - 選択オブジェクト
     * @returns {Object[]} ペア（{ a, b }）の配列
     */
    function createNearestPairs(selectedItems) {
        /**
         * オブジェクトの中心座標を返す（常に幾何境界。クリップグループはクリッピングパス基準）
         * @param {PageItem} item - 対象のオブジェクト
         * @returns {{x: number, y: number}} 中心座標
         */
        function getObjectCenter(item) {
            var bounds = getClipAwareBounds(item, false);
            return {
                x: (bounds[0] + bounds[2]) / 2,
                y: (bounds[1] + bounds[3]) / 2
            };
        }

        /**
         * 2点間の距離を返す
         * @param {{x: number, y: number}} point1 - 点1
         * @param {{x: number, y: number}} point2 - 点2
         * @returns {number} 距離
         */
        function getPointDistance(point1, point2) {
            var dx = point1.x - point2.x;
            var dy = point1.y - point2.y;
            return Math.sqrt(dx * dx + dy * dy);
        }

        // 中心座標付きの作業リスト / Working list with centers
        var remainingItems = [];
        for (var i = 0; i < selectedItems.length; i++) {
            remainingItems.push({
                item: selectedItems[i],
                center: getObjectCenter(selectedItems[i])
            });
        }

        var pairs = [];
        while (remainingItems.length > 0) {
            var currentItem = remainingItems.shift();
            var nearestIndex = -1;
            var nearestDistance = Infinity;
            for (var j = 0; j < remainingItems.length; j++) {
                var distance = getPointDistance(currentItem.center, remainingItems[j].center);
                if (distance < nearestDistance) {
                    nearestDistance = distance;
                    nearestIndex = j;
                }
            }
            if (nearestIndex !== -1) {
                var partnerItem = remainingItems.splice(nearestIndex, 1)[0];
                pairs.push({ a: currentItem.item, b: partnerItem.item });
            }
        }
        return pairs;
    }

    /**
     * GroupItem の直下のオブジェクトを配列で返す
     * @param {PageItem} item - 対象のオブジェクト
     * @returns {PageItem[]|null} 直下のオブジェクト。グループ以外は null
     */
    function getGroupChildren(item) {
        if (item.typename !== "GroupItem") return null;
        var groupChildren = [];
        for (var i = 0; i < item.pageItems.length; i++) {
            groupChildren.push(item.pageItems[i]);
        }
        return groupChildren;
    }

    /**
     * 選択した各グループの中身を1単位にする。グループは2つに限らない。含まれる全オブジェクトを
     * members として持ち、applySpacing 側で先頭辺の順に等間隔へ分配する（固定側を基準に配置）
     * @param {PageItem[]} selectedItems - 選択オブジェクト
     * @returns {Object[]} 単位（{ members }）の配列。子が2個未満のグループとグループ以外は含まない
     */
    function createGroupPairs(selectedItems) {
        var pairs = [];
        for (var i = 0; i < selectedItems.length; i++) {
            var groupChildren = getGroupChildren(selectedItems[i]);
            // グループでない、または子が2個未満なら間隔を調整できない / Need a group with 2+ children
            if (!groupChildren || groupChildren.length < 2) continue;
            pairs.push({ members: groupChildren });
        }
        return pairs;
    }

    /**
     * オブジェクトの中心を含むアートボードの矩形を返す。該当が無ければアクティブアートボードを使う。
     * geometricBounds と同じ並び（上 > 下、y は上方向で増加）なので軸関数で扱える
     * @param {PageItem} item - 対象のオブジェクト
     * @returns {number[]} artboardRect [左, 上, 右, 下]
     */
    function artboardRectFor(item) {
        var artboards = app.activeDocument.artboards;
        var bounds = getClipAwareBounds(item, false);
        var centerX = (bounds[0] + bounds[2]) / 2;
        var centerY = (bounds[1] + bounds[3]) / 2;
        for (var i = 0; i < artboards.length; i++) {
            var artboardRect = artboards[i].artboardRect; // [左, 上, 右, 下] / [left, top, right, bottom]
            if (centerX >= artboardRect[0] && centerX <= artboardRect[2] &&
                centerY <= artboardRect[1] && centerY >= artboardRect[3]) {
                return artboardRect;
            }
        }
        return artboards[artboards.getActiveArtboardIndex()].artboardRect;
    }

    /**
     * アートボードモードの作業単位を作る。選択オブジェクトを1つずつ独立した単位にし、
     * applySpacing 側で各オブジェクトとアートボード端の間隔（マージン）を指定値にそろえる
     * @param {PageItem[]} selectedItems - 選択オブジェクト
     * @returns {Object[]} 単位（{ single }）の配列
     */
    function createArtboardUnits(selectedItems) {
        var artboardUnits = [];
        for (var i = 0; i < selectedItems.length; i++) {
            artboardUnits.push({ single: selectedItems[i] });
        }
        return artboardUnits;
    }

    /**
     * 作業単位に含まれるオブジェクトを配列で返す（アートボード：1個、グループ：全メンバー、ペア：2個）
     * @param {Object} pair - 作業単位（{ single } / { members } / { a, b }）
     * @returns {PageItem[]} オブジェクトの配列
     */
    function getPairItems(pair) {
        if (pair.single) return [pair.single];
        if (pair.members) return pair.members;
        return [pair.a, pair.b];
    }

    /**
     * 選択オブジェクトの現在の間隔の平均（pt）を求める。
     * モードに合わせて測る：グループは各グループ内の隣接間隔、アートボードは固定側の端との距離
     * （マージン）、自動ペア認識は各ペアの間隔。測る軸と固定端は fixedSide から決める。
     * 常に geometricBounds（幾何境界）基準
     * @param {PageItem[]} selectedItems - 選択オブジェクト
     * @param {string} mode - "group" / "artboard" / "auto"
     * @param {string} fixedSide - "top" / "left" / "right" / "bottom"
     * @returns {number|null} 平均間隔（pt）。測れない場合は null
     */
    function computeAverageGap(selectedItems, mode, fixedSide) {
        var axis = axisForSide(fixedSide);
        var gaps = [];

        if (mode === "group") {
            // 各グループ内：進行方向順に並べて隣り合う間隔を測る / Adjacent gaps inside each group
            for (var i = 0; i < selectedItems.length; i++) {
                var groupChildren = getGroupChildren(selectedItems[i]);
                if (!groupChildren || groupChildren.length < 2) continue;
                var sortedChildren = groupChildren.slice(0);
                sortedChildren.sort(function (itemA, itemB) {
                    return axis.start(getClipAwareBounds(itemA, false)) - axis.start(getClipAwareBounds(itemB, false));
                });
                for (var j = 1; j < sortedChildren.length; j++) {
                    // 次の先頭辺 - 前の後ろ辺 / next leading edge - previous trailing edge
                    gaps.push(axis.start(getClipAwareBounds(sortedChildren[j], false)) - axis.end(getClipAwareBounds(sortedChildren[j - 1], false)));
                }
            }
        } else if (mode === "artboard") {
            // アートボード：各オブジェクトと固定側のアートボード端との距離（マージン）を測る
            // Artboard: distance (margin) from each object to the fixed artboard edge
            var anchorEnd = isAnchorEnd(fixedSide);
            for (var i = 0; i < selectedItems.length; i++) {
                var itemBounds = getClipAwareBounds(selectedItems[i], false);
                var artboardRect = artboardRectFor(selectedItems[i]);
                gaps.push(anchorEnd ? axis.end(artboardRect) - axis.end(itemBounds)
                    : axis.start(itemBounds) - axis.start(artboardRect));
            }
        } else {
            // 自動ペア認識：各ペアの間隔を測る / Gap of each nearest pair
            var nearestPairs = createNearestPairs(selectedItems);
            for (var i = 0; i < nearestPairs.length; i++) {
                var boundsA = getClipAwareBounds(nearestPairs[i].a, false);
                var boundsB = getClipAwareBounds(nearestPairs[i].b, false);
                var isALeading = axis.start(boundsA) < axis.start(boundsB);
                var leadBounds = isALeading ? boundsA : boundsB;
                var trailBounds = isALeading ? boundsB : boundsA;
                gaps.push(axis.start(trailBounds) - axis.end(leadBounds));
            }
        }

        if (gaps.length === 0) return null;
        var gapSum = 0;
        for (var i = 0; i < gaps.length; i++) gapSum += gaps[i];
        return gapSum / gaps.length;
    }

    // =========================================
    // 設定の保存 / Persistence
    // =========================================
    // OK で設定を覚え、次回開いたときに復元する
    // （モード・キー・プレビュー境界・整列・行揃え・間隔・左右/上下オフセット。数値は pt で保存）。
    // 保存先は2つ：
    //   - 再起動しても残す（Folder.userData/illustrator-scripts/AdjustPairGap.json）… キー・プレビュー境界・整列・行揃え・オフセット
    //   - Illustrator の終了まで（$.global）… モードと間隔。選択内容に依存するので再起動後は毎回選択から決め直す
    // Remember the settings on OK and restore them next time (mode, key side, preview-bounds,
    // alignment, justification, gap, and the horizontal/vertical offsets; numbers stored in pt).
    // Two stores: a file under Folder.userData/illustrator-scripts that survives restarts, and $.global
    // (until Illustrator quits) for mode and gap, which depend on the selection.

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

    /* 再起動しても残す設定。旧 AdjustPairGapSettings.txt は新しい保存が無いときだけ読み継ぐ
       Settings kept across restarts; the old AdjustPairGapSettings.txt is read only until the first save */
    var persistentStore = createSettingsStore(SCRIPT_NAME, "persistent", {
        legacy: function () {
            return readSettingsLegacyFile(Folder.userData + "/AdjustPairGapSettings.txt");
        }
    });
    /* Illustrator の終了まで覚える設定（モード・間隔）/ Settings kept until Illustrator quits (mode, gap) */
    var sessionStore = createSettingsStore(SCRIPT_NAME + "Session", "session");

    /* 既定値。空文字は「保存なし」（選択から決める・その欄は初期値のまま）/ Defaults; "" means nothing saved */
    var DEFAULT_PERSISTENT_SETTINGS = {
        fixedSide: "",
        previewBounds: false,
        alignH: "",
        alignV: "",
        justify: "",
        offsetH: "",  /* pt の文字列 / points as text */
        offsetV: ""   /* pt の文字列 / points as text */
    };
    var DEFAULT_SESSION_SETTINGS = {
        mode: "",
        gap: "",      /* pt の文字列 / points as text */
        margin: ""    /* pt の文字列 / points as text */
    };

    /**
     * 設定を読み込む（再起動しても残す設定に、同一セッションのモード・間隔を重ねる）
     * @returns {Object} 設定（保存が無い項目は既定値）
     */
    function loadSettings() {
        var settings = persistentStore.load(DEFAULT_PERSISTENT_SETTINGS);
        var sessionSettings = sessionStore.load(DEFAULT_SESSION_SETTINGS);
        settings.mode = sessionSettings.mode;
        settings.gap = sessionSettings.gap;
        settings.margin = sessionSettings.margin;
        return settings;
    }

    /**
     * 設定を保存する。モード・間隔は同一セッション用、それ以外はファイルへ
     * @param {Object} settings - 保存する設定
     * @returns {void}
     */
    function saveSettings(settings) {
        sessionStore.save({ mode: settings.mode, gap: settings.gap, margin: settings.margin });
        persistentStore.save({
            fixedSide: settings.fixedSide,
            previewBounds: settings.previewBounds,
            alignH: settings.alignH,
            alignV: settings.alignV,
            justify: settings.justify,
            offsetH: settings.offsetH,
            offsetV: settings.offsetV
        });
    }

    // =========================================
    // メイン処理 / Main
    // =========================================
    (function () {
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }

        var doc = app.activeDocument;

        // doc.selection を配列にコピーしておく（後の選択変更や undo の影響を受けないように）
        // Copy doc.selection into a plain array (immune to later selection changes / undo)
        var liveSelection = doc.selection;
        // selection が無効・未選択のケースを先に弾く（Illustrator では稀に null になる）
        // Guard against an invalid / empty selection (selection can be null in rare cases)
        if (!liveSelection || liveSelection.length === 0) {
            alert(getLabel("alert.selectTwo"));
            return;
        }
        var selectedItems = [];
        for (var i = 0; i < liveSelection.length; i++) {
            selectedItems.push(liveSelection[i]);
        }

        if (selectedItems.length < 2) {
            alert(getLabel("alert.selectTwo"));
            return;
        }

        // モード切り替え時に組み直すペアを保持する / Holds pairs rebuilt when the mode changes
        var objectPairs = [];

        // 前回終了時の設定。初期間隔を「復元後のモード・キー側」で測るため、ダイアログ生成より先に読む。
        // Last-used settings, loaded before building the dialog so the initial gap can be measured
        // with the mode and key side that will actually be restored.
        var savedSettings = loadSettings();

        // 選択がすべてグループなら既定でグループモードにする（それ以外は自動ペア認識）。
        // Default to group mode when every selected object is a group; otherwise auto pair.
        var selectionIsGroupsOnly = true;
        for (var i = 0; i < selectedItems.length; i++) {
            if (selectedItems[i].typename !== "GroupItem") { selectionIsGroupsOnly = false; break; }
        }
        var defaultMode = selectionIsGroupsOnly ? "group" : "auto";

        // 実際に開くときのモードとキー側（保存値が有効ならそちらを優先）。
        // 固定側はファイルに永続する一方で間隔は永続しないので、再起動直後は必ずここで測り直される。
        // Mode and key side the dialog actually opens with (a valid saved value wins). The key side
        // persists across restarts while the gap does not, so the gap is always re-measured here.
        var initialMode = (savedSettings.mode === "group" || savedSettings.mode === "auto" ||
            savedSettings.mode === "artboard") ? savedSettings.mode : defaultMode;
        var initialFixedSide = isFixedSideName(savedSettings.fixedSide) ? savedSettings.fixedSide : "right";

        // 間隔の初期値は選択オブジェクトの現在の平均間隔。測れなければ DEFAULT_GAP を使う。
        // 負（重なり）の場合は 0 にクランプ。Initial gap = current average gap of the selection
        // (clamped to >= 0); falls back to DEFAULT_GAP when nothing measurable.
        var measuredGap = computeAverageGap(selectedItems, (initialMode === "artboard") ? "auto" : initialMode, initialFixedSide);
        var initialGapPoints = (measuredGap !== null) ? Math.max(0, measuredGap) : DEFAULT_GAP;
        // アートボード端からの距離の初期値も同じく現在の平均 / Initial artboard distance = current average as well
        var measuredMargin = computeAverageGap(selectedItems, "artboard", initialFixedSide);
        var initialMarginPoints = (measuredMargin !== null) ? Math.max(0, measuredMargin) : DEFAULT_GAP;

        // =========================================
        // プレビュー / Live preview
        //   巻き戻しは移動量の逆適用で行う（app.undo() は使わない）。
        //   app.undo() をキーボードイベント内で同期実行すると Illustrator が
        //   不安定になり得るため、ここでは記録した移動を translate で打ち消す。
        //   Revert by reversing recorded moves — never app.undo(), which is
        //   unstable when called synchronously inside keyboard event handlers.
        // =========================================
        var appliedMoves = []; // 適用済みの移動 / Applied moves: { targetItem, dx, dy }
        var appliedJustifications = []; // 適用済みの行揃え変更 / Applied justification changes: { targetItem, original }
        // 行揃えの変更で境界が変わったか。プレビューは毎回元位置へ巻き戻すので、境界が変わるのは
        // 行揃えを当てた／戻したときだけ。真のときだけ測り直す（全オブジェクトの visibleBounds
        // 再取得は重く、間隔欄の1打鍵ごとに走ると効いてくる）。
        // Whether justification changed the bounds. The preview always reverts to the original
        // positions, so only applying/reverting justification invalidates them; re-measure only then
        // (re-reading visibleBounds for every object on each keystroke is expensive).
        var boundsCacheStale = false;

        /**
         * 記録した移動を逆向きに適用して元に戻す（位置のみ）。
         * 行揃えはリフレッシュ毎に巻き戻すと resize が連発して重いので、ここでは触らない。
         * 行揃えの巻き戻しは整列系ラジオの変更時とキャンセル時にだけ undoJustifications() で行う
         * @returns {void}
         */
        function undoPreview() {
            for (var i = appliedMoves.length - 1; i >= 0; i--) {
                appliedMoves[i].targetItem.translate(-appliedMoves[i].dx, -appliedMoves[i].dy);
            }
            appliedMoves = [];
        }

        /**
         * テキストの行揃えを justification にそろえ、元の値を記録する（巻き戻し用）。
         * 既に同じなら何もしない（無駄な undo を作らない）。テキスト以外は無視
         * @param {PageItem} targetItem - 対象のオブジェクト
         * @param {Justification|null} justification - 行揃え（null は変更しない）
         * @returns {void}
         */
        function applyJustification(targetItem, justification) {
            if (justification === null) return;
            if (targetItem.constructor.name !== "TextFrame") return;
            var currentJustification = targetItem.textRange.paragraphAttributes.justification;
            if (currentJustification === justification) return;
            appliedJustifications.push({ targetItem: targetItem, original: currentJustification });
            setParagraphJustification(targetItem, justification);
            boundsCacheStale = true;
        }

        /**
         * 記録した行揃え変更を元の値へ戻す
         * @returns {void}
         */
        function undoJustifications() {
            if (appliedJustifications.length === 0) return;
            for (var j = appliedJustifications.length - 1; j >= 0; j--) {
                setParagraphJustification(appliedJustifications[j].targetItem, appliedJustifications[j].original);
            }
            appliedJustifications = [];
            boundsCacheStale = true;
        }

        /**
         * 軸に沿って移動し、巻き戻し用に記録する。移動量は右（水平）/ 下（垂直）で正
         * @param {Object} axis - makeAxis() の軸
         * @param {PageItem} targetItem - 動かすオブジェクト
         * @param {number} travelAmount - 進行方向の移動量（pt）
         * @returns {void}
         */
        function moveByAxis(axis, targetItem, travelAmount) {
            if (travelAmount === 0) return;
            // 垂直は Illustrator の y が上ほど大きいので、下方向(+)へは translate(0, -移動量)
            // Vertical: Illustrator y grows upward, so moving down (+) means translate(0, -amount)
            var dx = axis.vertical ? 0 : travelAmount;
            var dy = axis.vertical ? -travelAmount : 0;
            targetItem.translate(dx, dy);
            appliedMoves.push({ targetItem: targetItem, dx: dx, dy: dy });
        }

        /**
         * グループのメンバー境界のキャッシュを選ぶ（プレビュー境界 / 幾何境界）
         * @param {Object} pair - グループの作業単位
         * @param {boolean} useVisible - プレビュー境界を使うか
         * @returns {number[][]} メンバーごとの境界
         */
        function getMemberBounds(pair, useVisible) {
            return useVisible ? pair.memberVis : pair.memberGeo;
        }

        /**
         * 境界を進行方向（先頭辺の昇順）に並べたインデックス配列を返す
         * @param {number[][]} boundsList - メンバーごとの境界
         * @param {Object} axis - makeAxis() の軸
         * @returns {number[]} インデックスの配列
         */
        function getMemberOrder(boundsList, axis) {
            var memberOrder = [];
            for (var i = 0; i < boundsList.length; i++) memberOrder.push(i);
            memberOrder.sort(function (indexA, indexB) { return axis.start(boundsList[indexA]) - axis.start(boundsList[indexB]); });
            return memberOrder;
        }

        /**
         * グループ内の全オブジェクトを進行方向順に並べ、隣り合う間隔を gap にそろえる。
         * 固定側のオブジェクトは動かさず、そこを起点にカスケードで再配置する。
         * axis で水平/垂直を切り替える（左右→水平、上下→垂直）
         * @param {Object} pair - グループの作業単位
         * @param {string} fixedSide - 固定する側
         * @param {number} gapInPoints - 間隔（pt）
         * @param {boolean} useVisible - プレビュー境界を使うか
         * @param {Object} axis - 間隔の軸
         * @returns {void}
         */
        function distributeGroup(pair, fixedSide, gapInPoints, useVisible, axis) {
            var members = pair.members;
            var cachedBounds = getMemberBounds(pair, useVisible);
            var count = members.length;
            var anchorEnd = isAnchorEnd(fixedSide);
            var memberOrder = getMemberOrder(cachedBounds, axis); // 先頭辺の昇順 / ordered by leading edge

            if (anchorEnd) {
                // 後ろ側（右 or 下）を固定し、後ろから前へ配置 / Anchor the trailing end; walk backward
                var nextLeadingEdge = axis.start(cachedBounds[memberOrder[count - 1]]); // 後ろ端オブジェクトの先頭辺（不動）
                for (var i = count - 2; i >= 0; i--) {
                    var memberIndex = memberOrder[i];
                    var desiredEnd = nextLeadingEdge - gapInPoints;
                    var shiftAmount = desiredEnd - axis.end(cachedBounds[memberIndex]);
                    moveByAxis(axis, members[memberIndex], shiftAmount);
                    nextLeadingEdge = axis.start(cachedBounds[memberIndex]) + shiftAmount; // この要素の新しい先頭辺 / its new leading edge
                }
            } else {
                // 先頭側（左 or 上）を固定し、前から後ろへ配置 / Anchor the leading end; walk forward
                var prevTrailingEdge = axis.end(cachedBounds[memberOrder[0]]); // 先頭端オブジェクトの後ろ辺（不動）
                for (var i = 1; i < count; i++) {
                    var memberIndex = memberOrder[i];
                    var desiredStart = prevTrailingEdge + gapInPoints;
                    var shiftAmount = desiredStart - axis.start(cachedBounds[memberIndex]);
                    moveByAxis(axis, members[memberIndex], shiftAmount);
                    prevTrailingEdge = axis.end(cachedBounds[memberIndex]) + shiftAmount; // この要素の新しい後ろ辺 / its new trailing edge
                }
            }
        }

        /**
         * オブジェクトを alignAxis 方向で基準にそろえる。start = 先頭辺（左 or 上）、end = 後ろ辺（右 or 下）、
         * center = 中央。ギャップ調整は gap 軸方向のみ動かすので、整列軸の位置はキャッシュ境界のまま使える
         * @param {Object} alignAxis - 整列の軸
         * @param {PageItem} targetItem - 動かすオブジェクト
         * @param {number[]} itemBounds - 動かすオブジェクトの境界
         * @param {number[]} anchorBounds - 基準の境界
         * @param {string} alignMode - "none" / "start" / "center" / "end"
         * @returns {void}
         */
        function alignToAnchor(alignAxis, targetItem, itemBounds, anchorBounds, alignMode) {
            if (alignMode === "none") return;
            var alignShift;
            if (alignMode === "start") {
                alignShift = alignAxis.start(anchorBounds) - alignAxis.start(itemBounds);
            } else if (alignMode === "end") {
                alignShift = alignAxis.end(anchorBounds) - alignAxis.end(itemBounds);
            } else { // center
                var anchorCenter = (alignAxis.start(anchorBounds) + alignAxis.end(anchorBounds)) / 2;
                var itemCenter = (alignAxis.start(itemBounds) + alignAxis.end(itemBounds)) / 2;
                alignShift = anchorCenter - itemCenter;
            }
            moveByAxis(alignAxis, targetItem, alignShift);
        }

        /**
         * グループの固定端メンバー（キーオブジェクト）のインデックスを返す。並び順は不変なので
         * キャッシュ境界で判定して十分（ライブ境界を読まない）
         * @param {Object} pair - グループの作業単位
         * @param {Object} gapAxis - 間隔の軸
         * @param {boolean} anchorEnd - 後ろ側を固定するか
         * @param {boolean} useVisible - プレビュー境界を使うか
         * @returns {number} メンバーのインデックス
         */
        function groupAnchorIndex(pair, gapAxis, anchorEnd, useVisible) {
            var memberOrder = getMemberOrder(getMemberBounds(pair, useVisible), gapAxis);
            return anchorEnd ? memberOrder[memberOrder.length - 1] : memberOrder[0];
        }

        /**
         * グループの各メンバーを固定端のメンバー（アンカー）に整列軸方向でそろえる。
         * 行揃えは間隔調整より前に適用して境界を取り直す（cachePairBounds）ので、ここはキャッシュ境界で十分
         * @param {Object} pair - グループの作業単位
         * @param {Object} gapAxis - 間隔の軸
         * @param {boolean} anchorEnd - 後ろ側を固定するか
         * @param {boolean} useVisible - プレビュー境界を使うか
         * @param {Object} alignAxis - 整列の軸
         * @param {string} alignMode - "none" / "start" / "center" / "end"
         * @returns {void}
         */
        function alignGroup(pair, gapAxis, anchorEnd, useVisible, alignAxis, alignMode) {
            if (alignMode === "none") return;
            var members = pair.members;
            var cachedBounds = getMemberBounds(pair, useVisible);
            var anchorIndex = groupAnchorIndex(pair, gapAxis, anchorEnd, useVisible); // 固定端のメンバー / member at the fixed end
            var anchorBounds = cachedBounds[anchorIndex];
            for (var i = 0; i < members.length; i++) {
                if (i === anchorIndex) continue;
                alignToAnchor(alignAxis, members[i], cachedBounds[i], anchorBounds, alignMode);
            }
        }

        /**
         * アートボードモード：オブジェクトとアートボード端の間隔（マージン）を指定値にそろえ、
         * アートボードを基準に整列し、位置オフセットをかける（アートボード基準なので常に対象）
         * @param {Object} pair - アートボードの作業単位（{ single }）
         * @param {Object} spacingContext - applySpacing() の設定
         * @returns {void}
         */
        function applyArtboardMargin(pair, spacingContext) {
            var axis = spacingContext.axis;
            var gapInPoints = spacingContext.gapInPoints;
            var singleBounds = spacingContext.useVisible ? pair.visibleS : pair.geometricS;
            var artboardRect = pair.artboardRect;
            var marginShift = spacingContext.anchorEnd
                ? (axis.end(artboardRect) - gapInPoints) - axis.end(singleBounds)    // 右/下端から内側へ / inset from trailing edge
                : (axis.start(artboardRect) + gapInPoints) - axis.start(singleBounds); // 左/上端から内側へ / inset from leading edge
            moveByAxis(axis, pair.single, marginShift);
            if (spacingContext.alignMode !== "none") {
                alignToAnchor(spacingContext.alignAxis, pair.single, singleBounds, artboardRect, spacingContext.alignMode);
            }
            moveByAxis(spacingContext.alignAxis, pair.single, spacingContext.offsetAlong); // 位置オフセット / offset
        }

        /**
         * グループモード：全オブジェクトを等間隔に分配（固定側を基準）し、整列してから、
         * キーオブジェクト（固定端メンバー）以外を直交方向へずらす
         * @param {Object} pair - グループの作業単位（{ members }）
         * @param {Object} spacingContext - applySpacing() の設定
         * @returns {void}
         */
        function applyGroupSpacing(pair, spacingContext) {
            var axis = spacingContext.axis;
            var anchorEnd = spacingContext.anchorEnd;
            var useVisible = spacingContext.useVisible;
            distributeGroup(pair, spacingContext.fixedSide, spacingContext.gapInPoints, useVisible, axis);
            alignGroup(pair, axis, anchorEnd, useVisible, spacingContext.alignAxis, spacingContext.alignMode);
            // 位置オフセット：キーオブジェクト（固定端メンバー）以外を直交方向へずらす / Offset non-key members only
            if (spacingContext.offsetAlong !== 0) {
                var keyMemberIndex = groupAnchorIndex(pair, axis, anchorEnd, useVisible);
                for (var j = 0; j < pair.members.length; j++) {
                    if (j === keyMemberIndex) continue;
                    moveByAxis(spacingContext.alignAxis, pair.members[j], spacingContext.offsetAlong);
                }
            }
        }

        /**
         * 自動ペア認識：2オブジェクトの間隔を調整する（行揃え後の境界）。固定側を基準に動く側だけ移動し、
         * 同じ動く側を整列軸でも固定側へそろえ、位置オフセットをかける
         * @param {Object} pair - ペアの作業単位（{ a, b }）
         * @param {Object} spacingContext - applySpacing() の設定
         * @returns {void}
         */
        function applyPairGap(pair, spacingContext) {
            var axis = spacingContext.axis;
            var gapInPoints = spacingContext.gapInPoints;
            var boundsA = spacingContext.useVisible ? pair.visibleA : pair.geometricA;
            var boundsB = spacingContext.useVisible ? pair.visibleB : pair.geometricB;

            // 進行方向の先頭辺で前後を判定 / Decide leading/trailing by the axis start edge
            var leadObject, trailObject, leadBounds, trailBounds;
            if (axis.start(boundsA) < axis.start(boundsB)) {
                leadObject = pair.a; leadBounds = boundsA;
                trailObject = pair.b; trailBounds = boundsB;
            } else {
                leadObject = pair.b; leadBounds = boundsB;
                trailObject = pair.a; trailBounds = boundsA;
            }

            var gapShift, movedObject, movedBounds, anchorBounds;
            if (spacingContext.anchorEnd) {
                // 後ろ側（右 or 下）を固定：先頭側オブジェクトを動かす / Fix trailing end, move the leading object
                gapShift = (axis.start(trailBounds) - gapInPoints) - axis.end(leadBounds);
                moveByAxis(axis, leadObject, gapShift);
                movedObject = leadObject; movedBounds = leadBounds; anchorBounds = trailBounds;
            } else {
                // 先頭側（左 or 上）を固定：後ろ側オブジェクトを動かす / Fix leading end, move the trailing object
                gapShift = (axis.end(leadBounds) + gapInPoints) - axis.start(trailBounds);
                moveByAxis(axis, trailObject, gapShift);
                movedObject = trailObject; movedBounds = trailBounds; anchorBounds = leadBounds;
            }
            // 整列はギャップ軸と直交方向：ギャップ移動で整列軸の値は変わらないのでキャッシュ境界で可。
            // Alignment is perpendicular to the gap; the gap move doesn't change the align-axis value, so cache is fine.
            if (spacingContext.alignMode !== "none") {
                alignToAnchor(spacingContext.alignAxis, movedObject, movedBounds, anchorBounds, spacingContext.alignMode);
            }
            moveByAxis(spacingContext.alignAxis, movedObject, spacingContext.offsetAlong); // 位置オフセット（移動側のみ）/ position offset (moved object only)
        }

        /**
         * 設定値で各ペアの間隔を調整する。固定側から軸（水平/垂直）と固定端（先頭/後ろ）を決める。
         * alignMode は整列（ギャップ軸に直交する方向、固定オブジェクト基準）。
         * 位置オフセット（offsetAlong）も直交方向で、キーオブジェクトでない側（移動側）だけをずらす（右＝正／下＝正）
         * @param {string} fixedSide - 固定する側
         * @param {number} gapInPoints - 間隔（pt）
         * @param {string} boundsType - "visibleBounds" または "geometricBounds"
         * @param {string} alignMode - "none" / "start" / "center" / "end"
         * @param {number} offsetAlong - 位置オフセット（pt）
         * @param {string} justifyMode - 行揃えモード
         * @returns {void}
         */
        function applySpacing(fixedSide, gapInPoints, boundsType, alignMode, offsetAlong, justifyMode) {
            var axis = axisForSide(fixedSide);
            var spacingContext = {
                fixedSide: fixedSide,
                gapInPoints: gapInPoints,
                useVisible: (boundsType === "visibleBounds"),
                axis: axis,
                anchorEnd: isAnchorEnd(fixedSide),
                alignAxis: makeAxis(!axis.vertical), // 整列はギャップ軸に直交 / perpendicular to the gap axis
                alignMode: alignMode,
                offsetAlong: offsetAlong,
                justifyMode: justifyMode
            };

            // 行揃えを先に全テキストへ適用し、境界を取り直す（ポイント文字は行揃えで字幅が変わるため、
            // 間隔・整列を行揃え後の実際の形で計算する）。applyJustification は冪等。
            // Apply justification to all text FIRST, then re-measure bounds, so gap/align use the
            // post-justification shape (point-text width changes with justification). Idempotent.
            for (var i = 0; i < objectPairs.length; i++) {
                var pairItems = getPairItems(objectPairs[i]);
                for (var j = 0; j < pairItems.length; j++) {
                    applyJustification(pairItems[j], resolveJustification(pairItems[j], spacingContext));
                }
            }
            // 行揃えで境界が変わったときだけ取り直す / Re-cache only when justification changed the bounds
            if (boundsCacheStale) {
                cachePairBounds(objectPairs);
                boundsCacheStale = false;
            }

            for (var k = 0; k < objectPairs.length; k++) {
                var pair = objectPairs[k];
                if (pair.single) {
                    applyArtboardMargin(pair, spacingContext);
                } else if (pair.members) {
                    applyGroupSpacing(pair, spacingContext);
                } else {
                    applyPairGap(pair, spacingContext);
                }
            }
        }

        /**
         * 直前のプレビューを巻き戻してから再適用する。
         * 行揃え・整列ともプレビュー時点で最終結果と一致するので、OK では別処理は不要
         * @param {string} fixedSide - 固定する側
         * @param {number} gapInPoints - 間隔（pt）
         * @param {string} boundsType - "visibleBounds" または "geometricBounds"
         * @param {string} alignMode - "none" / "start" / "center" / "end"
         * @param {number} offsetAlong - 位置オフセット（pt）
         * @param {string} justifyMode - 行揃えモード
         * @returns {void}
         */
        function runPreview(fixedSide, gapInPoints, boundsType, alignMode, offsetAlong, justifyMode) {
            undoPreview();
            applySpacing(fixedSide, gapInPoints, boundsType, alignMode, offsetAlong, justifyMode);
            app.redraw();
        }

        /**
         * 各ペアの元の境界をキャッシュする。
         * 適用時は常に元位置へ巻き戻してから計算するので、ここで一度取れば使い回せる
         * @param {Object[]} pairs - 作業単位の配列
         * @returns {void}
         */
        function cachePairBounds(pairs) {
            for (var i = 0; i < pairs.length; i++) {
                var pair = pairs[i];
                if (pair.single) {
                    // アートボード：オブジェクト境界と所属アートボードの矩形をキャッシュ
                    // Artboard: cache the object's bounds and its artboard rect
                    pair.geometricS = getClipAwareBounds(pair.single, false);
                    pair.visibleS = getClipAwareBounds(pair.single, true);
                    pair.artboardRect = artboardRectFor(pair.single);
                } else if (pair.members) {
                    // グループ：全メンバーの境界をキャッシュ / Group: cache every member's bounds
                    pair.memberGeo = [];
                    pair.memberVis = [];
                    for (var j = 0; j < pair.members.length; j++) {
                        pair.memberGeo.push(getClipAwareBounds(pair.members[j], false));
                        pair.memberVis.push(getClipAwareBounds(pair.members[j], true));
                    }
                } else {
                    pair.geometricA = getClipAwareBounds(pair.a, false);
                    pair.visibleA = getClipAwareBounds(pair.a, true);
                    pair.geometricB = getClipAwareBounds(pair.b, false);
                    pair.visibleB = getClipAwareBounds(pair.b, true);
                }
            }
        }

        /**
         * モードに応じてペアを組み直す。境界キャッシュは必ず元位置で取るため、先にプレビューを巻き戻してから組む
         * @param {string} mode - "auto" / "group" / "artboard"
         * @returns {void}
         */
        function buildPairs(mode) {
            undoPreview();
            var pairs;
            if (mode === "group") {
                pairs = createGroupPairs(selectedItems);
            } else if (mode === "artboard") {
                pairs = createArtboardUnits(selectedItems);
            } else {
                pairs = createNearestPairs(selectedItems);
            }
            cachePairBounds(pairs);
            boundsCacheStale = false;
            objectPairs = pairs;
        }

        /**
         * 前回終了時の設定をダイアログへ戻す（モード・キー・プレビュー境界・整列・行揃え・間隔・左右/上下オフセット）。
         * モードとキー側は初期間隔を測ったときと同じ値を使う。数値は pt で保存しているので定規の単位の表示へ戻す。
         * 整列とオフセットは向きごとの控えに入れておき、パネルを切り替えたときに反映する
         * @param {Object} dialogControls - buildSettingsDialog() の戻り値
         * @param {Object} orientationValues - 向きごとの控え（h / v）
         * @returns {void}
         */
        function restoreDialogSettings(dialogControls, orientationValues) {
            var alignRadios = dialogControls.alignmentRefs.alignRadios;
            dialogControls.modeRefs.setMode(initialMode);
            dialogControls.fixedSideRefs.setFixedSide(initialFixedSide);
            if (savedSettings.previewBounds) dialogControls.gapRefs.previewBoundsCheckbox.value = true;
            // 整列（キーは none/start/center/end）/ Alignment
            if (alignRadios[savedSettings.alignH]) orientationValues.h.align = savedSettings.alignH;
            if (alignRadios[savedSettings.alignV]) orientationValues.v.align = savedSettings.alignV;
            // テキストの行揃え / Text alignment
            if (savedSettings.justify) dialogControls.justifyRefs.setJustifyMode(savedSettings.justify);
            // 数値（間隔・左右・上下）/ Numeric values (gap, horizontal/vertical offsets)
            var savedGapDisplay = savedPointsToDisplayText(savedSettings.gap);
            if (savedGapDisplay !== null) dialogControls.gapRefs.spacingInput.text = savedGapDisplay;
            var savedMarginDisplay = savedPointsToDisplayText(savedSettings.margin);
            if (savedMarginDisplay !== null) dialogControls.marginRefs.marginInput.text = savedMarginDisplay;
            var savedOffsetHDisplay = savedPointsToDisplayText(savedSettings.offsetH);
            if (savedOffsetHDisplay !== null) orientationValues.h.offset = savedOffsetHDisplay;
            var savedOffsetVDisplay = savedPointsToDisplayText(savedSettings.offsetV);
            if (savedOffsetVDisplay !== null) orientationValues.v.offset = savedOffsetVDisplay;
        }

        /**
         * ダイアログを生成して表示する。OK では現在の設定をすべて保存する（数値は pt で保存）
         * @returns {boolean} OK なら true
         */
        function showSettingsDialog() {
            var dialogControls = buildSettingsDialog(initialGapPoints, initialMarginPoints);
            var settingsDialog = dialogControls.settingsDialog;
            var modeRefs = dialogControls.modeRefs;
            var fixedSideRefs = dialogControls.fixedSideRefs;
            var gapRefs = dialogControls.gapRefs;
            var marginRefs = dialogControls.marginRefs;
            var alignmentRefs = dialogControls.alignmentRefs;
            var justifyRefs = dialogControls.justifyRefs;
            var alignRadios = alignmentRefs.alignRadios;
            var offsetInput = alignmentRefs.offsetInput;

            var orientationSwitcher = createOrientationSwitcher(fixedSideRefs, alignmentRefs);
            var orientationValues = orientationSwitcher.orientationValues;
            restoreDialogSettings(dialogControls, orientationValues);

            /**
             * 現在の設定でプレビューを更新する（行揃え・整列とも最終結果と一致）
             * @returns {void}
             */
            function refreshPreview() {
                runPreview(fixedSideRefs.getFixedSide(), getActiveGapInPoints(), gapRefs.getBoundsType(),
                    getAlignValue(alignRadios), displayTextToPoints(offsetInput.text), justifyRefs.getJustifyMode());
            }

            /**
             * 今のモードで使う間隔を返す（アートボードは端からの距離、それ以外はオブジェクト同士の間隔）
             * @returns {number} 間隔（pt）
             */
            function getActiveGapInPoints() {
                return (modeRefs.getMode() === "artboard") ? marginRefs.getMarginInPoints() : gapRefs.getSpacingInPoints();
            }

            /**
             * モードに合わせて［オフセット］の間隔と［アートボード］の距離の有効／無効を切り替える
             * @returns {void}
             */
            function updateModeFields() {
                var isArtboard = (modeRefs.getMode() === "artboard");
                gapRefs.spacingRow.enabled = !isArtboard;
                marginRefs.marginRow.enabled = isArtboard;
                redrawSteppersIn(gapRefs.spacingRow); /* ∧∨のディム表示を切り替える / update stepper dimming */
                redrawSteppersIn(marginRefs.marginRow);
            }

            /**
             * 行揃えの対象・向きが変わりうる操作（モード／キー／整列の切替）用：先に行揃えを元へ戻してから
             * プレビューを更新する。これで「なし」へ戻したときや別の向きへ変えたときに正しく反映される
             * @returns {void}
             */
            function refreshPreviewResetJustify() {
                undoJustifications();
                refreshPreview();
            }

            /**
             * モードを切り替えてペアを組み直し、プレビューを更新する。
             * モードで対象オブジェクトが変わるので行揃えを元へ戻してから組み直す
             * @returns {void}
             */
            function onModeChange() {
                updateModeFields();
                undoJustifications();
                buildPairs(modeRefs.getMode());
                refreshPreview();
            }

            /**
             * 整列の変更時：中央↔それ以外でオフセットの有効/無効が変わるので更新してからプレビュー
             * @returns {void}
             */
            function onAlignChange() {
                orientationSwitcher.updateActivePanels();
                refreshPreviewResetJustify();
            }

            // 設定変更でライブプレビュー / Update preview on change
            for (var i = 0; i < modeRefs.modeRadios.length; i++) {
                modeRefs.modeRadios[i].onClick = onModeChange;
            }
            // 固定側の9軸：プレビュー更新（軸の切替もここで反映）
            // Fixed-side anchor widget: refresh (axis switch applies here too)
            fixedSideRefs.setOnChange(function () {
                orientationSwitcher.updateActivePanels();
                refreshPreviewResetJustify();
            });
            // 間隔・位置オフセット：入力でプレビュー更新（∧∨と↑↓キーも onChanging 経由で更新）
            // Gap and offset: refresh on input (steppers and arrow keys go through onChanging too)
            gapRefs.spacingInput.onChanging = refreshPreview;
            marginRefs.marginInput.onChanging = refreshPreview;
            offsetInput.onChanging = refreshPreview;
            gapRefs.previewBoundsCheckbox.onClick = refreshPreview;
            // 整列ラジオ：オフセットの有効/無効を更新し、行揃えを戻してから更新 / Alignment radios
            for (var alignKey in alignRadios) { alignRadios[alignKey].onClick = onAlignChange; }
            // 整列のキーボードショートカット（水平 L/C/R・垂直 T/M/B）。今の向きで読み替える / Alignment keyboard shortcuts
            addAlignmentKeyHandler(settingsDialog, alignRadios, orientationSwitcher.isVerticalGap, [gapRefs.spacingInput, marginRefs.marginInput, offsetInput]);
            // テキストの行揃えボタン：押した値をアクティブにし、行揃えを戻してから再適用
            // Justification buttons: activate the clicked value, revert justification, then refresh
            var justifyButtons = justifyRefs.buttons;
            for (var k = 0; k < justifyButtons.length; k++) {
                justifyButtons[k].onClick = function () {
                    justifyRefs.setJustifyMode(this.justifyId);
                    refreshPreviewResetJustify();
                };
            }

            // ダイアログ表示時に既定モードでペアを組んで初回プレビュー（同期側 undo を避けて onShow から起動）
            // Build pairs for the default mode, then run the first preview (from onShow to avoid sync undo)
            settingsDialog.onShow = function () {
                updateModeFields();
                orientationSwitcher.updateActivePanels(); // 既定のキー側に合わせて水平/垂直パネルとオフセットの有効/無効を初期化 / Init enabled state
                buildPairs(modeRefs.getMode());
                refreshPreview();
            };

            prepareDialogWindow(settingsDialog, SCRIPT_NAME);
            var isAccepted = (settingsDialog.show() === 1);
            if (isAccepted) {
                // プレビュー状態がそのまま最終結果（行揃え・整列とも反映済み）なので、確定処理は保存のみ。
                // The preview already is the final result (justification + alignment), so OK just saves.
                orientationSwitcher.stashOrientationValues(); // 出ている向きの値を控えへ入れてから保存 / stash the shown values first
                saveSettings({
                    mode: modeRefs.getMode(),
                    fixedSide: fixedSideRefs.getFixedSide(),
                    previewBounds: !!gapRefs.previewBoundsCheckbox.value,
                    alignH: orientationValues.h.align,
                    alignV: orientationValues.v.align,
                    justify: justifyRefs.getJustifyMode(),
                    gap: String(gapRefs.getSpacingInPoints()),
                    margin: String(marginRefs.getMarginInPoints()),
                    offsetH: String(displayTextToPoints(orientationValues.h.offset)),
                    offsetV: String(displayTextToPoints(orientationValues.v.offset))
                });
            }
            return isAccepted;
        }

        // OK はプレビューをそのまま確定。キャンセルは位置と行揃えを巻き戻す
        // OK keeps the applied preview; cancel reverts it (position + justification)
        if (!showSettingsDialog()) {
            undoPreview();
            undoJustifications();
            app.redraw();
        }
    })();

})();
