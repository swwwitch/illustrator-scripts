#target illustrator
#targetengine "FunnelFlowMakerEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.FunnelFlowMaker
Meta-Default-language=ja
Name=数値や並んだ図形からファネル図を作る
Name[en]=Make a funnel chart from numbers or a row of shapes
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.0.1
Release-Date=2026-12-20
Tags=shape,シェイプ
X-com.swwwitch-Script-Name=FunnelFlowMaker
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FunnelFlowMaker.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/FunnelFlowMaker.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/shape/FunnelFlowMaker.jsx
Description-BEGIN
[ja]
数値に比例した長さのバーを作り、曲線の帯でつないでファネル図にします。数値は選択したテキストから読むか、ダイアログボックスに入力します。
左右か上下に並べた長方形などの図形を選択しているときは、その図形を帯でつなぎます。
[en]
Draws bars with lengths proportional to numbers and connects them with curved bands to make a funnel chart. The numbers come from the selected texts or the dialog.
When shapes placed in a row or a column are selected, it connects those shapes instead.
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
    "Version": "1.0.1",
    "Name": "数値や並んだ図形からファネル図を作る",
    "X-com.swwwitch-Script-Name": "FunnelFlowMaker",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FunnelFlowMaker.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/FunnelFlowMaker.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/shape/FunnelFlowMaker.jsx"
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

    /* ダイアログボックスの初期値（2回目からは前回の設定）/ Initial dialog values (later runs use the last ones) */
    var DEFAULT_SETTINGS = {
        /* 数値からバーを作るとき（長さは pt）/ When drawing bars from numbers (lengths in pt) */
        valuesText: "1,000\n600\n250\n80", /* 数値。1行に1つ / numbers, one per line */
        direction: "horizontal",  /* 進む方向："horizontal"（左から右）/ "vertical"（上から下）/ flow direction */
        maxLengthPt: 300,         /* 最大の数値のバーの長さ / length of the bar with the largest value */
        barThicknessPt: 130,      /* バーの太さ（進む方向の大きさ）/ bar size along the flow */
        barGapPt: 65,             /* バーの間隔 / gap between bars */
        barColorHex: "#000000",   /* バーの色 / bar color */
        addLabels: true,          /* 数値のラベルを付ける / add value labels */
        labelSizePt: 26,          /* 数値の文字サイズ（pt。数値のテキストを選択しているときは、そのサイズ）/ value size (pt); a selected number text overrides it */
        /* 共通 / Common */
        ratioPercent: 100,        /* 比率（%）。100 は数値どおり、下げるほど小さい数値も長くなる（50 で平方根）/ length ratio (%): 100 follows the values, lower values even them out (50 = square root) */
        rateSizeRatio: 0.6,       /* 割合の文字サイズ（数値の文字サイズに対する割合）/ size of the percentages, as a ratio of the value size */
        curvePercent: 100,        /* カーブの強さ（%）。0 は直線 / curve strength (%), 0 = straight */
        colorMode: "single",      /* 帯の色："single"（単色）/ "previous"（前の図形と同じ）/ band color mode */
        bandColorHex: "#C4C4C4",  /* 単色のときの帯の色（グレーは CMYK ドキュメントで K だけ）/ band color in single mode (grays become K-only in CMYK) */
        bandOpacity: 100,         /* 帯の不透明度（%）/ band opacity (%) */
        showRates: true,          /* 直前の数値に対する割合（%）を付ける / add percentages of the previous value */
        heightMode: "keep"        /* 図形の高さ（上下に並ぶときは幅）："keep"（変えない）/ "proportional"（数値に合わせる）/ shape heights */
    };

    var CHART_GROUP_NAME = "Funnel Chart"; /* 数値から作った図全体のグループの名前 / name of the group holding a chart made from numbers */
    var ALIGNED_THICKNESS_RATIO = 0.67; /* 並んだ数値にバーを合わせるときの太さの初期値（数値の間隔に対する割合）/ initial bar thickness when fitting bars to laid-out numbers, as a ratio of their pitch */
    var GROUP_NAME   = "Funnel Flow"; /* 帯のグループの名前。選択にこの名前のグループがあれば作り直す / name of the created group; a selected group with this name is redrawn */
    var MIN_RATIO_PERCENT = 10;       /* 比率の下限（%）/ lowest ratio (%) */
    var BAND_TUCK_PT = 1;             /* 帯の両端を図形の下に入れる長さ（pt）/ how far the band ends go under the shapes (pt) */

    /* 数値のすぐ後ろに付く単位と倍率 / Units right after a number, with their multipliers */
    var VALUE_UNITS = { "千": 1000, "万": 10000, "億": 100000000, "K": 1000, "M": 1000000 };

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

    var VALUES_FIELD_SIZE = [220, 100]; /* 数値の入力欄の大きさ / size of the numbers field */
    var LABEL_WIDTH       = 80;       /* 項目名の幅 / label width */
    var FIELD_CHARS       = 6;        /* 数値欄の文字数 / numeric field characters */
    var COLOR_SWATCH_SIZE = [40, 20]; /* 色見本の大きさ / color swatch size */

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

    // =========================================
    // ローカライズ / Localization
    // =========================================

    var LABELS = {
        dialog: {
            title: { ja: "ファネル図を作成", en: "Create Funnel Chart" }
        },
        panel: {
            bar:    { ja: "バー", en: "Bars" },
            textSize: { ja: "文字サイズ", en: "Text Size" },
            band:   { ja: "帯", en: "Bands" },
            height: { ja: "図形の高さ", en: "Shape Heights" },
            width:  { ja: "図形の幅", en: "Shape Widths" }
        },
        radio: {
            single:       { ja: "単色", en: "Single Color" },
            previous:     { ja: "前の図形と同じ", en: "Same as Previous Shape" },
            horizontal:   { ja: "左から右", en: "Left to Right" },
            vertical:     { ja: "上から下", en: "Top to Bottom" },
            keep:         { ja: "変えない", en: "Keep" },
            proportional: { ja: "数値に合わせる", en: "Fit to Values" }
        },
        fieldLabel: {
            maxLength:    { ja: "最大の長さ", en: "Max Length" },
            ratio:        { ja: "比率", en: "Ratio" },
            barThickness: { ja: "太さ", en: "Thickness" },
            barGap:      { ja: "間隔", en: "Gap" },
            barColor:    { ja: "色", en: "Color" },
            labelSize:   { ja: "数値", en: "Values" },
            rateSize:    { ja: "割合", en: "Percentages" },
            curve:       { ja: "カーブ", en: "Curve" },
            bandColor:   { ja: "色", en: "Color" },
            bandOpacity: { ja: "不透明度", en: "Opacity" }
        },
        checkbox: {
            addLabels: { ja: "数値のラベルを付ける", en: "Add Value Labels" },
            showRates: { ja: "割合（%）を付ける", en: "Add Percentages" }
        },
        note: {
            valuesFormat: { ja: "数値を1行に1つ", en: "One number per line" },
            noValues: { ja: "各図形の数値が必要です", en: "Needs a number for each shape" }
        },
        tooltip: {
            valuesText: {
                ja: "1行に1つ、先頭のバーから順に書きます。「訪問者 53,928」のように名前を付けると、ラベルにも入ります。",
                en: "One number per line, from the first bar. A name such as \"Visitors 53,928\" also appears in the label."
            },
            maxLength: { ja: "最大の数値のバーの長さ。ほかのバーは数値と［比率］で決まります。", en: "Length of the bar with the largest value; the others follow the values and Ratio." },
            ratio: {
                ja: "100%で数値どおりの長さ。下げるほど差がゆるやかになり、小さい数値のバーが見やすくなります。順番は変わりませんが、数値には比例しなくなります。",
                en: "100% follows the values exactly. Lower values even out the differences so small bars are easier to see; the order stays, but lengths are no longer proportional."
            },
            barThickness: { ja: "進む方向のバーの大きさ（［左から右］では幅、［上から下］では高さ）", en: "Bar size along the flow: width for Left to Right, height for Top to Bottom" },
            showRates: {
                ja: "直前の数値に対する割合を、図形の間に置きます。数値のテキストが必要です。",
                en: "Places each value's percentage of the previous value between the shapes. Needs the numbers."
            },
            curve: {
                ja: "0%で直線、大きくするほどなめらかなカーブになります。",
                en: "0% draws straight edges; higher values draw smoother curves."
            },
            previousColor: {
                ja: "帯の手前（左か上）にある図形の塗りを使います。塗りが無い図形では［単色］の色になります。",
                en: "Uses the fill of the shape before each band (left or above), or the single color when it has no fill."
            },
            bandColor: { ja: "クリックしてカラーピッカーで選びます。", en: "Click to choose with the Color Picker." },
            proportional: {
                ja: "一緒に選択した数値のテキストを読み、最大の数値の図形を基準に、ほかの図形の高さ（上下に並ぶときは幅）を変えます。",
                en: "Reads the selected number texts and resizes the other shapes relative to the one with the largest value."
            },
            reset:    { ja: "設定を初期値に戻します。", en: "Restores the default settings." },
            stepUp: {
                ja: "値を増やす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Increase (Shift-click to snap to 10s, Option-click by 0.1)"
            },
            stepDown: {
                ja: "値を減らす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Decrease (Shift-click to snap to 10s, Option-click by 0.1)"
            }
        },
        button: {
            reset:  { ja: "リセット", en: "Reset" },
            cancel: { ja: "キャンセル", en: "Cancel" },
            ok:     { ja: "作成", en: "Create" }
        },
        alert: {
            noDocument: { ja: "ドキュメントを開いてください。", en: "Open a document first." },
            needValues: { ja: "数値を2行以上入力してください。", en: "Enter at least two lines with numbers." },
            lockedLayer: { ja: "作業中のレイヤーがロックされているか、非表示になっています。", en: "The active layer is locked or hidden." },
            needShapes: {
                ja: "左右か上下にアキをあけて並べた図形を2つ以上選択してください。",
                en: "Select two or more shapes placed in a row or a column with gaps between them."
            }
        }
    };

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
    // 本体 / Main
    // =========================================

    var settingsStore = createSettingsStore(SCRIPT_NAME, "persistent");

    /**
     * 選択した図形を先頭（左か上）から順に帯でつなぐ。図形を選択していないときは、数値からバーも作る
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }
        var doc = app.activeDocument;
        var funnelSource = readFunnelSource(doc.selection);
        var isFromNumbers = (funnelSource.bars.length === 0);
        if (!isFromNumbers && !hasConnectableGap(funnelSource.bars)) {
            alert(getLabel("alert.needShapes"));
            return;
        }
        var numberSource = isFromNumbers ? readNumberSource(doc) : null;
        if (numberSource && (numberSource.layer.locked || !numberSource.layer.visible)) {
            alert(getLabel("alert.lockedLayer"));
            return;
        }

        var savedSettings = settingsStore.load(DEFAULT_SETTINGS);
        var settings = showFunnelDialog(doc, funnelSource, numberSource, savedSettings);
        if (!settings) return;
        /* 並んだ数値から決めた太さは覚えない / Do not remember a thickness taken from laid-out numbers */
        if (numberSource && isAlignedToTexts(numberSource, parseValueLines(settings.valuesText).length, settings.direction === "vertical")) {
            settings.barThicknessPt = savedSettings.barThicknessPt;
        }
        /* テキストから取った文字サイズも覚えない / Do not remember a size taken from the texts either */
        if (numberSource && numberSource.sampleText) settings.labelSizePt = savedSettings.labelSizePt;
        /* 数値が無くて選べなかったときは、前回の高さの設定を残す / Keep the saved height mode when it could not be chosen */
        if (!funnelSource.hasValues) settings.heightMode = savedSettings.heightMode;
        if (!numberSource && !funnelSource.hasValues) settings.showRates = savedSettings.showRates;
        if (!numberSource) settings.labelSizePt = savedSettings.labelSizePt;
        settingsStore.save(settings);
    }

    // -----------------------------------------
    // 選択の読み取り / Reading the selection
    // -----------------------------------------

    /**
     * 選択を、図形・数値・前回作った帯に分ける（グループの中もたどる。クリップグループは1つの図形とみなす）。
     * 位置は、進む方向の座標（左右なら X、上下なら -Y）と、それに直交する座標で持つ
     * @param {*} selection - doc.selection
     * @returns {{bars: Object[], isVertical: boolean, hasValues: boolean, selectedItems: PageItem[], previousGroups: GroupItem[]}} 先頭から順の図形（makeBar() の形）・上下に並んでいるか・全図形に数値があるか・元の選択（前回の帯を除く）・前回の帯
     */
    function readFunnelSource(selection) {
        var topItems = normalizeSelectionItems(selection);
        var collectedItems = collectSelectionItems(topItems, {
            skipGuides: true,
            accept: function (item) {
                if (item.typename === "GroupItem") return item.name === GROUP_NAME || item.clipped;
                return item.typename !== "Layer";
            }
        });

        var shapeEntries = [];
        var textEntries = [];
        var previousGroups = [];
        for (var i = 0; i < collectedItems.length; i++) {
            var collectedItem = collectedItems[i];
            if (collectedItem.typename === "GroupItem" && collectedItem.name === GROUP_NAME) {
                previousGroups.push(collectedItem);
                continue;
            }
            var itemBounds = getClipAwareBounds(collectedItem, false);
            if (!itemBounds) continue;
            var itemEntry = makeEntry(collectedItem, itemBounds);
            if (collectedItem.typename === "TextFrame") {
                itemEntry.value = parseValueText(collectedItem.contents);
                if (itemEntry.value <= 0) continue;
                itemEntry.centerY = measureTextCenterY(collectedItem);
                textEntries.push(itemEntry);
                continue;
            }
            /* 罫線のように幅か高さの無いものは外す / Skip rules, which have no width or no height */
            if (itemBounds[1] - itemBounds[3] <= SELECTION_ITEMS_TOLERANCE || itemBounds[2] - itemBounds[0] <= SELECTION_ITEMS_TOLERANCE) continue;
            shapeEntries.push(itemEntry);
        }

        var isVertical = shapeEntries.length > 0 && getSpread(shapeEntries, "centerY") > getSpread(shapeEntries, "centerX");
        var bars = [];
        for (var j = 0; j < shapeEntries.length; j++) insertInOrder(bars, makeBar(shapeEntries[j].item, shapeEntries[j].bounds, isVertical), "start");
        assignBarValues(bars, textEntries, isVertical);

        var hasValues = bars.length > 0;
        for (var k = 0; k < bars.length; k++) {
            if (!bars[k].value) hasValues = false;
        }
        var selectedItems = [];
        for (var m = 0; m < topItems.length; m++) {
            if (!containsItem(previousGroups, topItems[m])) selectedItems.push(topItems[m]);
        }
        return { bars: bars, isVertical: isVertical, hasValues: hasValues, selectedItems: selectedItems, previousGroups: previousGroups };
    }

    /**
     * オブジェクトと境界・中心の座標をまとめる
     * @param {PageItem} item - オブジェクト
     * @param {number[]} bounds - [左, 上, 右, 下]
     * @returns {{item: PageItem, bounds: number[], centerX: number, centerY: number}} まとめた情報
     */
    function makeEntry(item, bounds) {
        return { item: item, bounds: bounds, centerX: (bounds[0] + bounds[2]) / 2, centerY: (bounds[1] + bounds[3]) / 2 };
    }

    /**
     * 図形の位置と大きさを、進む方向（start / end）と直交する方向（crossCenter / crossSize）で表す
     * @param {PageItem} item - 図形
     * @param {number[]} bounds - [左, 上, 右, 下]
     * @param {boolean} isVertical - 上から下へ進むなら true
     * @returns {{item: PageItem, start: number, end: number, crossCenter: number, crossSize: number, value: number, labelItem: TextFrame|null, labelBounds: number[]|null, labelCenterY: number}} 図形の情報
     */
    function makeBar(item, bounds, isVertical) {
        return {
            item: item,
            start: isVertical ? -bounds[1] : bounds[0],
            end: isVertical ? -bounds[3] : bounds[2],
            crossCenter: isVertical ? (bounds[0] + bounds[2]) / 2 : (bounds[1] + bounds[3]) / 2,
            crossSize: isVertical ? bounds[2] - bounds[0] : bounds[1] - bounds[3],
            value: 0, labelItem: null, labelBounds: null, labelCenterY: 0
        };
    }

    /**
     * 選択中のテキストから数値を読む。数値が1つずつ並んでいれば、バーをその位置に合わせられる
     * @param {Document} doc - 対象のドキュメント
     * @returns {{valuesText: string, alignedTexts: Object[], isTextVertical: boolean, pitch: number, sampleText: TextFrame|null, textBounds: number[]|null, layer: Layer}} 数値（1行に1つ。無ければ空文字）・位置を合わせるテキスト（並んでいなければ空）・上下に並んでいるか・その最小の間隔・書式の手本・テキスト全体の境界・作る先のレイヤー
     */
    function readNumberSource(doc) {
        var textFrames = collectSelectionTextFrames(doc.selection, {});
        var entries = [];
        var isOneEach = true;
        for (var i = 0; i < textFrames.length; i++) {
            var valueLines = parseValueLines(textFrames[i].contents);
            if (valueLines.length === 0) continue;
            if (valueLines.length > 1) isOneEach = false;
            var textEntry = makeEntry(textFrames[i], textFrames[i].geometricBounds);
            textEntry.centerY = measureTextCenterY(textFrames[i]);
            textEntry.lines = valueLines;
            entries.push(textEntry);
        }
        var numberSource = { valuesText: "", alignedTexts: [], isTextVertical: false, pitch: 0, sampleText: null, textBounds: null, layer: doc.activeLayer };
        if (entries.length === 0) return numberSource;

        /* 縦に広がっていれば上から、横に広がっていれば左から順に読む / Read top to bottom when spread vertically, else left to right */
        numberSource.isTextVertical = getSpread(entries, "centerY") > getSpread(entries, "centerX");
        var sortedEntries = [];
        for (var j = 0; j < entries.length; j++) {
            entries[j].mainCenter = numberSource.isTextVertical ? -entries[j].centerY : entries[j].centerX;
            insertInOrder(sortedEntries, entries[j], "mainCenter");
        }

        var labelLines = [];
        var sortedFrames = [];
        for (var k = 0; k < sortedEntries.length; k++) {
            sortedFrames.push(sortedEntries[k].item);
            for (var m = 0; m < sortedEntries[k].lines.length; m++) labelLines.push(sortedEntries[k].lines[m].label);
        }
        if (isOneEach && sortedEntries.length > 1) {
            numberSource.alignedTexts = sortedEntries;
            numberSource.pitch = Infinity;
            for (var n = 1; n < sortedEntries.length; n++) {
                numberSource.pitch = Math.min(numberSource.pitch, sortedEntries[n].mainCenter - sortedEntries[n - 1].mainCenter);
            }
        }
        numberSource.valuesText = labelLines.join("\n");
        numberSource.sampleText = sortedFrames[0];
        numberSource.textBounds = getClipAwareUnionBounds(sortedFrames, false);
        numberSource.layer = sortedFrames[0].layer;
        return numberSource;
    }

    /**
     * 並びの広がり（最大と最小の差）を返す
     * @param {Object[]} entries - 数値のテキスト
     * @param {string} positionKey - "centerX" / "centerY"
     * @returns {number} 差（pt）
     */
    function getSpread(entries, positionKey) {
        var minPosition = entries[0][positionKey];
        var maxPosition = minPosition;
        for (var i = 1; i < entries.length; i++) {
            minPosition = Math.min(minPosition, entries[i][positionKey]);
            maxPosition = Math.max(maxPosition, entries[i][positionKey]);
        }
        return maxPosition - minPosition;
    }

    /**
     * 複数行の文字列から、数値のある行だけを読む
     * @param {string} valuesText - 1行に1つの数値
     * @returns {Object[]} 行ごとの label（前後の空白を除いた文字列）と value
     */
    function parseValueLines(valuesText) {
        var textLines = String(valuesText).split(/[\r\n\u0003]/);
        var valueLines = [];
        for (var i = 0; i < textLines.length; i++) {
            var lineValue = parseValueText(textLines[i]);
            if (lineValue > 0) valueLines.push({ label: textLines[i].replace(/^\s+|\s+$/g, ""), value: lineValue });
        }
        return valueLines;
    }

    /**
     * 数値の小さい順を保って配列に入れる（比較関数つきの sort() は順が狂うことがあるため使わない）
     * @param {Object[]} orderedList - 順に並んだ配列
     * @param {Object} newElement - 入れる要素
     * @param {string} orderKey - 順を決めるプロパティ名
     * @returns {void}
     */
    function insertInOrder(orderedList, newElement, orderKey) {
        var insertIndex = orderedList.length;
        while (insertIndex > 0 && orderedList[insertIndex - 1][orderKey] > newElement[orderKey]) insertIndex--;
        orderedList.splice(insertIndex, 0, newElement);
    }

    /**
     * 数値のテキストを、進む方向の位置が近い図形から順に1つずつ割り当てる（value / labelItem / labelBounds / labelCenterY に書き込む）
     * @param {Object[]} bars - 図形
     * @param {Object[]} textEntries - 数値のテキスト（makeEntry() の形に value を足したもの）
     * @param {boolean} isVertical - 上から下へ進むなら true
     * @returns {void}
     */
    function assignBarValues(bars, textEntries, isVertical) {
        var remainingTexts = textEntries.slice(0);
        while (remainingTexts.length > 0) {
            var nearestBar = null;
            var nearestTextIndex = -1;
            var nearestDistance = Infinity;
            for (var i = 0; i < bars.length; i++) {
                if (bars[i].value) continue;
                for (var j = 0; j < remainingTexts.length; j++) {
                    var textPosition = isVertical ? -remainingTexts[j].centerY : remainingTexts[j].centerX;
                    var distance = Math.abs((bars[i].start + bars[i].end) / 2 - textPosition);
                    if (distance >= nearestDistance) continue;
                    nearestDistance = distance;
                    nearestBar = bars[i];
                    nearestTextIndex = j;
                }
            }
            if (!nearestBar) return;
            nearestBar.value = remainingTexts[nearestTextIndex].value;
            nearestBar.labelItem = remainingTexts[nearestTextIndex].item;
            nearestBar.labelBounds = remainingTexts[nearestTextIndex].bounds;
            nearestBar.labelCenterY = remainingTexts[nearestTextIndex].centerY;
            remainingTexts.splice(nearestTextIndex, 1);
        }
    }

    /**
     * テキストから数値を1つ読む（「53,928」「1.2万人」など）。割合（%）と、数値が2つ以上あるテキストは使わない
     * @param {string} textContents - テキストの内容
     * @returns {number} 数値（読めなければ 0）
     */
    function parseValueText(textContents) {
        /* 全角の数字・記号を半角に / Full-width digits and signs to half-width */
        var halfWidthText = String(textContents).replace(/[\uFF05\uFF0C\uFF0E\uFF10-\uFF19]/g, function (fullWidthChar) {
            return String.fromCharCode(fullWidthChar.charCodeAt(0) - 0xFEE0);
        });
        if (halfWidthText.indexOf("%") >= 0) return 0;
        var numberMatches = halfWidthText.match(/\d[\d,]*(\.\d+)?/g);
        if (!numberMatches || numberMatches.length !== 1) return 0;
        var numberText = numberMatches[0];
        var parsedValue = parseFloat(numberText.replace(/,/g, ""));
        var followingText = halfWidthText.substring(halfWidthText.indexOf(numberText) + numberText.length).replace(/^\s+/, "");
        var unitChar = followingText.charAt(0);
        /* K・M は単独のときだけ（「10 Members」は 10）/ K and M count only when they stand alone */
        if (/^[KM][A-Za-z]/.test(followingText)) unitChar = "";
        return VALUE_UNITS.hasOwnProperty(unitChar) ? parsedValue * VALUE_UNITS[unitChar] : parsedValue;
    }

    /**
     * 帯を引けるアキが1か所でもあるかを返す
     * @param {Object[]} bars - 先頭から順の図形
     * @returns {boolean} あれば true
     */
    function hasConnectableGap(bars) {
        for (var i = 0; i < bars.length - 1; i++) {
            if (bars[i + 1].start - bars[i].end > SELECTION_ITEMS_TOLERANCE) return true;
        }
        return false;
    }

    /**
     * 配列に同じオブジェクトが入っているかを返す
     * @param {PageItem[]} items - 配列
     * @param {PageItem} searchedItem - 探すオブジェクト
     * @returns {boolean} 入っていれば true
     */
    function containsItem(items, searchedItem) {
        for (var i = 0; i < items.length; i++) {
            if (items[i] === searchedItem) return true;
        }
        return false;
    }

    // -----------------------------------------
    // 描画 / Drawing
    // -----------------------------------------

    /**
     * 数値からバーとラベルを作り、帯でつなぐ。全体を1つのグループにまとめる
     * @param {Document} doc - 対象のドキュメント
     * @param {Object} numberSource - readNumberSource() の結果
     * @param {Object} settings - 設定（DEFAULT_SETTINGS と同じ形）
     * @returns {{group: GroupItem, hiddenItems: PageItem[]}|null} 作ったグループ（数値が無ければ null）
     */
    function drawFunnelFromNumbers(doc, numberSource, settings) {
        var valueLines = parseValueLines(settings.valuesText);
        if (valueLines.length === 0) return null;
        var isVertical = (settings.direction === "vertical");
        var isAligned = isAlignedToTexts(numberSource, valueLines.length, isVertical);
        var labelSize = settings.labelSizePt;
        /* 数値と割合が並ぶ行・列の文字サイズ（大きいほう）/ Size of the row or column shared by values and percentages (the larger one) */
        var rowSize = Math.max((settings.addLabels && !isAligned) ? labelSize : 0, settings.showRates ? settings.rateSizePt : 0) || labelSize;

        var chartGroup = numberSource.layer.groupItems.add();
        chartGroup.name = CHART_GROUP_NAME;

        /* 先にラベルを作り、幅を測ってからバーの位置を決める / Create the labels first, since their widths decide where the bars go */
        var labelFrames = [];
        var labelColumnWidth = 0;
        for (var i = 0; i < valueLines.length && !isAligned; i++) {
            var labelFrame = createLabelText(chartGroup, valueLines[i].label, labelSize, numberSource.sampleText);
            var labelBounds = labelFrame.geometricBounds;
            labelColumnWidth = Math.max(labelColumnWidth, labelBounds[2] - labelBounds[0]);
            labelFrames.push(labelFrame);
        }

        var chartOrigin = getChartOrigin(doc, numberSource, settings, valueLines.length, { isAligned: isAligned, size: rowSize, columnWidth: labelColumnWidth });
        var largestValue = 0;
        for (var j = 0; j < valueLines.length; j++) largestValue = Math.max(largestValue, valueLines[j].value);

        var barColor = hexToDocumentColor(doc, settings.barColorHex);
        var bars = [];
        var barItems = [];
        for (var k = 0; k < valueLines.length; k++) {
            var barStart = isAligned ? numberSource.alignedTexts[k].mainCenter - settings.barThicknessPt / 2 : chartOrigin.start + (settings.barThicknessPt + settings.barGapPt) * k;
            var barEnd = barStart + settings.barThicknessPt;
            var halfLength = settings.maxLengthPt * getLengthRatio(valueLines[k].value, largestValue, settings.ratioPercent) / 2;
            var barBounds = isVertical ?
                [chartOrigin.crossCenter - halfLength, -barStart, chartOrigin.crossCenter + halfLength, -barEnd] :
                [barStart, chartOrigin.crossCenter + halfLength, barEnd, chartOrigin.crossCenter - halfLength];
            var barItem = chartGroup.pathItems.rectangle(barBounds[1], barBounds[0], barBounds[2] - barBounds[0], barBounds[1] - barBounds[3]);
            barItem.stroked = false;
            barItem.filled = true;
            barItem.fillColor = barColor;
            barItems.unshift(barItem); /* 前面から順に並べる / keep front-to-back order */

            var bar = makeBar(barItem, barBounds, isVertical);
            bar.value = valueLines[k].value;
            if (isAligned) {
                bar.labelItem = numberSource.alignedTexts[k].item;
                bar.labelBounds = numberSource.alignedTexts[k].bounds;
                bar.labelCenterY = numberSource.alignedTexts[k].centerY;
            } else {
                bar.labelItem = labelFrames[k];
                bar.labelCenterY = isVertical ? -(barStart + barEnd) / 2 : chartOrigin.crossCenter + settings.maxLengthPt / 2 + rowSize * 0.9;
                if (isVertical) {
                    /* 最大のバーの左に右揃え / Right-aligned to the left of the longest bar */
                    placeTextAt(labelFrames[k], chartOrigin.crossCenter - settings.maxLengthPt / 2 - rowSize * 0.5, bar.labelCenterY, "right");
                } else {
                    /* 最大のバーの上に中央揃え / Centered above the tallest bar */
                    placeTextAt(labelFrames[k], (barStart + barEnd) / 2, bar.labelCenterY, "center");
                }
                bar.labelBounds = labelFrames[k].geometricBounds;
            }
            bars.push(bar);
        }

        /* 先に作ったラベルのほうが背面にあるので、帯はその背面へ / The labels were created first and sit behind the bars, so the bands go behind them */
        var stackedItems = isAligned ? barItems : barItems.concat([labelFrames[0]]);
        drawFunnel(doc, { bars: bars, isVertical: isVertical, hasValues: true, selectedItems: stackedItems, previousGroups: [] }, settings, true, "keep");
        /* ラベルを付けないときも、割合の位置を決めるのに使ってから消す / Without labels, they are still used to place the rates, then removed */
        for (var m = 0; m < labelFrames.length && !settings.addLabels; m++) labelFrames[m].remove();
        return { group: chartGroup, hiddenItems: [] };
    }

    /**
     * 数値から作る図の位置を決める。テキストがあればその下（位置を合わせるときは下か右）、無ければ画面の中央
     * @param {Document} doc - 対象のドキュメント
     * @param {Object} numberSource - readNumberSource() の結果
     * @param {Object} settings - 設定
     * @param {number} barCount - バーの数
     * @param {{isAligned: boolean, size: number, columnWidth: number}} labelInfo - テキストに位置を合わせるか・数値と割合の文字サイズ・いちばん長いラベルの幅
     * @returns {{start: number, crossCenter: number}} 進む方向の始まりと、直交する方向の中心
     */
    function getChartOrigin(doc, numberSource, settings, barCount, labelInfo) {
        var isVertical = (settings.direction === "vertical");
        var halfLength = settings.maxLengthPt / 2;
        var textBounds = numberSource.textBounds;
        if (!textBounds) {
            var viewCenter = doc.activeView.centerPoint;
            var flowLength = settings.barThicknessPt * barCount + settings.barGapPt * (barCount - 1);
            return isVertical ?
                { start: -viewCenter[1] - flowLength / 2, crossCenter: viewCenter[0] } :
                { start: viewCenter[0] - flowLength / 2, crossCenter: viewCenter[1] };
        }
        if (isVertical) {
            var barsLeft = labelInfo.isAligned ? textBounds[2] : textBounds[0] + (settings.addLabels || settings.showRates ? labelInfo.columnWidth : 0);
            return { start: -textBounds[3] + labelInfo.size, crossCenter: barsLeft + labelInfo.size * 0.5 + halfLength };
        }
        var hasTextRow = !labelInfo.isAligned && (settings.addLabels || settings.showRates);
        return { start: textBounds[0], crossCenter: textBounds[3] - labelInfo.size * (hasTextRow ? 2.7 : 0.8) - halfLength };
    }

    /**
     * 並んだ数値のテキストにバーの位置を合わせるかを返す（入力欄で数を変えた・方向が異なるときは合わせない）
     * @param {Object} numberSource - readNumberSource() の結果
     * @param {number} valueCount - 数値の数
     * @param {boolean} isVertical - 上から下へ進むなら true
     * @returns {boolean} 合わせるなら true
     */
    function isAlignedToTexts(numberSource, valueCount, isVertical) {
        return numberSource.alignedTexts.length > 1 && numberSource.alignedTexts.length === valueCount && numberSource.isTextVertical === isVertical;
    }

    /**
     * ポイント文字を作り、書式を手本のテキストに合わせる
     * @param {GroupItem} parentGroup - 入れるグループ
     * @param {string} textContents - 文字列
     * @param {number} fontSize - 文字サイズ（pt）
     * @param {TextFrame|null} sampleText - 書式の手本
     * @returns {TextFrame} 作ったテキスト
     */
    function createLabelText(parentGroup, textContents, fontSize, sampleText) {
        var labelFrame = parentGroup.textFrames.add();
        labelFrame.contents = textContents;
        var labelAttributes = labelFrame.textRange.characterAttributes;
        labelAttributes.size = fontSize;
        if (sampleText) {
            var sampleAttributes = sampleText.textRange.characters[0].characterAttributes;
            labelAttributes.textFont = sampleAttributes.textFont;
            labelAttributes.fillColor = sampleAttributes.fillColor;
        }
        return labelFrame;
    }

    /**
     * テキストを、左端・中央・右端のどれかと、数字の天地の中央で位置決めする（行揃えも合わせる）
     * @param {TextFrame} textFrame - テキスト
     * @param {number} x - 基準の X 座標
     * @param {number} centerY - 数字の天地の中央を合わせる Y 座標
     * @param {string} alignKey - "left" / "center" / "right"
     * @returns {void}
     */
    function placeTextAt(textFrame, x, centerY, alignKey) {
        var justifications = { left: Justification.LEFT, center: Justification.CENTER, right: Justification.RIGHT };
        textFrame.textRange.paragraphAttributes.justification = justifications[alignKey];
        var textBounds = textFrame.geometricBounds;
        var anchorX = (textBounds[0] + textBounds[2]) / 2;
        if (alignKey === "left") anchorX = textBounds[0];
        if (alignKey === "right") anchorX = textBounds[2];
        textFrame.translate(x - anchorX, centerY - measureTextCenterY(textFrame));
    }

    /**
     * 数字の天地の中央の Y 座標を返す。テキストの境界はフォントのアキを含んで上下が偏るので、
     * ポイント文字はベースライン（anchor）と数字の字形から求める
     * @param {TextFrame} textFrame - テキスト（2行以上・ポイント文字以外は境界の中央を返す）
     * @returns {number} Y 座標
     */
    function measureTextCenterY(textFrame) {
        if (textFrame.kind === TextType.POINTTEXT && !/[\r\n\u0003]/.test(textFrame.contents)) {
            return textFrame.anchor[1] + getDigitCenterRatio(textFrame) * textFrame.textRange.characters[0].characterAttributes.size;
        }
        var textBounds = textFrame.geometricBounds;
        return (textBounds[1] + textBounds[3]) / 2;
    }

    var digitCenterRatios = {}; /* 測った結果（フォント名＋垂直比率 → 文字サイズに対する割合）/ measured ratios by font and vertical scale */

    /**
     * ベースラインから数字の天地の中央までの高さを、文字サイズに対する割合で返す。
     * 複製の内容を「0」にしてアウトライン化して測る（フォントごとに1回だけ）
     * @param {TextFrame} textFrame - ポイント文字
     * @returns {number} 割合
     */
    function getDigitCenterRatio(textFrame) {
        var firstAttributes = textFrame.textRange.characters[0].characterAttributes;
        var ratioKey = firstAttributes.textFont.name + "/" + firstAttributes.verticalScale;
        if (digitCenterRatios.hasOwnProperty(ratioKey)) return digitCenterRatios[ratioKey];

        var measuringGroup = textFrame.layer.groupItems.add();
        var measuringText = textFrame.duplicate(measuringGroup, ElementPlacement.PLACEATEND);
        measuringText.contents = "0";
        var baselineY = measuringText.anchor[1];
        /* createOutline() は複製のテキストを消費する / createOutline() consumes the duplicate */
        var digitBounds = measuringText.createOutline().geometricBounds;
        digitCenterRatios[ratioKey] = ((digitBounds[1] + digitBounds[3]) / 2 - baselineY) / firstAttributes.size;
        try {
            measuringGroup.remove();
        } catch (e) {
            /* アウトライン化の直後はまれに削除できないので、描き直してからもう一度 / Removal rarely fails right after outlining, so redraw and retry */
            app.redraw();
            measuringGroup.remove();
        }
        return digitCenterRatios[ratioKey];
    }

    /**
     * 図形の間に帯と割合（%）を描き、必要なら図形の高さ（上下に並ぶときは幅）を変える。
     * プレビューでは元の図形に触れず、大きさを変えた複製をグループに入れて元を一時的に隠す
     * @param {Document} doc - 対象のドキュメント
     * @param {Object} funnelSource - readFunnelSource() の結果
     * @param {Object} settings - 設定（DEFAULT_SETTINGS と同じ形）
     * @param {boolean} isCommitRun - 確定なら true、プレビューなら false
     * @param {string} [heightMode] - 図形の高さ（省略時は settings.heightMode）
     * @returns {{group: GroupItem, hiddenItems: PageItem[]}} 作ったグループと、隠した元の図形
     */
    function drawFunnel(doc, funnelSource, settings, isCommitRun, heightMode) {
        var bars = funnelSource.bars;
        var crossSizes = getCrossSizes(funnelSource, heightMode || settings.heightMode, settings.ratioPercent);
        var hiddenItems = [];

        /* 前回の帯があれば同じ場所に、無ければ選択の最背面（前面から順なので最後）のすぐ背面に置く
           Reuse the place of the earlier bands, else go right behind the rearmost selected object (the last one) */
        var rearItem = (funnelSource.previousGroups.length > 0) ? funnelSource.previousGroups[0] : funnelSource.selectedItems[funnelSource.selectedItems.length - 1];
        var funnelGroup = rearItem.layer.groupItems.add();
        funnelGroup.name = GROUP_NAME;
        funnelGroup.move(rearItem, ElementPlacement.PLACEAFTER);

        var singleColor = hexToDocumentColor(doc, settings.bandColorHex);
        for (var i = 0; i < bars.length - 1; i++) {
            if (bars[i + 1].start - bars[i].end <= SELECTION_ITEMS_TOLERANCE) continue;
            var bandColor = (settings.colorMode === "previous") ? (getItemFillColor(bars[i].item) || singleColor) : singleColor;
            drawBand(funnelGroup, bars[i], bars[i + 1], crossSizes[i], crossSizes[i + 1], bandColor, settings, funnelSource.isVertical);
        }

        for (var j = 0; j < bars.length; j++) {
            if (Math.abs(crossSizes[j] - bars[j].crossSize) <= SELECTION_ITEMS_TOLERANCE) continue;
            var resizedItem = bars[j].item;
            if (!isCommitRun) {
                /* 隠す前に複製する（複製は非表示も引き継ぐ）/ Duplicate before hiding, since duplicates inherit it */
                resizedItem = bars[j].item.duplicate(funnelGroup, ElementPlacement.PLACEATBEGINNING);
                bars[j].item.hidden = true;
                hiddenItems.push(bars[j].item);
            }
            resizeAcrossFlow(resizedItem, bars[j], crossSizes[j], funnelSource.isVertical);
        }

        if (settings.showRates && funnelSource.hasValues) {
            for (var k = 0; k < bars.length - 1; k++) addRateLabel(funnelGroup, bars[k], bars[k + 1], settings.rateSizePt, funnelSource.isVertical);
        }
        return { group: funnelGroup, hiddenItems: hiddenItems };
    }

    /**
     * 直前の数値に対する割合（%）を、2つの図形の間に置く。数値のテキストと同じ列にそろえ、フォントと色も合わせる
     * @param {GroupItem} funnelGroup - 入れるグループ
     * @param {Object} previousBar - 前の図形
     * @param {Object} nextBar - 次の図形
     * @param {number} rateSize - 文字サイズ（pt）
     * @param {boolean} isVertical - 上から下へ進むなら true
     * @returns {void}
     */
    function addRateLabel(funnelGroup, previousBar, nextBar, rateSize, isVertical) {
        var rateString = (nextBar.value / previousBar.value * 100).toFixed(1) + "%";
        var rateFrame = createLabelText(funnelGroup, rateString, rateSize, previousBar.labelItem);
        var gapCenter = (previousBar.end + nextBar.start) / 2;
        var previousBounds = previousBar.labelBounds;
        var nextBounds = nextBar.labelBounds;
        if (!isVertical) {
            placeTextAt(rateFrame, gapCenter, (previousBar.labelCenterY + nextBar.labelCenterY) / 2, "center");
            return;
        }
        /* 数値が図形の左なら右端、右なら左端、図形の上に重なっていれば中央でそろえる
           Align right edges when the values sit left of the shapes, left edges when right of them, centers when on them */
        var halfSize = previousBar.crossSize / 2;
        var labelCenter = (previousBounds[0] + previousBounds[2]) / 2;
        if (labelCenter < previousBar.crossCenter - halfSize) {
            placeTextAt(rateFrame, (previousBounds[2] + nextBounds[2]) / 2, -gapCenter, "right");
        } else if (labelCenter > previousBar.crossCenter + halfSize) {
            placeTextAt(rateFrame, (previousBounds[0] + nextBounds[0]) / 2, -gapCenter, "left");
        } else {
            placeTextAt(rateFrame, (labelCenter + (nextBounds[0] + nextBounds[2]) / 2) / 2, -gapCenter, "center");
        }
    }

    /**
     * 最大の数値に対する長さの割合を返す。比率が100%なら数値どおり、下げるほど小さい数値も長くなる（50%で平方根）
     * @param {number} value - 数値
     * @param {number} largestValue - 最大の数値
     * @param {number} ratioPercent - 比率（%）
     * @returns {number} 割合（0〜1）
     */
    function getLengthRatio(value, largestValue, ratioPercent) {
        return Math.pow(value / largestValue, ratioPercent / 100);
    }

    /**
     * 各図形の、進む方向に直交する大きさを決める。数値に合わせるなら、最大の数値の図形は今のまま、ほかをそれに合わせる
     * @param {Object} funnelSource - readFunnelSource() の結果
     * @param {string} heightMode - "keep" / "proportional"
     * @param {number} ratioPercent - 比率（%。getLengthRatio() を参照）
     * @returns {number[]} 図形ごとの大きさ（pt）
     */
    function getCrossSizes(funnelSource, heightMode, ratioPercent) {
        var bars = funnelSource.bars;
        var isProportional = (heightMode === "proportional") && funnelSource.hasValues;
        var largestBar = bars[0];
        for (var i = 1; i < bars.length; i++) {
            if (bars[i].value > largestBar.value) largestBar = bars[i];
        }
        var crossSizes = [];
        for (var j = 0; j < bars.length; j++) {
            crossSizes.push(isProportional ? largestBar.crossSize * getLengthRatio(bars[j].value, largestBar.value, ratioPercent) : bars[j].crossSize);
        }
        return crossSizes;
    }

    /**
     * 中央の位置を保って、進む方向に直交する大きさを変える（線幅は変えない）
     * @param {PageItem} pageItem - 対象のオブジェクト
     * @param {Object} bar - 元の図形の情報
     * @param {number} newSize - 変えたあとの大きさ（pt）
     * @param {boolean} isVertical - 上から下へ進むなら true（幅を変える）
     * @returns {void}
     */
    function resizeAcrossFlow(pageItem, bar, newSize, isVertical) {
        var scalePercent = newSize / bar.crossSize * 100;
        pageItem.resize(isVertical ? scalePercent : 100, isVertical ? 100 : scalePercent, true, true, true, true, 100, Transformation.CENTER);
        var crossShift = bar.crossCenter - makeBar(pageItem, getClipAwareBounds(pageItem, false), isVertical).crossCenter;
        if (Math.abs(crossShift) > SELECTION_ITEMS_TOLERANCE) pageItem.translate(isVertical ? crossShift : 0, isVertical ? 0 : crossShift);
    }

    /**
     * 2つの図形の間の帯を1本描く。両端は図形の下へ少し入れて、境目にすき間が見えないようにする
     * @param {GroupItem} funnelGroup - 帯を入れるグループ
     * @param {Object} previousBar - 前の図形
     * @param {Object} nextBar - 次の図形
     * @param {number} previousSize - 前の端の、進む方向に直交する大きさ（pt）
     * @param {number} nextSize - 次の端の大きさ（pt）
     * @param {Color} bandColor - 帯の色
     * @param {Object} settings - 設定（curvePercent / bandOpacity）
     * @param {boolean} isVertical - 上から下へ進むなら true
     * @returns {void}
     */
    function drawBand(funnelGroup, previousBar, nextBar, previousSize, nextSize, bandColor, settings, isVertical) {
        var bandStart = previousBar.end;
        var bandEnd = nextBar.start;
        var tuckedStart = bandStart - Math.min(BAND_TUCK_PT, (previousBar.end - previousBar.start) / 2);
        var tuckedEnd = bandEnd + Math.min(BAND_TUCK_PT, (nextBar.end - nextBar.start) / 2);
        /* 100% で方向線がアキの中央まで届く / At 100% the handles reach the middle of the gap */
        var handleLength = (bandEnd - bandStart) / 2 * settings.curvePercent / 100;

        var bandPath = funnelGroup.pathItems.add();
        /* 片側の辺を進む方向へ、反対側の辺を戻る方向へ / One side along the flow, then the other side back */
        addBandPoint(tuckedStart, previousBar.crossCenter + previousSize / 2, 0, 0);
        addBandPoint(bandStart, previousBar.crossCenter + previousSize / 2, 0, handleLength);
        addBandPoint(bandEnd, nextBar.crossCenter + nextSize / 2, -handleLength, 0);
        addBandPoint(tuckedEnd, nextBar.crossCenter + nextSize / 2, 0, 0);
        addBandPoint(tuckedEnd, nextBar.crossCenter - nextSize / 2, 0, 0);
        addBandPoint(bandEnd, nextBar.crossCenter - nextSize / 2, 0, -handleLength);
        addBandPoint(bandStart, previousBar.crossCenter - previousSize / 2, handleLength, 0);
        addBandPoint(tuckedStart, previousBar.crossCenter - previousSize / 2, 0, 0);
        bandPath.closed = true;
        bandPath.stroked = false;
        bandPath.filled = true;
        bandPath.fillColor = bandColor;
        bandPath.opacity = settings.bandOpacity;

        /**
         * 帯のパスにアンカーポイントを足す（方向線は進む方向に平行）
         * @param {number} mainPosition - 進む方向の座標
         * @param {number} crossPosition - 直交する方向の座標
         * @param {number} incomingLength - 前のポイント側の方向線の長さ（進む方向が正）
         * @param {number} outgoingLength - 次のポイント側の方向線の長さ（進む方向が正）
         * @returns {void}
         */
        function addBandPoint(mainPosition, crossPosition, incomingLength, outgoingLength) {
            var pathPoint = bandPath.pathPoints.add();
            pathPoint.anchor = toPagePoint(mainPosition, crossPosition, isVertical);
            pathPoint.leftDirection = toPagePoint(mainPosition + incomingLength, crossPosition, isVertical);
            pathPoint.rightDirection = toPagePoint(mainPosition + outgoingLength, crossPosition, isVertical);
            pathPoint.pointType = PointType.CORNER;
        }
    }

    /**
     * 進む方向・直交する方向の座標を [X, Y] にする
     * @param {number} mainPosition - 進む方向の座標
     * @param {number} crossPosition - 直交する方向の座標
     * @param {boolean} isVertical - 上から下へ進むなら true
     * @returns {number[]} [X, Y]
     */
    function toPagePoint(mainPosition, crossPosition, isVertical) {
        return isVertical ? [crossPosition, -mainPosition] : [mainPosition, crossPosition];
    }

    // -----------------------------------------
    // 色 / Color
    // -----------------------------------------

    /**
     * 図形の塗りの色を返す（複合パスは先頭のパスの塗り）
     * @param {PageItem} pageItem - 図形
     * @returns {Color|null} 塗りの色（塗りが無い・読めない種類なら null）
     */
    function getItemFillColor(pageItem) {
        var filledPath = pageItem;
        if (pageItem.typename === "CompoundPathItem" && pageItem.pathItems.length > 0) filledPath = pageItem.pathItems[0];
        if (filledPath.typename !== "PathItem" || !filledPath.filled) return null;
        return filledPath.fillColor;
    }

    /**
     * #RRGGBB をドキュメントのカラーモードの色にする。グレー（R=G=B）は K だけのグレー、
     * CMYK ドキュメントのそれ以外の色はカラー設定で変換する
     * @param {Document} doc - 対象のドキュメント
     * @param {string} hexText - #RRGGBB
     * @returns {RGBColor|CMYKColor} 色（形式が違えば黒）
     */
    function hexToDocumentColor(doc, hexText) {
        var rgbValues = parseHexColor(hexText) || [0, 0, 0];
        if (rgbValues[0] === rgbValues[1] && rgbValues[1] === rgbValues[2]) return makeGray(doc, Math.round((1 - rgbValues[0] / 255) * 100));
        if (doc.documentColorSpace !== DocumentColorSpace.CMYK) {
            var rgbColor = new RGBColor();
            rgbColor.red = rgbValues[0];
            rgbColor.green = rgbValues[1];
            rgbColor.blue = rgbValues[2];
            return rgbColor;
        }
        var cmykValues = app.convertSampleColor(ImageColorSpace.RGB, rgbValues, ImageColorSpace.CMYK, ColorConvertPurpose.defaultpurpose);
        var cmykColor = new CMYKColor();
        cmykColor.cyan = cmykValues[0];
        cmykColor.magenta = cmykValues[1];
        cmykColor.yellow = cmykValues[2];
        cmykColor.black = cmykValues[3];
        return cmykColor;
    }

    /**
     * #RRGGBB（# は省略可）を [R, G, B] にする
     * @param {string} hexText - HEX
     * @returns {number[]|null} 0〜255 の配列。形式が違えば null
     */
    function parseHexColor(hexText) {
        var hexMatch = String(hexText || "").replace(/^\s+|\s+$/g, "").match(/^#?([0-9a-fA-F]{2})([0-9a-fA-F]{2})([0-9a-fA-F]{2})$/);
        if (!hexMatch) return null;
        return [parseInt(hexMatch[1], 16), parseInt(hexMatch[2], 16), parseInt(hexMatch[3], 16)];
    }

    /**
     * カラーピッカーが返した色を #RRGGBB にする（CMYK・グレーは RGB に変換）
     * @param {Color} pickedColor - 色
     * @returns {string|null} HEX。変換できない種類なら null
     */
    function colorToHex(pickedColor) {
        var rgbValues;
        if (pickedColor.typename === "RGBColor") {
            rgbValues = [pickedColor.red, pickedColor.green, pickedColor.blue];
        } else if (pickedColor.typename === "CMYKColor") {
            rgbValues = app.convertSampleColor(ImageColorSpace.CMYK,
                [pickedColor.cyan, pickedColor.magenta, pickedColor.yellow, pickedColor.black],
                ImageColorSpace.RGB, ColorConvertPurpose.defaultpurpose);
        } else if (pickedColor.typename === "GrayColor") {
            rgbValues = app.convertSampleColor(ImageColorSpace.GrayScale, [pickedColor.gray],
                ImageColorSpace.RGB, ColorConvertPurpose.defaultpurpose);
        } else {
            return null;
        }
        var hexText = "#";
        for (var i = 0; i < 3; i++) {
            var channelHex = Math.round(rgbValues[i]).toString(16);
            hexText += (channelHex.length === 1 ? "0" : "") + channelHex;
        }
        return hexText.toUpperCase();
    }

    /**
     * ドキュメントのカラーモードに合わせたグレーを返す
     * @param {Document} doc - 対象のドキュメント
     * @param {number} tint - K の濃度（0〜100）
     * @returns {CMYKColor|RGBColor} 色
     */
    function makeGray(doc, tint) {
        if (doc.documentColorSpace === DocumentColorSpace.CMYK) {
            var cmykColor = new CMYKColor();
            cmykColor.cyan = 0;
            cmykColor.magenta = 0;
            cmykColor.yellow = 0;
            cmykColor.black = tint;
            return cmykColor;
        }
        var level = Math.round(255 * (1 - tint / 100));
        var rgbColor = new RGBColor();
        rgbColor.red = level;
        rgbColor.green = level;
        rgbColor.blue = level;
        return rgbColor;
    }

    // =========================================
    // ダイアログボックス / Dialog
    // =========================================

    /**
     * 設定のダイアログボックスを表示し、プレビューしながらファネル図を作る
     * @param {Document} doc - 対象のドキュメント
     * @param {Object} funnelSource - readFunnelSource() の結果
     * @param {Object|null} numberSource - 数値からバーを作るなら readNumberSource() の結果、図形をつなぐなら null
     * @param {Object} initialSettings - 設定の初期値（DEFAULT_SETTINGS と同じ形）
     * @returns {Object|null} 決定した設定（キャンセル時は null）
     */
    function showFunnelDialog(doc, funnelSource, numberSource, initialSettings) {
        var previewResult = null;
        var lengthUnit = getUnitInfo();
        var textUnit = getUnitInfo("text/units");

        var funnelDialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(funnelDialog);

        var ratioInput = null; /* 数値から作るときは［バー］、図形をつなぐときは［図形の高さ］のパネルに置く / lives in the Bars panel or the Shape Heights panel */
        var barControls = numberSource ? addBarPanel() : null;

        /* 帯 / Bands */
        var bandPanel = funnelDialog.add("panel", undefined, getLabel("panel.band"));
        setupPanel(bandPanel, 8);
        var curveInput = addPercentField(bandPanel, "curve", initialSettings.curvePercent);
        curveInput.helpTip = curveInput.fieldLabel.helpTip = getLabel("tooltip.curve");

        /* ラジオボタンは同じグループに入れて排他にする / Keep the radios in one group so they are exclusive */
        var colorModeRow = bandPanel.add("group");
        setupRow(colorModeRow);
        var rbSingleColor = colorModeRow.add("radiobutton", undefined, getLabel("radio.single"));
        var rbPreviousColor = colorModeRow.add("radiobutton", undefined, getLabel("radio.previous"));
        rbPreviousColor.helpTip = getLabel("tooltip.previousColor");

        var bandSwatch = addColorSwatch(bandPanel, "bandColor", initialSettings.bandColorHex);

        var opacityInput = addPercentField(bandPanel, "bandOpacity", initialSettings.bandOpacity);
        var chkShowRates = bandPanel.add("checkbox", undefined, getLabel("checkbox.showRates"));
        chkShowRates.helpTip = getLabel("tooltip.showRates");
        /* 割合は数値が無いと出せない / Rates need the values */
        chkShowRates.enabled = !!numberSource || funnelSource.hasValues;
        chkShowRates.value = chkShowRates.enabled && initialSettings.showRates;

        var sizeControls = (numberSource || funnelSource.hasValues) ? addTextSizePanel() : null;

        /* 図形の高さ（数値から作るバーは常に比例なので出さない）/ Shape heights (bars made from numbers are always proportional) */
        var rbKeepHeight = null;
        var rbProportional = null;
        if (!numberSource) {
            var heightPanel = funnelDialog.add("panel", undefined, getLabel(funnelSource.isVertical ? "panel.width" : "panel.height"));
            setupPanel(heightPanel, 6);
            rbKeepHeight = heightPanel.add("radiobutton", undefined, getLabel("radio.keep"));
            rbProportional = heightPanel.add("radiobutton", undefined, getLabel("radio.proportional"));
            rbProportional.helpTip = getLabel("tooltip.proportional");
            rbProportional.enabled = funnelSource.hasValues;
            if (funnelSource.hasValues) ratioInput = addRatioField(heightPanel);
            if (!funnelSource.hasValues) {
                var noValuesNote = heightPanel.add("statictext", undefined, getLabel("note.noValues"));
                noValuesNote.enabled = false;
            }
        }

        var buttonRow = addButtonRow(funnelDialog);
        var btnReset = buttonRow.leftGroup.add("button", undefined, getLabel("button.reset"));
        btnReset.helpTip = getLabel("tooltip.reset");
        buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });

        /**
         * 数値からバーを作るときのパネルを追加する
         * @returns {Object} パネルの部品（valuesField / rbVertical / rbHorizontal / maxLengthInput / thicknessInput / gapInput / swatch / chkAddLabels）
         */
        function addBarPanel() {
            var barPanel = funnelDialog.add("panel", undefined, getLabel("panel.bar"));
            setupPanel(barPanel, 8);
            barPanel.add("statictext", undefined, labelText("note.valuesFormat"));
            var valuesField = barPanel.add("edittext", undefined, numberSource.valuesText || initialSettings.valuesText, { multiline: true, scrolling: true, wantReturn: true });
            valuesField.preferredSize = VALUES_FIELD_SIZE;
            valuesField.helpTip = getLabel("tooltip.valuesText");
            valuesField.onChange = function () { updatePreview(); };

            /* 並んだ数値を選択しているときは、その並びの方向で始める / Start in the direction of the laid-out numbers, if any */
            var isInitialVertical = (numberSource.alignedTexts.length > 0) ? numberSource.isTextVertical : initialSettings.direction === "vertical";
            var directionRow = barPanel.add("group");
            setupRow(directionRow);
            var rbHorizontal = directionRow.add("radiobutton", undefined, getLabel("radio.horizontal"));
            var rbVertical = directionRow.add("radiobutton", undefined, getLabel("radio.vertical"));
            rbVertical.value = isInitialVertical;
            rbHorizontal.value = !isInitialVertical;
            rbHorizontal.onClick = rbVertical.onClick = function () {
                /* 並んだ数値に合わせるかが変わるので、太さを決め直す / Alignment to laid-out numbers may change, so reset the thickness */
                if (numberSource.alignedTexts.length > 0) setFieldText(thicknessInput, formatLength(getInitialThickness(initialSettings, rbVertical.value), lengthUnit));
                updatePreview();
            };

            var maxLengthInput = addLengthField(barPanel, "maxLength", initialSettings.maxLengthPt, 1);
            maxLengthInput.helpTip = maxLengthInput.fieldLabel.helpTip = getLabel("tooltip.maxLength");
            ratioInput = addRatioField(barPanel);
            var thicknessInput = addLengthField(barPanel, "barThickness", getInitialThickness(initialSettings, isInitialVertical), 0.1);
            thicknessInput.helpTip = thicknessInput.fieldLabel.helpTip = getLabel("tooltip.barThickness");
            var gapInput = addLengthField(barPanel, "barGap", initialSettings.barGapPt, 0.1);
            var barSwatch = addColorSwatch(barPanel, "barColor", initialSettings.barColorHex);
            var chkAddLabels = barPanel.add("checkbox", undefined, getLabel("checkbox.addLabels"));
            chkAddLabels.value = initialSettings.addLabels;
            chkAddLabels.onClick = function () { updatePreview(); };
            return { valuesField: valuesField, rbHorizontal: rbHorizontal, rbVertical: rbVertical, maxLengthInput: maxLengthInput, thicknessInput: thicknessInput, gapInput: gapInput, swatch: barSwatch, chkAddLabels: chkAddLabels };
        }

        /**
         * バーの太さの初期値を返す（並んだ数値に合わせるときは、その間隔から決める）
         * @param {Object} settings - 設定
         * @param {boolean} isVertical - 上から下へ進むなら true
         * @returns {number} 太さ（pt）
         */
        function getInitialThickness(settings, isVertical) {
            var isAligned = isAlignedToTexts(numberSource, numberSource.alignedTexts.length, isVertical);
            return isAligned ? numberSource.pitch * ALIGNED_THICKNESS_RATIO : settings.barThicknessPt;
        }

        /**
         * 文字サイズのパネル（数値・割合）を追加する。数値のサイズを変えると、割合も同じ比率で変わる
         * @returns {{labelSizeInput: EditText, rateSizeInput: EditText, getRateRatio: Function, reset: Function}} パネルの操作
         */
        function addTextSizePanel() {
            var initialLabelSize = getInitialLabelSize(initialSettings);
            var rateRatio = initialSettings.rateSizeRatio;
            var sizePanel = funnelDialog.add("panel", undefined, getLabel("panel.textSize"));
            setupPanel(sizePanel, 8);
            var labelSizeInput = addLengthField(sizePanel, "labelSize", initialLabelSize, 0.1, textUnit, function () {
                setFieldText(rateSizeInput, formatLength(readPt(labelSizeInput, textUnit) * rateRatio, textUnit));
            });
            var rateSizeInput = addLengthField(sizePanel, "rateSize", initialLabelSize * rateRatio, 0.1, textUnit, function () {
                rateRatio = readPt(rateSizeInput, textUnit) / readPt(labelSizeInput, textUnit);
            });

            /**
             * 初期値に戻す
             * @returns {void}
             */
            function reset() {
                rateRatio = DEFAULT_SETTINGS.rateSizeRatio;
                var defaultLabelSize = getInitialLabelSize(DEFAULT_SETTINGS);
                setFieldText(labelSizeInput, formatLength(defaultLabelSize, textUnit));
                setFieldText(rateSizeInput, formatLength(defaultLabelSize * rateRatio, textUnit));
            }

            return { labelSizeInput: labelSizeInput, rateSizeInput: rateSizeInput, getRateRatio: function () { return rateRatio; }, reset: reset };
        }

        /**
         * 数値の文字サイズの初期値を返す（選択した数値のテキストがあれば、そのサイズ）
         * @param {Object} settings - 設定
         * @returns {number} 文字サイズ（pt）
         */
        function getInitialLabelSize(settings) {
            var sampleText = numberSource ? numberSource.sampleText : funnelSource.bars[0].labelItem;
            return sampleText ? sampleText.textRange.characters[0].characterAttributes.size : settings.labelSizePt;
        }

        /**
         * 使わない文字サイズの欄を無効にする。選択したテキストがそのまま数値になるときは、数値のサイズは変えない
         * @param {Object} settings - 今の設定
         * @param {boolean} hasNewLabels - 数値のラベルを新しく作るなら true
         * @returns {void}
         */
        function updateTextSizeFields(settings, hasNewLabels) {
            if (!sizeControls) return;
            setSteppedFieldEnabled(sizeControls.labelSizeInput, hasNewLabels);
            setSteppedFieldEnabled(sizeControls.rateSizeInput, settings.showRates);
        }

        /**
         * 長さの数値欄を追加する
         * @param {Panel} parent - 追加先
         * @param {string} labelKey - LABELS.fieldLabel のキー
         * @param {number} valuePt - 初期値（pt）
         * @param {number} minValue - 下限（欄の単位）
         * @param {{label: string, pointsPerUnit: number}} [fieldUnit] - 欄の単位（省略時は定規の単位）
         * @param {Function} [beforePreview] - 値が変わったとき、プレビューの前に呼ぶ関数
         * @returns {EditText} 入力欄
         */
        function addLengthField(parent, labelKey, valuePt, minValue, fieldUnit, beforePreview) {
            var unitInfo = fieldUnit || lengthUnit;
            return addPreviewField(parent, labelKey, {
                text: formatLength(valuePt, unitInfo), min: minValue, unit: " " + unitInfo.label
            }, beforePreview);
        }

        /**
         * 比率の数値欄を追加する
         * @param {Panel} parent - 追加先
         * @returns {EditText} 入力欄
         */
        function addRatioField(parent) {
            var newRatioInput = addPreviewField(parent, "ratio", { text: initialSettings.ratioPercent + "%", min: MIN_RATIO_PERCENT, max: 100, unit: "%" });
            newRatioInput.helpTip = newRatioInput.fieldLabel.helpTip = getLabel("tooltip.ratio");
            return newRatioInput;
        }

        /**
         * ％の数値欄（0〜100）を追加する
         * @param {Panel} parent - 追加先
         * @param {string} labelKey - LABELS.fieldLabel のキー
         * @param {number} percentValue - 初期値
         * @returns {EditText} 入力欄
         */
        function addPercentField(parent, labelKey, percentValue) {
            return addPreviewField(parent, labelKey, { text: percentValue + "%", min: 0, max: 100, unit: "%" });
        }

        /**
         * 値を変えるとプレビューを描き直す数値欄を追加する
         * @param {Panel} parent - 追加先
         * @param {string} labelKey - LABELS.fieldLabel のキー
         * @param {Object} fieldOptions - addSteppedField() の設定（text / min / max / unit）
         * @param {Function} [beforePreview] - 値が変わったとき、プレビューの前に呼ぶ関数
         * @returns {EditText} 入力欄
         */
        function addPreviewField(parent, labelKey, fieldOptions, beforePreview) {
            fieldOptions.label = labelText("fieldLabel." + labelKey);
            fieldOptions.labelWidth = LABEL_WIDTH;
            fieldOptions.characters = FIELD_CHARS;
            fieldOptions.step = 1;
            fieldOptions.onStep = function () {
                if (beforePreview) beforePreview();
                updatePreview();
            };
            var numberInput = addSteppedField(parent, fieldOptions);
            /* 部品の onChange（値の正規化）のあとでプレビューする / Preview after the part's onChange normalizes the value */
            var normalizeOnChange = numberInput.onChange;
            numberInput.onChange = function () {
                normalizeOnChange();
                if (beforePreview) beforePreview();
                updatePreview();
            };
            return numberInput;
        }

        /**
         * 項目名と色見本の行を追加する（クリックで標準のカラーピッカー）
         * @param {Panel} parent - 追加先
         * @param {string} labelKey - LABELS.fieldLabel のキー
         * @param {string} initialHex - 色の初期値（#RRGGBB）
         * @returns {{getHex: Function, setHex: Function, setEnabled: Function}} 色見本の操作
         */
        function addColorSwatch(parent, labelKey, initialHex) {
            var swatchHex = initialHex;
            var swatchRow = parent.add("group");
            setupRow(swatchRow, "left", STEPPER_FIELD_SPACING);
            var swatchLabel = swatchRow.add("statictext", undefined, labelText("fieldLabel." + labelKey));
            swatchLabel.preferredSize.width = LABEL_WIDTH;
            swatchLabel.justify = "right";
            var colorSwatch = swatchRow.add("group");
            colorSwatch.preferredSize = COLOR_SWATCH_SIZE;
            colorSwatch.helpTip = swatchLabel.helpTip = getLabel("tooltip.bandColor");
            colorSwatch.onDraw = function () {
                var swatchGraphics = colorSwatch.graphics;
                var swatchRgb = parseHexColor(swatchHex) || [0, 0, 0];
                var alpha = colorSwatch.enabled ? 1 : 0.3;
                /* rectPath の前に newPath() しないとパスが累積する / Call newPath() before rectPath or paths accumulate */
                swatchGraphics.newPath();
                swatchGraphics.rectPath(0, 0, COLOR_SWATCH_SIZE[0], COLOR_SWATCH_SIZE[1]);
                swatchGraphics.fillPath(swatchGraphics.newBrush(swatchGraphics.BrushType.SOLID_COLOR, [swatchRgb[0] / 255, swatchRgb[1] / 255, swatchRgb[2] / 255, alpha]));
                swatchGraphics.newPath();
                swatchGraphics.rectPath(0.5, 0.5, COLOR_SWATCH_SIZE[0] - 1, COLOR_SWATCH_SIZE[1] - 1);
                swatchGraphics.strokePath(swatchGraphics.newPen(swatchGraphics.PenType.SOLID_COLOR, [0.5, 0.5, 0.5, alpha], 1));
            };
            colorSwatch.addEventListener("click", function () {
                if (!colorSwatch.enabled) return;
                /* 選んだ色は戻り値で返る。キャンセルは渡した色がそのまま返る / The pick is returned; cancel returns the color passed in */
                var currentColor = hexToDocumentColor(doc, swatchHex);
                var pickedHex = colorToHex(app.showColorPicker(currentColor));
                if (!pickedHex || pickedHex === colorToHex(currentColor)) return;
                setHex(pickedHex);
                updatePreview();
            });

            /**
             * 色見本を描き直す（group に notify は無いので hide → show）
             * @returns {void}
             */
            function redrawSwatch() {
                colorSwatch.hide();
                colorSwatch.show();
            }

            /**
             * 色を変える
             * @param {string} hexText - #RRGGBB
             * @returns {void}
             */
            function setHex(hexText) {
                swatchHex = hexText;
                redrawSwatch();
            }

            /**
             * 有効・無効を切り替える（無効なら薄く描く）
             * @param {boolean} isEnabled - 有効にするなら true
             * @returns {void}
             */
            function setEnabled(isEnabled) {
                swatchLabel.enabled = colorSwatch.enabled = isEnabled;
                redrawSwatch();
            }

            return { getHex: function () { return swatchHex; }, setHex: setHex, setEnabled: setEnabled };
        }

        /**
         * 設定を画面に反映する（％の欄を除く）
         * @param {Object} settings - 設定
         * @returns {void}
         */
        function applyChoices(settings) {
            rbPreviousColor.value = (settings.colorMode === "previous");
            rbSingleColor.value = !rbPreviousColor.value;
            bandSwatch.setHex(settings.bandColorHex);
            bandSwatch.setEnabled(rbSingleColor.value);
            if (!rbProportional) return;
            rbProportional.value = (settings.heightMode === "proportional") && funnelSource.hasValues;
            rbKeepHeight.value = !rbProportional.value;
        }

        /**
         * ダイアログボックスの今の設定を返す
         * @returns {Object} 設定（DEFAULT_SETTINGS と同じ形）
         */
        function collectSettings() {
            /* 画面に無い項目は前回の値のまま / Items not shown keep their saved values */
            return {
                valuesText: barControls ? barControls.valuesField.text : initialSettings.valuesText,
                direction: barControls ? (barControls.rbVertical.value ? "vertical" : "horizontal") : initialSettings.direction,
                maxLengthPt: barControls ? readPt(barControls.maxLengthInput, lengthUnit) : initialSettings.maxLengthPt,
                barThicknessPt: barControls ? readPt(barControls.thicknessInput, lengthUnit) : initialSettings.barThicknessPt,
                barGapPt: barControls ? readPt(barControls.gapInput, lengthUnit) : initialSettings.barGapPt,
                barColorHex: barControls ? barControls.swatch.getHex() : initialSettings.barColorHex,
                addLabels: barControls ? barControls.chkAddLabels.value : initialSettings.addLabels,
                ratioPercent: ratioInput ? parseFloat(ratioInput.text) : initialSettings.ratioPercent,
                labelSizePt: sizeControls ? readPt(sizeControls.labelSizeInput, textUnit) : initialSettings.labelSizePt,
                rateSizePt: sizeControls ? readPt(sizeControls.rateSizeInput, textUnit) : 0, /* 初期値に無いので、次回は読み込まれない / not in the defaults, so it is not loaded next time */
                rateSizeRatio: sizeControls ? sizeControls.getRateRatio() : initialSettings.rateSizeRatio,
                curvePercent: parseFloat(curveInput.text),
                colorMode: rbPreviousColor.value ? "previous" : "single",
                bandColorHex: bandSwatch.getHex(),
                bandOpacity: parseFloat(opacityInput.text),
                showRates: chkShowRates.value,
                heightMode: rbProportional ? (rbProportional.value ? "proportional" : "keep") : initialSettings.heightMode
            };
        }

        /**
         * プレビューを消し、隠した図形を戻す
         * @returns {void}
         */
        function removePreview() {
            if (!previewResult) return;
            previewResult.group.remove();
            setItemsHidden(previewResult.hiddenItems, false);
            previewResult = null;
        }

        /**
         * プレビューを描き直す
         * @returns {void}
         */
        function updatePreview() {
            removePreview();
            var previewSettings = collectSettings();
            if (numberSource) {
                /* 並んだ数値に合わせるときは、間隔とラベルは使わない / Gap and labels are unused when fitting laid-out numbers */
                var isFreeLayout = !isAlignedToTexts(numberSource, parseValueLines(previewSettings.valuesText).length, previewSettings.direction === "vertical");
                setSteppedFieldEnabled(barControls.gapInput, isFreeLayout);
                barControls.chkAddLabels.enabled = isFreeLayout;
                updateTextSizeFields(previewSettings, isFreeLayout && previewSettings.addLabels);
                previewResult = drawFunnelFromNumbers(doc, numberSource, previewSettings);
            } else {
                updateTextSizeFields(previewSettings, false);
                if (ratioInput) setSteppedFieldEnabled(ratioInput, previewSettings.heightMode === "proportional");
                previewResult = drawFunnel(doc, funnelSource, previewSettings, false);
            }
            app.redraw();
        }

        applyChoices(initialSettings);
        chkShowRates.onClick = updatePreview;
        rbSingleColor.onClick = rbPreviousColor.onClick = function () {
            bandSwatch.setEnabled(rbSingleColor.value);
            updatePreview();
        };
        if (rbProportional) rbKeepHeight.onClick = rbProportional.onClick = updatePreview;
        btnReset.onClick = function () {
            if (barControls) {
                /* 数値と方向は残す / The numbers and the direction are kept */
                setFieldText(barControls.maxLengthInput, formatLength(DEFAULT_SETTINGS.maxLengthPt, lengthUnit));
                setFieldText(barControls.thicknessInput, formatLength(getInitialThickness(DEFAULT_SETTINGS, barControls.rbVertical.value), lengthUnit));
                setFieldText(barControls.gapInput, formatLength(DEFAULT_SETTINGS.barGapPt, lengthUnit));
                barControls.swatch.setHex(DEFAULT_SETTINGS.barColorHex);
                barControls.chkAddLabels.value = DEFAULT_SETTINGS.addLabels;
            }
            setFieldText(curveInput, DEFAULT_SETTINGS.curvePercent + "%");
            setFieldText(opacityInput, DEFAULT_SETTINGS.bandOpacity + "%");
            chkShowRates.value = chkShowRates.enabled && DEFAULT_SETTINGS.showRates;
            if (sizeControls) sizeControls.reset();
            if (ratioInput) setFieldText(ratioInput, DEFAULT_SETTINGS.ratioPercent + "%");
            applyChoices(DEFAULT_SETTINGS);
            updatePreview();
        };
        /* 入力を確かめてから閉じる / Check the input before closing */
        btnOK.onClick = function () {
            if (numberSource && parseValueLines(barControls.valuesField.text).length < 2) {
                alert(getLabel("alert.needValues"));
                return;
            }
            funnelDialog.close(1);
        };
        funnelDialog.onShow = updatePreview;

        /* 前回の帯は作り直すので、開いている間は隠す / Hide earlier bands while the dialog is open, since they are redrawn */
        setItemsHidden(funnelSource.previousGroups, true);

        alignRightOnlyButtonRow(buttonRow);
        addVersionFooter(funnelDialog);
        prepareDialogWindow(funnelDialog, SCRIPT_NAME);
        var dialogResult = funnelDialog.show();
        removePreview();
        if (dialogResult !== 1) {
            setItemsHidden(funnelSource.previousGroups, false);
            /* 隠すと選択が外れるので戻す（数値から作るときは何も隠していない）/ Hiding deselects items, so restore the selection (nothing is hidden when drawing from numbers) */
            if (!numberSource) doc.selection = funnelSource.selectedItems.concat(funnelSource.previousGroups);
            app.redraw();
            return null;
        }

        /* 確定はプレビューと別に描き直す / Draw the final chart separately from the preview */
        var finalSettings = collectSettings();
        if (numberSource) {
            doc.selection = [drawFunnelFromNumbers(doc, numberSource, finalSettings).group];
            return finalSettings;
        }
        var funnelGroup = drawFunnel(doc, funnelSource, finalSettings, true).group;
        for (var i = 0; i < funnelSource.previousGroups.length; i++) funnelSource.previousGroups[i].remove();
        /* 続けて実行すると作り直せるように、図形と帯を選択しておく / Select shapes and bands so running again redraws them */
        doc.selection = containsItem(funnelSource.selectedItems, funnelGroup.parent) ? funnelSource.selectedItems : funnelSource.selectedItems.concat([funnelGroup]);
        return finalSettings;
    }

    /**
     * オブジェクトの表示・非表示をまとめて切り替える
     * @param {PageItem[]} items - 対象のオブジェクト
     * @param {boolean} isHidden - 隠すなら true
     * @returns {void}
     */
    function setItemsHidden(items, isHidden) {
        for (var i = 0; i < items.length; i++) items[i].hidden = isHidden;
    }

    /**
     * pt の値を欄の単位の表示（「20 mm」の形、小数2桁まで）にする
     * @param {number} valuePt - 値（pt）
     * @param {{label: string, pointsPerUnit: number}} unitInfo - 欄の単位
     * @returns {string} 表示の文字列
     */
    function formatLength(valuePt, unitInfo) {
        return (Math.round(ptToUnit(valuePt, unitInfo) * 100) / 100) + " " + unitInfo.label;
    }

    /**
     * 入力欄の値を pt で返す
     * @param {EditText} lengthInput - 入力欄
     * @param {{pointsPerUnit: number}} unitInfo - 欄の単位
     * @returns {number} pt の値
     */
    function readPt(lengthInput, unitInfo) {
        return unitToPt(parseFloat(lengthInput.text), unitInfo);
    }

    /**
     * 数値欄に値を書き込む（部品が戻す先の値もそろえる）
     * @param {EditText} numberInput - 入力欄
     * @param {string} fieldText - 書き込む文字列
     * @returns {void}
     */
    function setFieldText(numberInput, fieldText) {
        numberInput.text = fieldText;
        numberInput.lastValidText = fieldText;
    }

    main();

})();
