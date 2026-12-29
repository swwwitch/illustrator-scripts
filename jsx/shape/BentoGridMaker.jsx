#target illustrator
#targetengine "BentoGridMakerEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.BentoGridMaker
Meta-Default-language=ja
Name=行×列に分割し、セルを結合してBento Gridを作成
Name[en]=Make a bento grid by splitting into cells and merging them
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.4.1
Release-Date=2026-12-28
Tags=shape,シェイプ
X-com.swwwitch-Script-Name=BentoGridMaker
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/BentoGridMaker.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/BentoGridMaker.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n9508b2d67748
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/shape/BentoGridMaker.jsx
Description-BEGIN
[ja]
選択しているオブジェクト（選択していないときは現在のアートボード）の範囲を行×列のセルに分割し、ダイアログボックスの模式図でセルをドラッグして結合します。アートボード上のプレビューを見ながら、大小のセルを組み合わせたBento Gridを作れます。
[en]
Splits the area of the selected objects (or the active artboard when nothing is selected) into rows and columns of cells, then merges cells as you drag across them in a schematic. Build a bento grid of large and small cells while watching the preview on the artboard.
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
    "Version": "1.4.1",
    "Name": "行×列に分割し、セルを結合してBento Gridを作成",
    "X-com.swwwitch-Script-Name": "BentoGridMaker",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/BentoGridMaker.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/BentoGridMaker.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n9508b2d67748",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/shape/BentoGridMaker.jsx"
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
    var DEFAULT_ROWS = 3;              /* 行数の初期値 / initial number of rows */
    var DEFAULT_COLUMNS = 4;           /* 列数の初期値 / initial number of columns */
    var MAX_DIVISIONS = 12;            /* 行数・列数の上限 / upper limit for rows and columns */
    var DEFAULT_GAP_RATIO = 0.03;      /* 間隔・角丸の初期値（短辺に対する比率） / initial gap and corner radius, relative to the shorter side */
    var DEFAULT_LINK_COUNTS = false;   /* 行数・列数の連動の初期値 / initial state of the row and column count link */
    var DEFAULT_LINK_GUTTERS = true;   /* 行間・列間の連動の初期値 / initial state of the gap link */
    var DEFAULT_LINK_MARGINS = true;   /* 上下左右のマージンの連動の初期値 / initial state of the margin link */
    var DEFAULT_ROUND_CORNERS = true;  /* ［角丸］の初期値 / initial state of Corners */
    var DEFAULT_ADD_GUIDES = false;    /* ［ガイドを追加］の初期値 / initial state of Add Guides */
    var DEFAULT_GUIDE_EXTENSION = 0;   /* ガイドの伸張の初期値（定規の単位） / initial guide extension (ruler units) */
    var DEFAULT_PREVIEW = true;        /* ［プレビュー］の初期値 / initial state of Preview */
    var FALLBACK_FILL_GRAY = 20;       /* 塗りも線も引き継げないときの塗り（K%） / fill (K%) when there is no paint to inherit */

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

    var CANVAS_SIZE = [320, 270];                /* 模式図の大きさ（px） / schematic size */
    var CANVAS_PADDING = 8;                      /* 模式図の内側の余白（px） / padding inside the schematic */
    var CLICK_TOLERANCE = 3;                     /* クリックとみなす移動量（px） / movement still treated as a click */
    var GRID_INPUT_CHARS = 4;                    /* 行・列の入力欄の文字数 / characters for the row and column fields */
    var LENGTH_INPUT_CHARS = 7;                  /* 長さの入力欄の文字数 / characters for the length fields */
    var GUIDE_LABEL_WIDTH = { ja: 90, en: 72 };  /* ［ガイドの伸張］の項目名の幅（言語別） / label width for the guide extension */
    var SIZE_LABEL_WIDTH = { ja: 124, en: 92 };  /* サイズの項目名の幅（言語別） / label width for the sizes */
    var SIZE_VALUE_WIDTH = 130;                  /* サイズの値の幅 / width of the size values */
    var SIZE_ROW_SPACING = 4;                    /* サイズの2行の間隔 / gap between the two size rows */
    var MARGIN_INPUT_CHARS = 5;                  /* マージンの入力欄の文字数 / characters for the margin fields */
    var FIELD_LABEL_WIDTH = { ja: 40, en: 80 };  /* 項目名の幅（言語別） / field label width per language */
    var MARGIN_LABEL_WIDTH = { ja: 22, en: 52 }; /* ［マージン］の項目名の幅（言語別） / label width in the Margins tab */
    var MARGIN_COLUMN_SPACING = 4;               /* ［マージン］の左右の欄と連動アイコンの間隔 / gap around the link icon in the Margins tab */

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
            title: { ja: "Bento Gridを作成", en: "Make Bento Grid" }
        },
        tab: {
            grid: { ja: "グリッド", en: "Grid" },
            margin: { ja: "マージン", en: "Margins" }
        },
        panel: {
            gridSize: { ja: "行と列", en: "Rows and Columns" },
            gutter: { ja: "間隔", en: "Gutter" },
            options: { ja: "オプション", en: "Options" },
            guides: { ja: "ガイド", en: "Guides" }
        },
        fieldLabel: {
            rows: { ja: "行", en: "Rows" },
            columns: { ja: "列", en: "Columns" },
            rowGutter: { ja: "行間", en: "Row Gap" },
            columnGutter: { ja: "列間", en: "Column Gap" },
            guideExtension: { ja: "ガイドの伸張", en: "Extension" },
            artboardSize: { ja: "アートボードサイズ", en: "Artboard Size" },
            objectSize: { ja: "対象オブジェクト", en: "Object Size" },
            effectiveSize: { ja: "有効サイズ", en: "Effective Size" },
            marginTop: { ja: "上", en: "Top" },
            marginBottom: { ja: "下", en: "Bottom" },
            marginLeft: { ja: "左", en: "Left" },
            marginRight: { ja: "右", en: "Right" }
        },
        checkbox: {
            roundCorners: { ja: "角丸", en: "Round Corners" },
            roundLockedCorners: { ja: "ロックしたセルの角丸", en: "Round Locked Cells" },
            keepOriginal: { ja: "元のオブジェクトを残す", en: "Keep Original Objects" },
            addGuides: { ja: "ガイドを追加", en: "Add Guides" },
            preview: { ja: "プレビュー", en: "Preview" }
        },
        message: {
            howToMerge: { ja: "ドラッグで結合、結合したセルをクリックで解除", en: "Drag to merge; click a merged cell to split it" },
            howToLock: { ja: "option＋クリックでロック／ロック解除", en: "Option-click a cell to lock or unlock it" },
            tooNarrow: { ja: "間隔かマージンが広すぎて分割できません", en: "The gaps or margins are too wide to split" }
        },
        button: {
            resplit: { ja: "再構成", en: "Re-split" },
            cancel: { ja: "キャンセル", en: "Cancel" },
            ok: { ja: "OK", en: "OK" }
        },
        tooltip: {
            resplit: {
                ja: "ロックしたセルを固定し、残りの範囲を1つの図形として、いまの行数・列数で分割し直す（結合は消える）",
                en: "Keep the locked cells and split the rest, as one shape, by the current rows and columns (merges are discarded)"
            },
            linkCounts: { ja: "行数と列数を同じ値にそろえる（クリックで切り替え）", en: "Keep the numbers of rows and columns equal (click to toggle)" },
            linkGutters: { ja: "行間と列間を同じ値にそろえる（クリックで切り替え）", en: "Keep the row and column gaps equal (click to toggle)" },
            linkMargins: { ja: "上下左右のマージンを同じ値にそろえる（クリックで切り替え）", en: "Keep all four margins equal (click to toggle)" },
            addGuides: { ja: "行と列の境目（間隔の両側）と、ロックしたセルの四辺にガイドを引く", en: "Draw guides along the edges of the rows and columns, and around the locked cells" },
            guideExtension: { ja: "アートボード（または対象オブジェクト）の外側へガイドを伸ばす距離", en: "Distance to extend the guides beyond the artboard or the selected objects" },
            areaSize: { ja: "分割する範囲の幅×高さ", en: "Width x height of the area to split" },
            effectiveSize: { ja: "マージンを除いたグリッドの幅×高さ", en: "Width x height of the grid inside the margins" },
            roundCorners: { ja: "［角を丸くする］効果で、セルの角を丸くする（OFFのときは直角）", en: "Round the corners of the cells with the Round Corners effect (square when off)" },
            roundLockedCorners: { ja: "ロックしたセルだけ、角丸のON/OFFを別に決める（半径は共通）", en: "Turn round corners on or off separately for the locked cells (same radius)" },
            cornerRadius: { ja: "セルの角丸の半径", en: "Corner radius of the cells" },
            keepOriginal: { ja: "OFFのときは、元のオブジェクトを削除してセルに置き換える", en: "When off, the original objects are deleted and replaced with the cells" },
            preview: { ja: "アートボード上に結果を表示する", en: "Show the result on the artboard" },
            /* ステップボタン用 / for the stepper */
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
        alert: {
            noDocument: { ja: "ドキュメントを開いてください。", en: "Please open a document." },
            noSelection: { ja: "幅と高さのあるオブジェクトを選択するか、選択を解除してアートボードを対象にしてください。", en: "Please select objects that have a width and height, or deselect everything to use the artboard." },
            lockedLayer: { ja: "選択中のレイヤーがロックされているか、非表示になっています。解除してから実行してください。", en: "The active layer is locked or hidden. Please unlock and show it before running this script." },
            failed: { ja: "セルを作成できませんでした。\n", en: "Could not create the cells.\n" }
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

    // リンクアイコン（再利用パーツ） / Link toggle (reusable)

    // -----------------------------------------
    // リンクアイコンの寸法 / Link toggle metrics
    // -----------------------------------------
    var LINK_ICON_SIZE          = [22, 22]; /* アイコンの大きさ / icon size */
    var LINK_ICON_STROKE        = 1.5;      /* 線幅 / stroke width */
    var LINK_CUT_DIRECTION      = [1, 0];   /* 連動中の左辺の切れ目の向き（水平）/ direction of the left-leg cut when linked (horizontal) */
    var LINK_HOOK_CUT_DIRECTION = [0, 1];   /* 連動中の巻き込みの切れ目の向き（垂直）/ direction of the hook cut when linked (vertical) */
    var LINK_STRAND_COUNT       = 4;        /* 切れ目の向きをそろえるための細い線の本数 / strands used to shape the cuts */
    var LINK_SLASH_CLEARANCE    = 2.2;      /* 連動OFFの斜線とフックの間（22px 基準）/ gap between the slash and the hooks when unlinked */

    // -----------------------------------------
    // リンクアイコンの配色 / Link toggle colors
    // -----------------------------------------
    var LINK_UI_DARK = isDarkUI();
    /* ダイアログの地に重ねる半透明の黒・白（UIの明るさの段階に追従する）。値はステップボタンの配色と同じ
       Translucent overlays that follow the dialog background; same values as the stepper buttons */
    var LINK_PRESSED_COLOR  = LINK_UI_DARK ? [1, 1, 1, 0.12] : [0, 0, 0, 0.13]; /* 連動中の地 / background while linked */
    var LINK_FRAME_COLOR    = LINK_UI_DARK ? [1, 1, 1, 0.07] : [0, 0, 0, 0.10]; /* 連動中の枠 / frame while linked */
    var LINK_ICON_COLOR     = LINK_UI_DARK ? [1, 1, 1, 1]    : [0, 0, 0, 0.70]; /* アイコンの線 / icon strokes */
    var LINK_DIM_ICON_COLOR = LINK_UI_DARK ? [1, 1, 1, 0.20] : [0, 0, 0, 0.25]; /* 無効時の線 / strokes when disabled */

    // -----------------------------------------
    // アイコンを作る・切り替える（外から呼ぶ関数） / Public API
    // -----------------------------------------
    /**
     * 連動の ON／OFF を切り替えるリンクアイコンを追加する（onDraw で自作描画）。
     * クリックで切り替わる。連動中は押し込んだボタンのように地と枠を描く。
     * @param {Group} parent - 追加先
     * @param {boolean} initialValue - 連動の初期値
     * @param {Function} onToggle - 切り替えたあとに呼ぶ関数
     * @param {number[]} [iconSize] - アイコンの [幅, 高さ]（省略時は LINK_ICON_SIZE。絵は 22px 基準から拡大縮小する）
     * @param {number} [chainRatio] - 鎖の絵の大きさの比率（省略時は 1。枠・地の大きさは変えず、鎖だけ縮める）
     * @returns {Group} アイコン（.value で連動中かを読む）
     */
    function addLinkToggle(parent, initialValue, onToggle, iconSize, chainRatio) {
        var toggleSize = iconSize || LINK_ICON_SIZE;
        var linkToggle = parent.add("group");
        linkToggle.preferredSize = toggleSize;
        linkToggle.minimumSize = toggleSize;
        linkToggle.maximumSize = toggleSize;
        linkToggle.value = initialValue;

        linkToggle.onDraw = function () {
            var iconGraphics = linkToggle.graphics;
            var iconWidth = toggleSize[0];
            var iconHeight = toggleSize[1];
            /* 自作描画は自動でディムにならないため、親もたどって判定する / Custom drawing is not dimmed automatically */
            var isDimmed = !isLinkToggleEnabledInTree(linkToggle);
            /* 連動中は押し込んだボタンのように地と枠を描く / While linked, draw it like a pressed button */
            if (linkToggle.value && !isDimmed) {
                iconGraphics.newPath();
                iconGraphics.rectPath(0, 0, iconWidth, iconHeight);
                iconGraphics.fillPath(iconGraphics.newBrush(iconGraphics.BrushType.SOLID_COLOR, LINK_PRESSED_COLOR));
                iconGraphics.newPath();
                iconGraphics.rectPath(0.5, 0.5, iconWidth - 1, iconHeight - 1);
                iconGraphics.strokePath(iconGraphics.newPen(iconGraphics.PenType.SOLID_COLOR, LINK_FRAME_COLOR, 1));
            }
            drawLinkIcon(iconGraphics, iconWidth, iconHeight, linkToggle.value, isDimmed ? LINK_DIM_ICON_COLOR : LINK_ICON_COLOR, chainRatio);
        };

        linkToggle.addEventListener("mousedown", function () {
            if (!isLinkToggleEnabledInTree(linkToggle)) return;
            linkToggle.value = !linkToggle.value;
            redrawLinkToggle(linkToggle);
            if (onToggle) onToggle();
        });
        return linkToggle;
    }

    /**
     * 連動の状態をコードから変えて描き直す（onToggle は呼ばない）
     * @param {Group} linkToggle - addLinkToggle() で作ったアイコン
     * @param {boolean} isLinked - 連動にするなら true
     * @returns {void}
     */
    function setLinkToggleValue(linkToggle, isLinked) {
        if (linkToggle.value === isLinked) return;
        linkToggle.value = isLinked;
        redrawLinkToggle(linkToggle);
    }

    /**
     * アイコンの有効／無効を切り替えて描き直す（変わらないときは描き直さない）
     * @param {Group} linkToggle - addLinkToggle() で作ったアイコン
     * @param {boolean} isEnabled - 有効にするなら true
     * @returns {void}
     */
    function setLinkToggleEnabled(linkToggle, isEnabled) {
        if (linkToggle.enabled === isEnabled) return;
        linkToggle.enabled = isEnabled;
        redrawLinkToggle(linkToggle);
    }

    /**
     * コントロールと親がすべて有効かを判定する（親の無効化は子の enabled に出ないため、親もたどる）
     * @param {Object} control - 判定するコントロール
     * @returns {boolean} すべて有効なら true
     */
    function isLinkToggleEnabledInTree(control) {
        for (var node = control; node; node = node.parent) {
            if (!node.enabled) return false;
        }
        return true;
    }

    /**
     * group の onDraw を呼び直す。group には notify() が無いため、隠して再表示して描き直させる
     * @param {Group} linkToggle - 描き直すアイコン
     * @returns {void}
     */
    function redrawLinkToggle(linkToggle) {
        linkToggle.hide();
        linkToggle.show();
    }

    // -----------------------------------------
    // アイコンの形 / Icon geometry
    // -----------------------------------------
    /**
     * 連動アイコンを描く。Illustrator の［縦横比を固定］に合わせ、連動中は縦につながったチェーン、
     * 連動していないときは上下に分かれたチェーンに斜線を重ねる。座標は 22px 四方を基準に拡大縮小する。
     * @param {ScriptUIGraphics} iconGraphics - 描画先
     * @param {number} iconWidth - 描画範囲の幅
     * @param {number} iconHeight - 描画範囲の高さ
     * @param {boolean} isLinked - 連動中なら true
     * @param {number[]} iconColor - [r, g, b, a]
     * @param {number} [chainRatio] - 鎖の大きさの比率（省略時は 1）。中央に置いたまま縮める
     * @returns {void}
     */
    function drawLinkIcon(iconGraphics, iconWidth, iconHeight, isLinked, iconColor, chainRatio) {
        var iconScale = Math.min(iconWidth, iconHeight) / 22 * (chainRatio || 1);
        var offsetX = (iconWidth - 22 * iconScale) / 2;
        var offsetY = (iconHeight - 22 * iconScale) / 2;
        var strokes = isLinked ? buildLinkedChainStrokes() : buildUnlinkedChainStrokes();
        for (var i = 0; i < strokes.length; i++) {
            var strokePoints = strokes[i].points;
            /* newPath() を呼ばないとパスが前の描画に積み重なる / Without newPath() the paths accumulate */
            iconGraphics.newPath();
            for (var j = 0; j < strokePoints.length; j++) {
                var pointX = offsetX + strokePoints[j][0] * iconScale;
                var pointY = offsetY + strokePoints[j][1] * iconScale;
                if (j === 0) iconGraphics.moveTo(pointX, pointY);
                else iconGraphics.lineTo(pointX, pointY);
            }
            iconGraphics.strokePath(iconGraphics.newPen(iconGraphics.PenType.SOLID_COLOR, iconColor, strokes[i].width * iconScale));
        }
    }

    /**
     * 連動中のチェーン（縦に組み合った2つの輪）の線を返す。
     * 上の輪は左辺の途中から上端を回って右辺を下り、下端で内側へ巻き込む。下の輪はそれを180度回したもの。
     * 切れ目の向きをそろえるため、輪を細い線の束にし、両端を延ばしてから直線で切る（左辺は水平、巻き込みは垂直）
     * @returns {Array<{points: Array<number[]>, width: number}>} 線ごとの点列と線幅（22px 四方の座標）
     */
    function buildLinkedChainStrokes() {
        /* 左辺は上端の丸みだけ残して短く切り、下の輪の巻き込みとの間を空ける
           Keep only a stub on the left so it stays clear of the lower ring's hook */
        var upperRing = densifyPoints(buildArcPoints(11, 7, 3.5, 3.5, 180, 360)
            .concat([[14.5, 11.2]])
            .concat(buildArcPoints(11, 11.2, 3.5, 2.3, 0, 115)));
        var ringStart = upperRing[0];
        var ringEnd = upperRing[upperRing.length - 1];
        var extendedRing = extendPolylineEnds(upperRing, LINK_ICON_STROKE);
        /* 延ばした先がどちら側かで、切り捨てる側を決める / The extended tips tell which side to cut away */
        var startOutsideSign = sideOfLine(extendedRing[0], ringStart, LINK_CUT_DIRECTION);
        var endOutsideSign = sideOfLine(extendedRing[extendedRing.length - 1], ringEnd, LINK_HOOK_CUT_DIRECTION);

        var upperStrands = buildStrandStrokes(extendedRing, function (strandPoints) {
            var trimmed = trimPolylineTail(strandPoints, ringEnd, LINK_HOOK_CUT_DIRECTION, endOutsideSign);
            trimmed = trimPolylineTail(trimmed.reverse(), ringStart, LINK_CUT_DIRECTION, startOutsideSign).reverse();
            return [trimmed];
        });
        var strokes = [];
        for (var i = 0; i < upperStrands.length; i++) {
            strokes.push(upperStrands[i]);
            strokes.push({ points: rotatePointsHalfTurn(upperStrands[i].points), width: upperStrands[i].width });
        }
        return strokes;
    }

    /**
     * 中心線を線幅の中で等分した細い線に分け、clipStrand で切った結果を線として返す。
     * @param {Array<number[]>} centerline - 中心線の点列
     * @param {Function} clipStrand - 細い線の点列を受け取り、残す点列の配列を返す関数
     * @returns {Array<{points: Array<number[]>, width: number}>} 細い線ごとの点列と線幅
     */
    function buildStrandStrokes(centerline, clipStrand) {
        var strandWidth = LINK_ICON_STROKE / LINK_STRAND_COUNT;
        var strokes = [];
        for (var k = 0; k < LINK_STRAND_COUNT; k++) {
            /* 線幅の中を等分した位置に細い線を並べる / Lay the strands evenly across the stroke width */
            var strandOffset = -LINK_ICON_STROKE / 2 + strandWidth * (k + 0.5);
            var strandPieces = clipStrand(offsetPolyline(centerline, strandOffset));
            for (var j = 0; j < strandPieces.length; j++) {
                /* 隣の線と少し重ねて隙間を埋める / Overlap neighbours slightly so no seams show */
                if (strandPieces[j].length > 1) strokes.push({ points: strandPieces[j], width: strandWidth * 1.4 });
            }
        }
        return strokes;
    }

    /**
     * 点列の両端を、端の向きのまま length だけ延ばす。
     * @param {Array<number[]>} points - 点列
     * @param {number} length - 延ばす長さ
     * @returns {Array<number[]>} 延ばした点列
     */
    function extendPolylineEnds(points, length) {
        /* from から to の向きへ、to から length 先の点 / point length beyond to, heading from from to to */
        function extendBeyond(from, to) {
            var dx = to[0] - from[0];
            var dy = to[1] - from[1];
            var segmentLength = Math.sqrt(dx * dx + dy * dy) || 1;
            return [to[0] + dx / segmentLength * length, to[1] + dy / segmentLength * length];
        }
        var lastIndex = points.length - 1;
        return [extendBeyond(points[1], points[0])].concat(points, [extendBeyond(points[lastIndex - 1], points[lastIndex])]);
    }

    /**
     * 点が直線のどちら側にあるかを符号で返す。
     * @param {number[]} point - 点
     * @param {number[]} linePoint - 直線上の1点
     * @param {number[]} direction - 直線の向き
     * @returns {number} 正・負で側を表す値
     */
    function sideOfLine(point, linePoint, direction) {
        return direction[0] * (point[1] - linePoint[1]) - direction[1] * (point[0] - linePoint[0]);
    }

    /**
     * 点列の終わり側で、直線より outsideSign の側にはみ出した部分を切り、直線との交点で止める。
     * 輪の別の場所が同じ直線をまたいでも切らないよう、終わりから数点の範囲だけを見る。
     * @param {Array<number[]>} points - 点列
     * @param {number[]} cutPoint - 切る直線上の1点
     * @param {number[]} direction - 切る直線の向き
     * @param {number} outsideSign - 切り捨てる側の符号
     * @returns {Array<number[]>} 切った点列
     */
    function trimPolylineTail(points, cutPoint, direction, outsideSign) {
        var lastIndex = points.length - 1;
        var searchLimit = Math.max(0, lastIndex - 12);
        var index = lastIndex;
        while (index > searchLimit && sideOfLine(points[index], cutPoint, direction) * outsideSign > 0) index--;
        if (index === lastIndex) return points.slice(0);
        var inside = points[index];
        var outside = points[index + 1];
        var insideSide = sideOfLine(inside, cutPoint, direction);
        var ratio = insideSide / (insideSide - sideOfLine(outside, cutPoint, direction));
        return points.slice(0, index + 1).concat([[inside[0] + (outside[0] - inside[0]) * ratio, inside[1] + (outside[1] - inside[1]) * ratio]]);
    }

    /**
     * 連動していないときのチェーン（上下に分かれた輪と斜線）の線を返す。
     * フックは斜線の近くで切る。線の端は進む向きに直角にしか切れないため、フックを細い線の束にして
     * 1本ずつ斜線と平行な境界で切り、切り口が斜線に沿って見えるようにする。
     * @returns {Array<{points: Array<number[]>, width: number}>} 線ごとの点列と線幅（22px 四方の座標）
     */
    function buildUnlinkedChainStrokes() {
        var slashStart = [3.5, 3.5];
        var slashEnd = [18.5, 18.5];
        var upperHook = densifyPoints(buildArcPoints(11, 7, 3.5, 3.5, 180, 360).concat([[14.5, 11.5]]));
        var hooks = [upperHook, rotatePointsHalfTurn(upperHook)];

        /* 斜線の近くの帯を切り取る / Cut away the band around the slash */
        function clipAroundSlash(strandPoints) {
            return clipOutsideBand(strandPoints, slashStart, slashEnd, LINK_SLASH_CLEARANCE);
        }
        var strokes = buildStrandStrokes(hooks[0], clipAroundSlash).concat(buildStrandStrokes(hooks[1], clipAroundSlash));
        strokes.push({ points: [slashStart, slashEnd], width: LINK_ICON_STROKE });
        return strokes;
    }

    /**
     * 点の間隔が 0.5 以下になるよう、線分の間に点を足す。
     * @param {Array<number[]>} points - 点列
     * @returns {Array<number[]>} 細かくした点列
     */
    function densifyPoints(points) {
        var densePoints = [points[0]];
        for (var i = 1; i < points.length; i++) {
            var from = points[i - 1];
            var to = points[i];
            var steps = Math.max(1, Math.ceil(Math.sqrt(Math.pow(to[0] - from[0], 2) + Math.pow(to[1] - from[1], 2)) / 0.5));
            for (var j = 1; j <= steps; j++) {
                densePoints.push([from[0] + (to[0] - from[0]) * j / steps, from[1] + (to[1] - from[1]) * j / steps]);
            }
        }
        return densePoints;
    }

    /**
     * 点列を、進む向きの左側へ offset だけずらした点列を返す（負の値なら右側）。
     * @param {Array<number[]>} points - 点列
     * @param {number} offset - ずらす距離
     * @returns {Array<number[]>} ずらした点列
     */
    function offsetPolyline(points, offset) {
        var shifted = [];
        for (var i = 0; i < points.length; i++) {
            var before = points[Math.max(0, i - 1)];
            var after = points[Math.min(points.length - 1, i + 1)];
            var tangentX = after[0] - before[0];
            var tangentY = after[1] - before[1];
            var tangentLength = Math.sqrt(tangentX * tangentX + tangentY * tangentY) || 1;
            shifted.push([points[i][0] - tangentY / tangentLength * offset, points[i][1] + tangentX / tangentLength * offset]);
        }
        return shifted;
    }

    /**
     * 直線（線分を延長したもの）から clearance 未満の帯に入る部分を切り取り、残りを点列に分けて返す。
     * 帯の境界で線分を補間して切るので、切り口は直線と平行にそろう。
     * @param {Array<number[]>} points - 点列
     * @param {number[]} lineStart - 直線上の1点
     * @param {number[]} lineEnd - 直線上のもう1点
     * @param {number} clearance - 空ける距離
     * @returns {Array<Array<number[]>>} 帯の外側に残った点列（2点未満のものは除く）
     */
    function clipOutsideBand(points, lineStart, lineEnd, clearance) {
        var directionX = lineEnd[0] - lineStart[0];
        var directionY = lineEnd[1] - lineStart[1];
        var directionLength = Math.sqrt(directionX * directionX + directionY * directionY);

        /* 直線からの符号付き距離 / signed distance from the line */
        function signedDistance(point) {
            return (directionX * (point[1] - lineStart[1]) - directionY * (point[0] - lineStart[0])) / directionLength;
        }
        /* 2点の間で、距離が boundary になる点 / point between two points where the distance equals boundary */
        function interpolateAt(from, to, fromDistance, toDistance, boundary) {
            var ratio = (boundary - fromDistance) / (toDistance - fromDistance);
            return [from[0] + (to[0] - from[0]) * ratio, from[1] + (to[1] - from[1]) * ratio];
        }

        var pieces = [];
        var currentPiece = [];
        for (var i = 0; i < points.length; i++) {
            var distance = signedDistance(points[i]);
            var isOutside = Math.abs(distance) >= clearance;
            if (i > 0) {
                var previousDistance = signedDistance(points[i - 1]);
                var wasOutside = Math.abs(previousDistance) >= clearance;
                if (wasOutside && !isOutside) {
                    /* 帯に入る: 境界で止める / entering the band: stop at the boundary */
                    currentPiece.push(interpolateAt(points[i - 1], points[i], previousDistance, distance, previousDistance > 0 ? clearance : -clearance));
                    if (currentPiece.length > 1) pieces.push(currentPiece);
                    currentPiece = [];
                } else if (!wasOutside && isOutside) {
                    /* 帯から出る: 境界から始める / leaving the band: start at the boundary */
                    currentPiece = [interpolateAt(points[i - 1], points[i], previousDistance, distance, distance > 0 ? clearance : -clearance)];
                }
            }
            if (isOutside) currentPiece.push(points[i]);
        }
        if (currentPiece.length > 1) pieces.push(currentPiece);
        return pieces;
    }

    /**
     * 楕円弧の点列を返す（角度は右が0度、下が90度の画面座標）。
     * @param {number} centerX - 中心X
     * @param {number} centerY - 中心Y
     * @param {number} radiusX - 横の半径
     * @param {number} radiusY - 縦の半径
     * @param {number} startDegrees - 開始角度
     * @param {number} endDegrees - 終了角度
     * @returns {Array<number[]>} 点列
     */
    function buildArcPoints(centerX, centerY, radiusX, radiusY, startDegrees, endDegrees) {
        var arcSteps = 12;
        var arcPoints = [];
        for (var i = 0; i <= arcSteps; i++) {
            var angle = (startDegrees + (endDegrees - startDegrees) * i / arcSteps) * Math.PI / 180;
            arcPoints.push([centerX + radiusX * Math.cos(angle), centerY + radiusY * Math.sin(angle)]);
        }
        return arcPoints;
    }

    /**
     * 点列を 22px 四方の中心で180度回す。
     * @param {Array<number[]>} points - 点列
     * @returns {Array<number[]>} 回した点列
     */
    function rotatePointsHalfTurn(points) {
        var rotated = [];
        for (var i = 0; i < points.length; i++) {
            rotated.push([22 - points[i][0], 22 - points[i][1]]);
        }
        return rotated;
    }

    // リンクアイコン（再利用パーツ）ここまで / End of the reusable link toggle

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
    // セルの割り付け / Cell layout
    // =========================================

    /**
     * @typedef {Object} CellRange
     * @property {number} row - 先頭の行（0から）
     * @property {number} column - 先頭の列（0から）
     * @property {number} rowSpan - 行の数
     * @property {number} columnSpan - 列の数
     */

    /**
     * @typedef {Object} GridSettings
     * @property {number} rows - 行数
     * @property {number} columns - 列数
     * @property {number} rowGutter - 行間（pt）
     * @property {number} columnGutter - 列間（pt）
     * @property {{top: number, bottom: number, left: number, right: number}} margins - 全体の範囲の内側に空けるマージン（pt）
     * @property {boolean} keepOriginal - 元のオブジェクトを残すか
     * @property {CellRange[]} merges - 結合した範囲（行数・列数からはみ出したものも残っている）
     * @property {FixedBox[]} fixedBoxes - 分割の対象から外して固定したセル
     * @property {boolean} isRemainderOnly - 固定したセルを除いた残りの範囲だけを分割するか（false なら全体）
     */

    /**
     * @typedef {Object} FixedBox
     * @property {number} left - 左（pt、全体の左上が原点）
     * @property {number} top - 上（pt、下向きが正）
     * @property {number} width - 幅（pt）
     * @property {number} height - 高さ（pt）
     * @property {number} rowGutter - 固定したときの行間（pt）
     * @property {number} columnGutter - 固定したときの列間（pt）
     * @property {boolean} isLocked - ロック中か。false は解除済みで、次に分割し直すまでそのまま残るもの
     */

    /**
     * @typedef {Object} GridLayout
     * @property {boolean} canSplit - 間隔が収まり、分割できるか
     * @property {Object|null} region - 分割する範囲 { left, top, width, height }。残りがなければ null
     * @property {{width: number, height: number}|null} cellSize - 1セル分の大きさ
     * @property {Object} obstacles - getObstacles() の戻り値
     * @property {Object[]} cells - { range: CellRange, pieces: 矩形[] }。固定したセルに隠れるものは pieces が空
     */

    /**
     * 2つの範囲が重なっているかを判定する
     * @param {CellRange} rangeA - 範囲
     * @param {CellRange} rangeB - 範囲
     * @returns {boolean} 重なっていれば true
     */
    function isRangeOverlapping(rangeA, rangeB) {
        return rangeA.row < rangeB.row + rangeB.rowSpan && rangeB.row < rangeA.row + rangeA.rowSpan
            && rangeA.column < rangeB.column + rangeB.columnSpan && rangeB.column < rangeA.column + rangeA.columnSpan;
    }

    /**
     * 2つの範囲をどちらも含む、最小の四角い範囲を返す
     * @param {CellRange} rangeA - 範囲
     * @param {CellRange} rangeB - 範囲
     * @returns {CellRange} 両方を含む範囲
     */
    function uniteRanges(rangeA, rangeB) {
        var row = Math.min(rangeA.row, rangeB.row);
        var column = Math.min(rangeA.column, rangeB.column);
        return {
            row: row,
            column: column,
            rowSpan: Math.max(rangeA.row + rangeA.rowSpan, rangeB.row + rangeB.rowSpan) - row,
            columnSpan: Math.max(rangeA.column + rangeA.columnSpan, rangeB.column + rangeB.columnSpan) - column
        };
    }

    /**
     * 結合した範囲を、いまの行数・列数に収まる部分だけにして返す。
     * 元の範囲は変えないので、行数・列数を戻せば結合も戻る
     * @param {CellRange[]} merges - 結合した範囲
     * @param {number} rows - 行数
     * @param {number} columns - 列数
     * @returns {CellRange[]} 2セル以上にまたがる範囲
     */
    function getVisibleMerges(merges, rows, columns) {
        var visibleMerges = [];
        for (var i = 0; i < merges.length; i++) {
            var rowSpan = Math.min(merges[i].rowSpan, rows - merges[i].row);
            var columnSpan = Math.min(merges[i].columnSpan, columns - merges[i].column);
            if (rowSpan < 1 || columnSpan < 1 || rowSpan * columnSpan < 2) continue;
            visibleMerges.push({ row: merges[i].row, column: merges[i].column, rowSpan: rowSpan, columnSpan: columnSpan });
        }
        return visibleMerges;
    }

    /**
     * 結合を反映したセルを、左上から行ごとに返す
     * @param {CellRange[]} merges - 結合した範囲
     * @param {number} rows - 行数
     * @param {number} columns - 列数
     * @returns {CellRange[]} セル
     */
    function buildCells(merges, rows, columns) {
        var visibleMerges = getVisibleMerges(merges, rows, columns);
        var cells = [];
        for (var r = 0; r < rows; r++) {
            for (var c = 0; c < columns; c++) {
                var cell = { row: r, column: c, rowSpan: 1, columnSpan: 1 };
                for (var i = 0; i < visibleMerges.length; i++) {
                    if (isRangeOverlapping(visibleMerges[i], cell)) {
                        cell = visibleMerges[i];
                        break;
                    }
                }
                /* 結合したセルは左上の位置で1度だけ数える / count a merged cell once, at its top left */
                if (cell.row === r && cell.column === c) cells.push(cell);
            }
        }
        return cells;
    }

    /**
     * 一部だけかかっている結合セルが丸ごと入るまで、範囲を広げる（結合の結果を必ず四角にする）
     * @param {CellRange} range - 範囲
     * @param {CellRange[]} visibleMerges - getVisibleMerges() の戻り値
     * @returns {CellRange} 広げた範囲
     */
    function expandRangeToMerges(range, visibleMerges) {
        var expanded = range;
        var hasGrown = true;
        while (hasGrown) {
            hasGrown = false;
            for (var i = 0; i < visibleMerges.length; i++) {
                if (!isRangeOverlapping(expanded, visibleMerges[i])) continue;
                var united = uniteRanges(expanded, visibleMerges[i]);
                if (united.rowSpan * united.columnSpan > expanded.rowSpan * expanded.columnSpan) {
                    expanded = united;
                    hasGrown = true;
                }
            }
        }
        return expanded;
    }

    /**
     * 範囲に重なる結合を外した、新しい一覧を返す
     * @param {CellRange[]} merges - 結合した範囲
     * @param {CellRange} range - 範囲
     * @returns {CellRange[]} 残った結合
     */
    function removeMergesIn(merges, range) {
        var remaining = [];
        for (var i = 0; i < merges.length; i++) {
            if (!isRangeOverlapping(merges[i], range)) remaining.push(merges[i]);
        }
        return remaining;
    }

    var BOX_TOLERANCE = 0.01; /* 位置を同じとみなす差（pt） / difference treated as the same position (pt) */

    /**
     * 2つの矩形が重なっているかを判定する（接しているだけなら重なりとみなさない）
     * @param {Object} boxA - { left, top, width, height }
     * @param {Object} boxB - { left, top, width, height }
     * @returns {boolean} 重なっていれば true
     */
    function isBoxOverlapping(boxA, boxB) {
        return boxA.left < boxB.left + boxB.width - BOX_TOLERANCE && boxB.left < boxA.left + boxA.width - BOX_TOLERANCE
            && boxA.top < boxB.top + boxB.height - BOX_TOLERANCE && boxB.top < boxA.top + boxA.height - BOX_TOLERANCE;
    }

    /**
     * 2つの矩形が同じ位置・大きさかを判定する
     * @param {Object} boxA - { left, top, width, height }
     * @param {Object} boxB - { left, top, width, height }
     * @returns {boolean} 同じなら true
     */
    function isSameBox(boxA, boxB) {
        return Math.abs(boxA.left - boxB.left) < BOX_TOLERANCE && Math.abs(boxA.top - boxB.top) < BOX_TOLERANCE
            && Math.abs(boxA.width - boxB.width) < BOX_TOLERANCE && Math.abs(boxA.height - boxB.height) < BOX_TOLERANCE;
    }

    /**
     * 矩形が、一覧のどれかに重なっているかを判定する
     * @param {Object} box - { left, top, width, height }
     * @param {Object[]} otherBoxes - 矩形の一覧
     * @returns {boolean} 重なっていれば true
     */
    function isBoxOverlappingAny(box, otherBoxes) {
        for (var i = 0; i < otherBoxes.length; i++) {
            if (isBoxOverlapping(box, otherBoxes[i])) return true;
        }
        return false;
    }

    /**
     * 矩形の四辺を、間隔の分だけ外へ広げる
     * @param {Object} box - { left, top, width, height }
     * @param {GridSettings} gridSettings - 分割の指定
     * @returns {{left: number, top: number, width: number, height: number}} 広げた矩形
     */
    function expandBoxByGutters(box, gridSettings) {
        return {
            left: box.left - gridSettings.columnGutter,
            top: box.top - gridSettings.rowGutter,
            width: box.width + gridSettings.columnGutter * 2,
            height: box.height + gridSettings.rowGutter * 2
        };
    }

    /**
     * 固定したセルを避けるための情報を返す。
     * 固定したセルどうしの間隔を余りの範囲と取り違えないよう、間隔より細いものは使わない
     * @param {GridSettings} gridSettings - 分割の指定
     * @returns {{boxes: Object[], minWidth: number, minHeight: number}} 避ける矩形と、使う範囲の最小の幅・高さ
     */
    function getObstacles(gridSettings) {
        var obstacles = { boxes: [], minWidth: gridSettings.columnGutter, minHeight: gridSettings.rowGutter };
        for (var i = 0; i < gridSettings.fixedBoxes.length; i++) {
            var fixedBox = gridSettings.fixedBoxes[i];
            obstacles.boxes.push(expandBoxByGutters(fixedBox, gridSettings));
            obstacles.minWidth = Math.max(obstacles.minWidth, fixedBox.columnGutter);
            obstacles.minHeight = Math.max(obstacles.minHeight, fixedBox.rowGutter);
        }
        obstacles.minWidth += BOX_TOLERANCE;
        obstacles.minHeight += BOX_TOLERANCE;
        return obstacles;
    }

    /**
     * 範囲の両端と、その中にある矩形の辺の位置を、小さい順に返す
     * @param {number} start - 範囲の先頭
     * @param {number} length - 範囲の長さ
     * @param {Object[]} boxes - 矩形の一覧
     * @param {string} startKey - "left" または "top"
     * @param {string} lengthKey - "width" または "height"
     * @returns {number[]} 位置（重複なし）
     */
    function collectEdges(start, length, boxes, startKey, lengthKey) {
        var edges = [start, start + length];
        function insertEdge(position) {
            for (var i = 0; i < edges.length; i++) {
                if (Math.abs(edges[i] - position) < BOX_TOLERANCE) return;
                if (position < edges[i]) {
                    /* 範囲より手前なら使わない / positions before the range are not used */
                    if (i > 0) edges.splice(i, 0, position);
                    return;
                }
            }
        }
        for (var j = 0; j < boxes.length; j++) {
            insertEdge(boxes[j][startKey]);
            insertEdge(boxes[j][startKey] + boxes[j][lengthKey]);
        }
        return edges;
    }

    /**
     * 辺の位置で区切ったマスごとに、避ける矩形にかからないかを調べる
     * @param {number[]} xEdges - 横の区切り
     * @param {number[]} yEdges - 縦の区切り
     * @param {Object[]} obstacleBoxes - 避ける矩形
     * @returns {boolean[][]} 行ごとの配列。かからないマスは true
     */
    function createFreeMap(xEdges, yEdges, obstacleBoxes) {
        var isFree = [];
        for (var r = 0; r < yEdges.length - 1; r++) {
            isFree.push([]);
            for (var c = 0; c < xEdges.length - 1; c++) {
                isFree[r].push(!isBoxOverlappingAny({
                    left: xEdges[c], top: yEdges[r], width: xEdges[c + 1] - xEdges[c], height: yEdges[r + 1] - yEdges[r]
                }, obstacleBoxes));
            }
        }
        return isFree;
    }

    /**
     * 固定したセルを除いた残りを囲む範囲を返す
     * @param {Object} gridRegion - マージンを除いた範囲 { left, top, width, height }
     * @param {Object} obstacles - getObstacles() の戻り値
     * @returns {Object|null} { left, top, width, height }。残りがなければ null
     */
    function getRemainingRegion(gridRegion, obstacles) {
        var xEdges = collectEdges(gridRegion.left, gridRegion.width, obstacles.boxes, "left", "width");
        var yEdges = collectEdges(gridRegion.top, gridRegion.height, obstacles.boxes, "top", "height");
        var columnCount = xEdges.length - 1, rowCount = yEdges.length - 1;
        var isFree = createFreeMap(xEdges, yEdges, obstacles.boxes);
        var r, c;
        var left = gridRegion.left + gridRegion.width, top = gridRegion.top + gridRegion.height, right = gridRegion.left, bottom = gridRegion.top;
        for (r = 0; r < rowCount; r++) {
            for (c = 0; c < columnCount; c++) {
                if (!isFree[r][c]) continue;
                /* 続いている空きの幅と高さ。間隔より細ければ残りとみなさない / the free run through this spot; ignore it when it is no wider than a gap */
                var firstColumn = c, lastColumn = c, firstRow = r, lastRow = r;
                while (firstColumn > 0 && isFree[r][firstColumn - 1]) firstColumn--;
                while (lastColumn < columnCount - 1 && isFree[r][lastColumn + 1]) lastColumn++;
                while (firstRow > 0 && isFree[firstRow - 1][c]) firstRow--;
                while (lastRow < rowCount - 1 && isFree[lastRow + 1][c]) lastRow++;
                if (xEdges[lastColumn + 1] - xEdges[firstColumn] <= obstacles.minWidth) continue;
                if (yEdges[lastRow + 1] - yEdges[firstRow] <= obstacles.minHeight) continue;
                left = Math.min(left, xEdges[c]);
                top = Math.min(top, yEdges[r]);
                right = Math.max(right, xEdges[c + 1]);
                bottom = Math.max(bottom, yEdges[r + 1]);
            }
        }
        if (right <= left || bottom <= top) return null;
        return { left: left, top: top, width: right - left, height: bottom - top };
    }

    /**
     * 矩形の中で、避ける矩形にかからない最大の矩形を探す
     * @param {Object} box - { left, top, width, height }
     * @param {Object[]} obstacleBoxes - 避ける矩形
     * @param {number} minWidth - 最小の幅（pt）
     * @param {number} minHeight - 最小の高さ（pt）
     * @returns {Object|null} { left, top, width, height }。なければ null
     */
    function findLargestFreeBox(box, obstacleBoxes, minWidth, minHeight) {
        var xEdges = collectEdges(box.left, box.width, obstacleBoxes, "left", "width");
        var yEdges = collectEdges(box.top, box.height, obstacleBoxes, "top", "height");
        var columnCount = xEdges.length - 1, rowCount = yEdges.length - 1;
        var isFree = createFreeMap(xEdges, yEdges, obstacleBoxes);
        var largestBox = null, largestArea = 0;
        for (var r = 0; r < rowCount; r++) {
            for (var c = 0; c < columnCount; c++) {
                /* 左上を決めて右へ広げ、下へ伸ばせる段数を減らしていく / fix the top left, grow rightward and shrink the usable depth */
                var bottomLimit = rowCount;
                for (var c2 = c; c2 < columnCount; c2++) {
                    var bottomRow = r;
                    while (bottomRow < bottomLimit && isFree[bottomRow][c2]) bottomRow++;
                    if (bottomRow === r) break;
                    bottomLimit = bottomRow;
                    var width = xEdges[c2 + 1] - xEdges[c];
                    var height = yEdges[bottomLimit] - yEdges[r];
                    if (width <= minWidth || height <= minHeight || width * height <= largestArea + BOX_TOLERANCE) continue;
                    largestBox = { left: xEdges[c], top: yEdges[r], width: width, height: height };
                    largestArea = width * height;
                }
            }
        }
        return largestBox;
    }

    /**
     * セルから、固定したセルにかかる部分を切り落とす。L字などになるときは、間隔を空けて複数の矩形に分ける
     * @param {Object} box - セルの矩形
     * @param {Object} obstacles - getObstacles() の戻り値
     * @param {GridSettings} gridSettings - 分割の指定
     * @returns {Object[]} 残った矩形。すべて隠れるときは空
     */
    function trimBox(box, obstacles, gridSettings) {
        var nearbyBoxes = [];
        for (var i = 0; i < obstacles.boxes.length; i++) {
            if (isBoxOverlapping(box, obstacles.boxes[i])) nearbyBoxes.push(obstacles.boxes[i]);
        }
        if (nearbyBoxes.length === 0) return [box];
        var pieces = [];
        var piece = findLargestFreeBox(box, nearbyBoxes, obstacles.minWidth, obstacles.minHeight);
        while (piece) {
            pieces.push(piece);
            nearbyBoxes.push(expandBoxByGutters(piece, gridSettings));
            piece = findLargestFreeBox(box, nearbyBoxes, obstacles.minWidth, obstacles.minHeight);
        }
        return pieces;
    }

    /**
     * 範囲にあたる矩形を、固定したセルを避けて返す
     * @param {CellRange} range - 範囲
     * @param {GridLayout} gridLayout - computeLayout() の戻り値（region・cellSize・obstacles を読む）
     * @param {GridSettings} gridSettings - 分割の指定
     * @returns {Object[]} 矩形
     */
    function getRangePieces(range, gridLayout, gridSettings) {
        var rangeBox = getCellBox(range, gridLayout.cellSize, gridSettings);
        rangeBox.left += gridLayout.region.left;
        rangeBox.top += gridLayout.region.top;
        return trimBox(rangeBox, gridLayout.obstacles, gridSettings);
    }

    /**
     * 分割の指定から、すべてのセルの割り付けを作る
     * @param {number} areaWidth - 全体の幅（pt）
     * @param {number} areaHeight - 全体の高さ（pt）
     * @param {GridSettings} gridSettings - 分割の指定
     * @returns {GridLayout} 割り付け
     */
    function computeLayout(areaWidth, areaHeight, gridSettings) {
        var margins = gridSettings.margins;
        var gridRegion = {
            left: margins.left,
            top: margins.top,
            width: areaWidth - margins.left - margins.right,
            height: areaHeight - margins.top - margins.bottom
        };
        var gridLayout = { canSplit: true, region: gridRegion, cellSize: null, cells: [], obstacles: getObstacles(gridSettings) };
        /* マージンだけで埋まるときは分割できない / nothing is left to split when the margins fill the area */
        if (gridRegion.width <= 0 || gridRegion.height <= 0) {
            gridLayout.canSplit = false;
            return gridLayout;
        }
        if (gridSettings.isRemainderOnly) gridLayout.region = getRemainingRegion(gridRegion, gridLayout.obstacles);
        if (!gridLayout.region) return gridLayout;
        gridLayout.cellSize = computeCellSize(gridLayout.region.width, gridLayout.region.height, gridSettings);
        if (!gridLayout.cellSize) {
            gridLayout.canSplit = false;
            return gridLayout;
        }
        var cells = buildCells(gridSettings.merges, gridSettings.rows, gridSettings.columns);
        for (var i = 0; i < cells.length; i++) {
            gridLayout.cells.push({ range: cells[i], pieces: getRangePieces(cells[i], gridLayout, gridSettings) });
        }
        return gridLayout;
    }

    /**
     * 固定したセルと分割したセルの矩形を、まとめて返す
     * @param {GridLayout} gridLayout - 割り付け
     * @param {FixedBox[]} fixedBoxes - 固定したセル
     * @returns {Object[]} 矩形
     */
    function collectBoxes(gridLayout, fixedBoxes) {
        var boxes = fixedBoxes.slice(0);
        for (var i = 0; i < gridLayout.cells.length; i++) boxes = boxes.concat(gridLayout.cells[i].pieces);
        return boxes;
    }

    /**
     * 位置を一覧に足す。ほぼ同じ位置がすでにあれば足さない
     * @param {number[]} positions - 位置の一覧
     * @param {number} position - 足す位置
     * @returns {void}
     */
    function addUniquePosition(positions, position) {
        for (var i = 0; i < positions.length; i++) {
            if (Math.abs(positions[i] - position) < BOX_TOLERANCE) return;
        }
        positions.push(position);
    }

    /**
     * ガイドを引く位置を返す。行と列の境目（結合しても残す）と、固定したセルの四辺
     * @param {GridLayout} gridLayout - 割り付け
     * @param {GridSettings} gridSettings - 分割の指定
     * @returns {{xs: number[], ys: number[]}} 垂直ガイドと水平ガイドの位置（pt、全体の左上が原点で下向きが正）
     */
    function computeGuidePositions(gridLayout, gridSettings) {
        var guidePositions = { xs: [], ys: [] };
        function addBoxEdges(box) {
            addUniquePosition(guidePositions.xs, box.left);
            addUniquePosition(guidePositions.xs, box.left + box.width);
            addUniquePosition(guidePositions.ys, box.top);
            addUniquePosition(guidePositions.ys, box.top + box.height);
        }
        for (var i = 0; i < gridSettings.fixedBoxes.length; i++) addBoxEdges(gridSettings.fixedBoxes[i]);
        /* 残りの範囲がなければ、固定したセルだけ / only the fixed cells when nothing else remains */
        if (!gridLayout.cellSize) return guidePositions;
        for (var r = 0; r < gridSettings.rows; r++) {
            for (var c = 0; c < gridSettings.columns; c++) {
                var cellBox = getCellBox({ row: r, column: c, rowSpan: 1, columnSpan: 1 }, gridLayout.cellSize, gridSettings);
                cellBox.left += gridLayout.region.left;
                cellBox.top += gridLayout.region.top;
                addBoxEdges(cellBox);
            }
        }
        return guidePositions;
    }

    /**
     * 位置を含む矩形を探す
     * @param {Object[]} boxes - 矩形の一覧
     * @param {number} x - 位置（pt）
     * @param {number} y - 位置（pt）
     * @returns {Object|null} 見つからなければ null
     */
    function findBoxAt(boxes, x, y) {
        for (var i = 0; i < boxes.length; i++) {
            if (x >= boxes[i].left && x <= boxes[i].left + boxes[i].width && y >= boxes[i].top && y <= boxes[i].top + boxes[i].height) return boxes[i];
        }
        return null;
    }

    /**
     * 固定したセルのうち、ロック中のものだけを返す
     * @param {FixedBox[]} fixedBoxes - 固定したセル
     * @returns {FixedBox[]} ロック中のもの
     */
    function getLockedBoxes(fixedBoxes) {
        var lockedBoxes = [];
        for (var i = 0; i < fixedBoxes.length; i++) {
            if (fixedBoxes[i].isLocked) lockedBoxes.push(fixedBoxes[i]);
        }
        return lockedBoxes;
    }

    /**
     * セルのロックを切り替えた、新しい一覧を返す。ロックすると、いまの位置と大きさで固定する。
     * 解除したセルは、いまの分割にそのまま戻せるなら戻し、戻せないときは次に分割し直すまで固定したまま残す
     * @param {number} areaWidth - 全体の幅（pt）
     * @param {number} areaHeight - 全体の高さ（pt）
     * @param {GridSettings} gridSettings - 分割の指定
     * @param {Object} targetBox - 切り替えるセルの矩形
     * @returns {FixedBox[]} 切り替えたあとの一覧
     */
    function toggleLock(areaWidth, areaHeight, gridSettings, targetBox) {
        var toggledBox = {
            left: targetBox.left, top: targetBox.top, width: targetBox.width, height: targetBox.height,
            rowGutter: gridSettings.rowGutter, columnGutter: gridSettings.columnGutter, isLocked: true
        };
        var otherBoxes = [];
        for (var i = 0; i < gridSettings.fixedBoxes.length; i++) {
            var fixedBox = gridSettings.fixedBoxes[i];
            if (!isSameBox(fixedBox, targetBox)) {
                otherBoxes.push(fixedBox);
                continue;
            }
            toggledBox.rowGutter = fixedBox.rowGutter;
            toggledBox.columnGutter = fixedBox.columnGutter;
            toggledBox.isLocked = !fixedBox.isLocked;
        }
        if (toggledBox.isLocked) return otherBoxes.concat([toggledBox]);

        var settingsWithout = {};
        for (var settingKey in gridSettings) settingsWithout[settingKey] = gridSettings[settingKey];
        settingsWithout.fixedBoxes = otherBoxes;
        var boxesBefore = collectBoxes(computeLayout(areaWidth, areaHeight, gridSettings), gridSettings.fixedBoxes);
        var boxesAfter = collectBoxes(computeLayout(areaWidth, areaHeight, settingsWithout), otherBoxes);
        var isUnchanged = boxesBefore.length === boxesAfter.length;
        for (var j = 0; j < boxesBefore.length && isUnchanged; j++) {
            var hasSameBox = false;
            for (var k = 0; k < boxesAfter.length; k++) {
                if (isSameBox(boxesBefore[j], boxesAfter[k])) hasSameBox = true;
            }
            isUnchanged = hasSameBox;
        }
        return isUnchanged ? otherBoxes : otherBoxes.concat([toggledBox]);
    }

    /**
     * 1セル分の幅と高さを返す
     * @param {number} areaWidth - 全体の幅（pt）
     * @param {number} areaHeight - 全体の高さ（pt）
     * @param {GridSettings} gridSettings - 分割の指定
     * @returns {{width: number, height: number}|null} 大きさ（pt）。間隔が広すぎて割り付けられなければ null
     */
    function computeCellSize(areaWidth, areaHeight, gridSettings) {
        var width = (areaWidth - gridSettings.columnGutter * (gridSettings.columns - 1)) / gridSettings.columns;
        var height = (areaHeight - gridSettings.rowGutter * (gridSettings.rows - 1)) / gridSettings.rows;
        return (width > 0 && height > 0) ? { width: width, height: height } : null;
    }

    /**
     * セルの位置と大きさを、全体の左上を原点（下向きが正）にして返す
     * @param {CellRange} cell - セル
     * @param {{width: number, height: number}} cellSize - 1セル分の大きさ
     * @param {GridSettings} gridSettings - 分割の指定
     * @returns {{left: number, top: number, width: number, height: number}} 矩形（pt）
     */
    function getCellBox(cell, cellSize, gridSettings) {
        return {
            left: cell.column * (cellSize.width + gridSettings.columnGutter),
            top: cell.row * (cellSize.height + gridSettings.rowGutter),
            width: cell.columnSpan * cellSize.width + (cell.columnSpan - 1) * gridSettings.columnGutter,
            height: cell.rowSpan * cellSize.height + (cell.rowSpan - 1) * gridSettings.rowGutter
        };
    }

    /**
     * 位置が何番目の行・列にあたるかを返す（間隔の上は近い方、外側は端のセルに寄せる）
     * @param {number} position - 先頭からの距離
     * @param {number} cellLength - 1セル分の長さ
     * @param {number} gutter - 間隔
     * @param {number} divisions - 行数または列数
     * @returns {number} 番号（0から）
     */
    function getDivisionIndexAt(position, cellLength, gutter, divisions) {
        var index = Math.floor((position + gutter / 2) / (cellLength + gutter));
        return Math.max(0, Math.min(divisions - 1, index));
    }

    // =========================================
    // 設定の記憶 / Remembered settings
    // =========================================

    /* Illustrator を終了するまで前回の値を残す / Keeps the last values until Illustrator quits */
    var settingsStore = createSettingsStore(SCRIPT_NAME, "session");

    /**
     * 結合した範囲を、保存用の文字列にする
     * @param {CellRange[]} merges - 結合した範囲
     * @returns {string} 「行,列,行の数,列の数」を「;」でつないだ文字列
     */
    function serializeMerges(merges) {
        var parts = [];
        for (var i = 0; i < merges.length; i++) {
            parts.push([merges[i].row, merges[i].column, merges[i].rowSpan, merges[i].columnSpan].join(","));
        }
        return parts.join(";");
    }

    /**
     * 保存用の文字列から、結合した範囲を読む
     * @param {string} mergesText - serializeMerges() の戻り値
     * @returns {CellRange[]} 結合した範囲
     */
    function parseMerges(mergesText) {
        var merges = [];
        if (!mergesText) return merges;
        var parts = mergesText.split(";");
        for (var i = 0; i < parts.length; i++) {
            var numbers = parts[i].split(",");
            merges.push({
                row: parseInt(numbers[0], 10),
                column: parseInt(numbers[1], 10),
                rowSpan: parseInt(numbers[2], 10),
                columnSpan: parseInt(numbers[3], 10)
            });
        }
        return merges;
    }

    /**
     * ダイアログの初期状態を返す。定規の単位が前回と違うときは、長さの欄だけ初期値に戻す
     * @param {number[]} areaBounds - 全体の範囲 [左, 上, 右, 下]（pt）
     * @param {{label: string, pointsPerUnit: number}} rulerUnit - 定規の単位
     * @returns {Object} 初期状態（各欄の文字列と真偽値）
     */
    function getInitialDialogState(areaBounds, rulerUnit) {
        var shorterSide = Math.min(areaBounds[2] - areaBounds[0], areaBounds[1] - areaBounds[3]);
        var gapValue = ptToUnit(shorterSide * DEFAULT_GAP_RATIO, rulerUnit);
        gapValue = (gapValue >= 1) ? Math.round(gapValue) : Math.round(gapValue * 100) / 100;
        var gapText = gapValue + " " + rulerUnit.label;
        var zeroText = "0 " + rulerUnit.label;
        var defaults = {
            rows: String(DEFAULT_ROWS),
            columns: String(DEFAULT_COLUMNS),
            rowGutter: gapText,
            columnGutter: gapText,
            linkCounts: DEFAULT_LINK_COUNTS,
            linkGutters: DEFAULT_LINK_GUTTERS,
            addGuides: DEFAULT_ADD_GUIDES,
            guideExtension: DEFAULT_GUIDE_EXTENSION + " " + rulerUnit.label,
            marginTop: zeroText,
            marginBottom: zeroText,
            marginLeft: zeroText,
            marginRight: zeroText,
            linkMargins: DEFAULT_LINK_MARGINS,
            roundCorners: DEFAULT_ROUND_CORNERS,
            cornerRadius: gapText,
            preview: DEFAULT_PREVIEW,
            merges: "",
            unitLabel: rulerUnit.label
        };
        var dialogState = settingsStore.load(defaults);
        if (dialogState.unitLabel !== rulerUnit.label) {
            dialogState.rowGutter = gapText;
            dialogState.columnGutter = gapText;
            dialogState.cornerRadius = gapText;
            dialogState.guideExtension = defaults.guideExtension;
            dialogState.marginTop = zeroText;
            dialogState.marginBottom = zeroText;
            dialogState.marginLeft = zeroText;
            dialogState.marginRight = zeroText;
        }
        return dialogState;
    }

    // =========================================
    // 模式図 / Schematic
    // =========================================

    /**
     * 模式図の配色を返す
     * @returns {{background: number[], cell: number[], merged: number[], locked: number[], lockIcon: number[], frame: number[], selected: number[]}} RGBA の色
     */
    function getSchematicColors() {
        if (isDarkUI()) {
            return {
                background: [0, 0, 0, 0.18],
                cell: [1, 1, 1, 0.16],
                merged: [1, 1, 1, 0.34],
                locked: [0.95, 0.62, 0.15, 0.45],
                lockIcon: [1, 1, 1, 0.9],
                frame: [1, 1, 1, 0.35],
                selected: [0.25, 0.56, 0.96, 1]
            };
        }
        return {
            background: [1, 1, 1, 0.6],
            cell: [0, 0, 0, 0.10],
            merged: [0, 0, 0, 0.26],
            locked: [0.95, 0.62, 0.15, 0.55],
            lockIcon: [0, 0, 0, 0.7],
            frame: [0, 0, 0, 0.30],
            selected: [0.16, 0.47, 0.90, 1]
        };
    }

    /**
     * 全体を模式図に収める倍率と位置を返す
     * @param {number} areaWidth - 全体の幅（pt）
     * @param {number} areaHeight - 全体の高さ（pt）
     * @returns {{scale: number, left: number, top: number}} 倍率（px / pt）と左上の位置（px）
     */
    function fitAreaToCanvas(areaWidth, areaHeight) {
        var scale = Math.min((CANVAS_SIZE[0] - CANVAS_PADDING * 2) / areaWidth, (CANVAS_SIZE[1] - CANVAS_PADDING * 2) / areaHeight);
        return {
            scale: scale,
            left: (CANVAS_SIZE[0] - areaWidth * scale) / 2,
            top: (CANVAS_SIZE[1] - areaHeight * scale) / 2
        };
    }

    /**
     * 錠前のアイコンを、矩形の中央に描く（ScriptUI は多角形を塗れないので、矩形だけで組み立てる）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {number} centerX - 中央の位置（px）
     * @param {number} centerY - 中央の位置（px）
     * @param {number[]} color - RGBA
     * @returns {void}
     */
    function drawLockIcon(canvasGraphics, centerX, centerY, color) {
        var left = Math.round(centerX) - 5;
        var top = Math.round(centerY) - 6;
        fillThumbnailRect(canvasGraphics, left + 3, top, 4, 1, color);      /* つるの上 / top of the shackle */
        fillThumbnailRect(canvasGraphics, left + 2, top + 1, 1, 4, color);  /* つるの左 / left of the shackle */
        fillThumbnailRect(canvasGraphics, left + 7, top + 1, 1, 4, color);  /* つるの右 / right of the shackle */
        fillThumbnailRect(canvasGraphics, left, top + 5, 10, 7, color);     /* 本体 / body */
    }

    /**
     * セルの模式図を追加する。ドラッグした範囲を結合し、結合したセルのクリックで解除、option＋クリックでロックする
     * @param {Group} parent - 追加先
     * @param {number[]} areaBounds - 全体の範囲 [左, 上, 右, 下]（pt）
     * @param {Function} readGridSettings - いまの GridSettings を返す関数
     * @param {Function} readGridLayout - いまの GridLayout を返す関数
     * @param {Function} onMergesChange - 結合が変わったときに、新しい結合の一覧を渡して呼ぶ関数
     * @param {Function} onLocksChange - ロックが変わったときに、新しい固定したセルの一覧を渡して呼ぶ関数
     * @returns {Group} 描画域
     */
    function addCellCanvas(parent, areaBounds, readGridSettings, readGridLayout, onMergesChange, onLocksChange) {
        var areaWidth = areaBounds[2] - areaBounds[0];
        var areaHeight = areaBounds[1] - areaBounds[3];
        var view = fitAreaToCanvas(areaWidth, areaHeight);
        var colors = getSchematicColors();
        var dragState = { startCell: null, range: null, startX: 0, startY: 0, hasMoved: false };

        /* 矩形を1つ描く / Draw one box */
        function drawBox(canvasGraphics, cellBox, fillColor, isLocked) {
            var left = Math.round(view.left + cellBox.left * view.scale);
            var top = Math.round(view.top + cellBox.top * view.scale);
            /* 右端・下端も丸めて、隣のセルとそろえる / round the far edges too, so neighbors line up */
            var width = Math.max(1, Math.round(view.left + (cellBox.left + cellBox.width) * view.scale) - left);
            var height = Math.max(1, Math.round(view.top + (cellBox.top + cellBox.height) * view.scale) - top);
            fillThumbnailRect(canvasGraphics, left, top, width, height, fillColor);
            strokeThumbnailRect(canvasGraphics, left, top, width, height, colors.frame);
            if (isLocked) drawLockIcon(canvasGraphics, left + width / 2, top + height / 2, colors.lockIcon);
        }

        var cellCanvas = addThumbnailCanvas(parent, CANVAS_SIZE, function (canvasGraphics, canvasWidth, canvasHeight) {
            fillThumbnailRect(canvasGraphics, 0, 0, canvasWidth, canvasHeight, colors.background);
            var gridSettings = readGridSettings();
            var gridLayout = readGridLayout();
            var margins = gridSettings.margins;
            var i, j;
            /* マージンがあるときは、全体の範囲を枠で示す / outline the whole area when there are margins */
            if (margins.top + margins.bottom + margins.left + margins.right > 0) {
                strokeThumbnailRect(canvasGraphics, Math.round(view.left), Math.round(view.top),
                    Math.round(areaWidth * view.scale), Math.round(areaHeight * view.scale), colors.frame);
            }
            for (i = 0; i < gridLayout.cells.length; i++) {
                var cell = gridLayout.cells[i];
                if (dragState.range && isRangeOverlapping(cell.range, dragState.range)) continue;
                var fillColor = (cell.range.rowSpan * cell.range.columnSpan > 1) ? colors.merged : colors.cell;
                for (j = 0; j < cell.pieces.length; j++) drawBox(canvasGraphics, cell.pieces[j], fillColor, false);
            }
            for (i = 0; i < gridSettings.fixedBoxes.length; i++) {
                var fixedBox = gridSettings.fixedBoxes[i];
                drawBox(canvasGraphics, fixedBox, fixedBox.isLocked ? colors.locked : colors.cell, fixedBox.isLocked);
            }
            /* ドラッグ中は、結合したあとの形で見せる / while dragging, show the range as it will be merged */
            if (!dragState.range) return;
            var draggedPieces = getRangePieces(dragState.range, gridLayout, gridSettings);
            for (i = 0; i < draggedPieces.length; i++) drawBox(canvasGraphics, draggedPieces[i], colors.selected, false);
        });

        /* マウスの位置を pt に換算する / The pointer position in points */
        function getPointerPosition(mouseEvent) {
            return { x: (mouseEvent.clientX - view.left) / view.scale, y: (mouseEvent.clientY - view.top) / view.scale };
        }

        /* マウスの位置にある1セルを返す / The single cell under the pointer */
        function findCellAt(mouseEvent) {
            var gridSettings = readGridSettings();
            var gridLayout = readGridLayout();
            if (!gridLayout.cellSize) return null;
            var pointer = getPointerPosition(mouseEvent);
            return {
                row: getDivisionIndexAt(pointer.y - gridLayout.region.top, gridLayout.cellSize.height, gridSettings.rowGutter, gridSettings.rows),
                column: getDivisionIndexAt(pointer.x - gridLayout.region.left, gridLayout.cellSize.width, gridSettings.columnGutter, gridSettings.columns),
                rowSpan: 1,
                columnSpan: 1
            };
        }

        /* ドラッグの始点からいまの位置までの範囲に更新する。変わったら true / Update the dragged range; true when it changed */
        function updateDraggedRange(mouseEvent) {
            if (Math.abs(mouseEvent.clientX - dragState.startX) > CLICK_TOLERANCE
                || Math.abs(mouseEvent.clientY - dragState.startY) > CLICK_TOLERANCE) dragState.hasMoved = true;
            var currentCell = findCellAt(mouseEvent);
            if (!currentCell) return false;
            var gridSettings = readGridSettings();
            var newRange = expandRangeToMerges(uniteRanges(dragState.startCell, currentCell),
                getVisibleMerges(gridSettings.merges, gridSettings.rows, gridSettings.columns));
            /* 固定したセルにかかって1つの四角にならないときは、範囲を広げない / do not grow into a range that fixed cells would break up */
            if (newRange.rowSpan * newRange.columnSpan > 1 && getRangePieces(newRange, readGridLayout(), gridSettings).length !== 1) return false;
            var hasChanged = !dragState.range || serializeMerges([newRange]) !== serializeMerges([dragState.range]);
            dragState.range = newRange;
            return hasChanged;
        }

        cellCanvas.addEventListener("mousedown", function (mouseEvent) {
            dragState.startCell = null;
            dragState.range = null;
            var gridSettings = readGridSettings();
            var pointer = getPointerPosition(mouseEvent);
            var pressedBox = findBoxAt(collectBoxes(readGridLayout(), gridSettings.fixedBoxes), pointer.x, pointer.y);
            if (!pressedBox) return;
            if (mouseEvent.altKey || ScriptUI.environment.keyboardState.altKey) {
                onLocksChange(toggleLock(areaWidth, areaHeight, gridSettings, pressedBox));
                return;
            }
            /* 固定したセルは結合も解除もしない / fixed cells can be neither merged nor split */
            if (findBoxAt(gridSettings.fixedBoxes, pointer.x, pointer.y)) return;
            dragState.startCell = findCellAt(mouseEvent);
            dragState.startX = mouseEvent.clientX;
            dragState.startY = mouseEvent.clientY;
            dragState.hasMoved = false;
            updateDraggedRange(mouseEvent);
            redrawThumbnailCanvas(cellCanvas);
        });
        cellCanvas.addEventListener("mousemove", function (mouseEvent) {
            if (!dragState.startCell) return;
            /* 範囲が変わらない間は描き直さない（ちらつきを抑える） / skip redundant redraws to reduce flicker */
            if (updateDraggedRange(mouseEvent)) redrawThumbnailCanvas(cellCanvas);
        });
        cellCanvas.addEventListener("mouseup", function (mouseEvent) {
            if (!dragState.startCell) return;
            updateDraggedRange(mouseEvent);
            var gridSettings = readGridSettings();
            var droppedRange = dragState.range || dragState.startCell;
            var isClick = !dragState.hasMoved;
            dragState.startCell = null;
            dragState.range = null;

            var visibleMerges = getVisibleMerges(gridSettings.merges, gridSettings.rows, gridSettings.columns);
            var isSameAsMerge = false;
            for (var i = 0; i < visibleMerges.length; i++) {
                if (serializeMerges([visibleMerges[i]]) === serializeMerges([droppedRange])) isSameAsMerge = true;
            }
            var isSingleCell = droppedRange.rowSpan * droppedRange.columnSpan === 1;
            /* 1セルだけ、または結合済みのセルの中だけのドラッグでは何も変えない
               Nothing changes for a single cell, or for a drag that stays inside one merged cell */
            if (isSingleCell || (isSameAsMerge && !isClick)) {
                redrawThumbnailCanvas(cellCanvas);
                return;
            }
            var newMerges = removeMergesIn(gridSettings.merges, droppedRange);
            if (!isSameAsMerge) newMerges.push(droppedRange);
            onMergesChange(newMerges);
        });
        return cellCanvas;
    }

    // =========================================
    // ダイアログ / Dialog
    // =========================================

    /**
     * 共通の数値欄オプションに、欄ごとのオプションを重ねた数値欄を追加する。
     * 値を整えたあと（直接入力・∧∨・↑↓キー）に onValueChange を呼ぶ
     * @param {Group|Panel} parent - 追加先
     * @param {Object} baseOptions - 共通のオプション
     * @param {Object|null} fieldLabelEntry - 項目名の { ja, en }（項目名を付けないときは null）
     * @param {string} text - 初期値
     * @param {Function} onValueChange - 値が変わったときに、入力欄を渡して呼ぶ関数
     * @returns {EditText} 入力欄
     */
    function addGridField(parent, baseOptions, fieldLabelEntry, text, onValueChange) {
        var fieldOptions = {};
        for (var optionKey in baseOptions) fieldOptions[optionKey] = baseOptions[optionKey];
        if (fieldLabelEntry) {
            fieldOptions.label = labelText(fieldLabelEntry);
            fieldOptions.labelWidth = baseOptions.labelWidth || FIELD_LABEL_WIDTH[uiLang];
        }
        fieldOptions.text = text;
        fieldOptions.onStep = function () { onValueChange(numberInput); };
        var numberInput = addSteppedField(parent, fieldOptions);
        var normalizeValue = numberInput.onChange;
        numberInput.onChange = function () {
            normalizeValue();
            onValueChange(numberInput);
        };
        return numberInput;
    }

    /**
     * ダイアログを表示して、分割と結合の指定を受け取る
     * @param {Document} doc - 対象ドキュメント
     * @param {PageItem[]} targets - 選択しているオブジェクト（アートボードが対象なら空）
     * @param {number[]} areaBounds - 全体の範囲 [左, 上, 右, 下]（pt）
     * @returns {DrawSettings|null} 描く内容。キャンセル時は null
     */
    function showGridDialog(doc, targets, areaBounds) {
        var rulerUnit = getUnitInfo();
        var dialogState = getInitialDialogState(areaBounds, rulerUnit);
        var merges = parseMerges(dialogState.merges);
        var fixedBoxes = [];          /* ロックは記憶せず、開くたびに空から始める / locks are not remembered between runs */
        var isRemainderOnly = false;  /* 固定したセル以外だけを分割しているか / whether only the area outside the fixed cells is split */
        var gridLayout = null;
        var appliedCounts = dialogState.rows + "|" + dialogState.columns;
        var appliedSpacings = null;   /* 間隔とマージン。欄を作ったあとに入れる / gaps and margins, set once the fields exist */
        var gridPreview = createGridPreview(targets, areaBounds);

        var gridDialog = new Window("dialog", getLabel(LABELS.dialog.title));
        setupWindow(gridDialog);

        /* 左に模式図、右に設定 / Schematic on the left, settings on the right */
        var columnsRowGroup = gridDialog.add("group");
        columnsRowGroup.orientation = "row";
        columnsRowGroup.alignChildren = ["fill", "top"];
        columnsRowGroup.spacing = COLUMN_SPACING;
        var schematicColumnGroup = columnsRowGroup.add("group");
        schematicColumnGroup.orientation = "column";
        schematicColumnGroup.alignChildren = ["left", "top"];
        var settingsColumnGroup = columnsRowGroup.add("group");
        settingsColumnGroup.orientation = "column";
        settingsColumnGroup.alignChildren = ["fill", "top"];
        var settingsTabs = settingsColumnGroup.add("tabbedpanel");
        settingsTabs.alignChildren = ["fill", "top"];
        var gridTab = settingsTabs.add("tab", undefined, getLabel(LABELS.tab.grid));
        setupTab(gridTab, WINDOW_SPACING);
        var marginTab = settingsTabs.add("tab", undefined, getLabel(LABELS.tab.margin));
        setupTab(marginTab, WINDOW_SPACING);
        settingsTabs.selection = gridTab;

        var cellCanvas = addCellCanvas(schematicColumnGroup, areaBounds, readGridSettings, function () { return gridLayout; }, function (newMerges) {
            merges = newMerges;
            refreshResult();
        }, function (newFixedBoxes) {
            /* ロックがないときは角丸の設定を写し、ロックしただけでは見た目が変わらないようにする
               Without locks, mirror the corner setting so that locking alone never changes the look */
            if (getLockedBoxes(fixedBoxes).length === 0) cbRoundLocked.value = cbRoundCorners.value;
            fixedBoxes = newFixedBoxes;
            /* 角丸の扱いが違えば、アートボード上の見た目も変わる / the artwork changes too when the corner settings differ */
            if (cbRoundLocked.value !== cbRoundCorners.value) {
                refreshResult();
                return;
            }
            updateLayout();
            refreshSchematic();
        });
        var hintText = schematicColumnGroup.add("statictext", undefined, getLabel(LABELS.message.howToMerge));
        hintText.preferredSize.width = CANVAS_SIZE[0];
        schematicColumnGroup.add("statictext", undefined, getLabel(LABELS.message.howToLock));
        var btnResplit = schematicColumnGroup.add("button", undefined, getLabel(LABELS.button.resplit));
        btnResplit.helpTip = getLabel(LABELS.tooltip.resplit);

        /* 行と列。2行の右に連動アイコン / Rows and columns, with the link icon to the right of the two rows */
        var gridSizePanel = gridTab.add("panel", undefined, getLabel(LABELS.panel.gridSize));
        setupPanel(gridSizePanel);
        gridSizePanel.alignChildren = ["left", "top"];
        var countFieldOptions = { characters: GRID_INPUT_CHARS, step: 1, min: 1, max: MAX_DIVISIONS, integer: true };
        var countRowGroup = gridSizePanel.add("group");
        setupRow(countRowGroup);
        var countFieldsGroup = countRowGroup.add("group");
        countFieldsGroup.orientation = "column";
        countFieldsGroup.alignChildren = ["left", "top"];
        var rowsInput = addGridField(countFieldsGroup, countFieldOptions, LABELS.fieldLabel.rows, dialogState.rows, applyCountChange);
        var columnsInput = addGridField(countFieldsGroup, countFieldOptions, LABELS.fieldLabel.columns, dialogState.columns, applyCountChange);
        var countLinkToggle = addLinkToggle(countRowGroup, dialogState.linkCounts, function () { applyCountChange(rowsInput); });
        countLinkToggle.helpTip = getLabel(LABELS.tooltip.linkCounts);

        /* 間隔。2行の右に連動アイコン / Gaps, with the link icon to the right of the two rows */
        var gutterPanel = gridTab.add("panel", undefined, getLabel(LABELS.panel.gutter));
        setupPanel(gutterPanel);
        gutterPanel.alignChildren = ["left", "top"];
        var lengthFieldOptions = { characters: LENGTH_INPUT_CHARS, step: 1, min: 0, unit: " " + rulerUnit.label };
        var gutterRowGroup = gutterPanel.add("group");
        setupRow(gutterRowGroup);
        var gutterFieldsGroup = gutterRowGroup.add("group");
        gutterFieldsGroup.orientation = "column";
        gutterFieldsGroup.alignChildren = ["left", "top"];
        var rowGutterInput = addGridField(gutterFieldsGroup, lengthFieldOptions, LABELS.fieldLabel.rowGutter, dialogState.rowGutter, applyGutterChange);
        var columnGutterInput = addGridField(gutterFieldsGroup, lengthFieldOptions, LABELS.fieldLabel.columnGutter, dialogState.columnGutter, applyGutterChange);
        var gutterLinkToggle = addLinkToggle(gutterRowGroup, dialogState.linkGutters, function () { applyGutterChange(rowGutterInput); });
        gutterLinkToggle.helpTip = getLabel(LABELS.tooltip.linkGutters);

        /* マージン。上下左右の中央に連動アイコン / Margins, with the link icon in the middle of the four sides */
        var marginGroup = marginTab.add("group");
        marginGroup.orientation = "column";
        marginGroup.alignChildren = ["center", "top"];
        marginGroup.spacing = PANEL_SPACING;
        var marginFieldOptions = { characters: MARGIN_INPUT_CHARS, labelWidth: MARGIN_LABEL_WIDTH[uiLang], step: 1, min: 0, unit: lengthFieldOptions.unit };
        var marginTopInput = addGridField(addMarginRow(0), marginFieldOptions, LABELS.fieldLabel.marginTop, dialogState.marginTop, applyMarginChange);
        var marginMiddleRow = addMarginRow(MARGIN_COLUMN_SPACING);
        var marginLeftInput = addGridField(marginMiddleRow, marginFieldOptions, LABELS.fieldLabel.marginLeft, dialogState.marginLeft, applyMarginChange);
        var marginLinkToggle = addLinkToggle(marginMiddleRow, dialogState.linkMargins, function () { applyMarginChange(marginTopInput); });
        marginLinkToggle.helpTip = getLabel(LABELS.tooltip.linkMargins);
        var marginRightInput = addGridField(marginMiddleRow, marginFieldOptions, LABELS.fieldLabel.marginRight, dialogState.marginRight, applyMarginChange);
        var marginBottomInput = addGridField(addMarginRow(0), marginFieldOptions, LABELS.fieldLabel.marginBottom, dialogState.marginBottom, applyMarginChange);

        /* 分割する範囲と、マージンを除いた有効サイズ（表示のみ） / The area to split and the size inside the margins, display only */
        var sizeGroup = marginTab.add("group");
        sizeGroup.orientation = "column";
        sizeGroup.alignChildren = ["left", "top"];
        sizeGroup.spacing = SIZE_ROW_SPACING;
        var areaSizeText = addSizeRow(targets.length > 0 ? LABELS.fieldLabel.objectSize : LABELS.fieldLabel.artboardSize, LABELS.tooltip.areaSize);
        var effectiveSizeText = addSizeRow(LABELS.fieldLabel.effectiveSize, LABELS.tooltip.effectiveSize);
        updateSizeTexts();
        appliedSpacings = readSpacingTexts();

        /* ［マージン］タブに中央寄せの1段を追加する / Add a centered row to the Margins tab */
        function addMarginRow(spacing) {
            var marginRow = marginGroup.add("group");
            setupRow(marginRow, "center", spacing);
            return marginRow;
        }

        /* オプション / Options */
        var optionsPanel = gridTab.add("panel", undefined, getLabel(LABELS.panel.options));
        setupPanel(optionsPanel);
        optionsPanel.alignChildren = ["left", "top"];
        var cornerRowGroup = optionsPanel.add("group");
        setupRow(cornerRowGroup, "left", 6);
        var cbRoundCorners = cornerRowGroup.add("checkbox", undefined, getLabel(LABELS.checkbox.roundCorners));
        cbRoundCorners.value = dialogState.roundCorners;
        cbRoundCorners.helpTip = getLabel(LABELS.tooltip.roundCorners);
        var cornerRadiusInput = addGridField(cornerRowGroup, lengthFieldOptions, null, dialogState.cornerRadius, refreshResult);
        cornerRadiusInput.helpTip = getLabel(LABELS.tooltip.cornerRadius);
        setSteppedFieldEnabled(cornerRadiusInput, cbRoundCorners.value);
        var cbRoundLocked = optionsPanel.add("checkbox", undefined, getLabel(LABELS.checkbox.roundLockedCorners));
        cbRoundLocked.value = cbRoundCorners.value;
        cbRoundLocked.enabled = false; /* ロックしたセルができるまでは使わない / unused until a cell is locked */
        cbRoundLocked.helpTip = getLabel(LABELS.tooltip.roundLockedCorners);
        var cbKeepOriginal = optionsPanel.add("checkbox", undefined, getLabel(LABELS.checkbox.keepOriginal));
        /* 画像・テキスト・グループは、うっかり消さないよう残すのを初期値にする / keep images, text and groups by default so they are not lost */
        cbKeepOriginal.value = !isAllPaths(targets);
        cbKeepOriginal.enabled = targets.length > 0; /* アートボードが対象のときは、残すものがない / nothing to keep when splitting the artboard */
        cbKeepOriginal.helpTip = getLabel(LABELS.tooltip.keepOriginal);

        /* ガイド / Guides */
        var guidePanel = gridTab.add("panel", undefined, getLabel(LABELS.panel.guides));
        setupPanel(guidePanel);
        guidePanel.alignChildren = ["left", "top"];
        var cbAddGuides = guidePanel.add("checkbox", undefined, getLabel(LABELS.checkbox.addGuides));
        cbAddGuides.value = dialogState.addGuides;
        cbAddGuides.helpTip = getLabel(LABELS.tooltip.addGuides);
        var guideFieldOptions = { characters: MARGIN_INPUT_CHARS, labelWidth: GUIDE_LABEL_WIDTH[uiLang], step: 1, min: 0, unit: lengthFieldOptions.unit };
        var guideExtensionInput = addGridField(guidePanel, guideFieldOptions, LABELS.fieldLabel.guideExtension, dialogState.guideExtension, refreshResult);
        guideExtensionInput.helpTip = getLabel(LABELS.tooltip.guideExtension);
        setSteppedFieldEnabled(guideExtensionInput, cbAddGuides.value);

        var buttonRow = addButtonRow(gridDialog);
        var cbPreview = buttonRow.leftGroup.add("checkbox", undefined, getLabel(LABELS.checkbox.preview));
        cbPreview.value = dialogState.preview;
        cbPreview.helpTip = getLabel(LABELS.tooltip.preview);
        buttonRow.rightGroup.add("button", undefined, getLabel(LABELS.button.cancel), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel(LABELS.button.ok), { name: "ok" });

        /* 入力欄から、分割と結合の指定を読む / Read the settings from the controls */
        function readGridSettings() {
            return {
                rows: parseInt(rowsInput.text, 10),
                columns: parseInt(columnsInput.text, 10),
                rowGutter: unitToPt(parseFloat(rowGutterInput.text), rulerUnit),
                columnGutter: unitToPt(parseFloat(columnGutterInput.text), rulerUnit),
                margins: {
                    top: unitToPt(parseFloat(marginTopInput.text), rulerUnit),
                    bottom: unitToPt(parseFloat(marginBottomInput.text), rulerUnit),
                    left: unitToPt(parseFloat(marginLeftInput.text), rulerUnit),
                    right: unitToPt(parseFloat(marginRightInput.text), rulerUnit)
                },
                keepOriginal: cbKeepOriginal.value,
                merges: merges,
                fixedBoxes: fixedBoxes,
                isRemainderOnly: isRemainderOnly
            };
        }

        /* 割り付けを計算し直す / Recompute the layout */
        function updateLayout() {
            gridLayout = computeLayout(areaBounds[2] - areaBounds[0], areaBounds[1] - areaBounds[3], readGridSettings());
        }

        /* ロックしたセルを残し、それ以外の範囲を1つの図形として分割する状態にする
           Keep the locked cells and treat everything else as one shape to split */
        function splitRemainder() {
            fixedBoxes = getLockedBoxes(fixedBoxes);
            isRemainderOnly = fixedBoxes.length > 0;
            merges = [];
        }

        /* 間隔とマージンの欄の値を、変わったかどうかを比べるためにつなげる / Join the gap and margin values to detect changes */
        function readSpacingTexts() {
            return [rowGutterInput.text, columnGutterInput.text, marginTopInput.text, marginBottomInput.text, marginLeftInput.text, marginRightInput.text].join("|");
        }

        /* 固定したセルがあるときに行・列・間隔・マージンを変えたら、残りの範囲だけを分割し直す
           When rows, columns, gaps or margins change while cells are fixed, re-split only the rest */
        function applyFieldChanges() {
            var counts = rowsInput.text + "|" + columnsInput.text;
            var spacings = readSpacingTexts();
            var hasUnlockedBox = getLockedBoxes(fixedBoxes).length < fixedBoxes.length;
            var needsSplit = counts !== appliedCounts
                || (spacings !== appliedSpacings && (!isRemainderOnly || hasUnlockedBox));
            if (needsSplit && (fixedBoxes.length > 0 || isRemainderOnly)) splitRemainder();
            appliedCounts = counts;
            appliedSpacings = spacings;
        }

        /* 模式図・案内・ボタンを、いまの割り付けに合わせる / Bring the schematic, hint and buttons in line with the current layout */
        function refreshSchematic() {
            hintText.text = getLabel(gridLayout.canSplit ? LABELS.message.howToMerge : LABELS.message.tooNarrow);
            btnOK.enabled = gridLayout.canSplit;
            /* 半径は、どちらかの角丸がオンのときだけ使う / the radius is used while either corner option is on */
            var hasLockedBox = getLockedBoxes(fixedBoxes).length > 0;
            var usesRadius = cbRoundCorners.value || (hasLockedBox && cbRoundLocked.value);
            cbRoundLocked.enabled = hasLockedBox;
            if (cornerRadiusInput.enabled !== usesRadius) setSteppedFieldEnabled(cornerRadiusInput, usesRadius);
            /* 分割し直すと変わるものがあるときだけ押せる / enabled only when re-splitting would change something */
            btnResplit.enabled = merges.length > 0 || (fixedBoxes.length > 0 && !isRemainderOnly)
                || getLockedBoxes(fixedBoxes).length < fixedBoxes.length;
            redrawThumbnailCanvas(cellCanvas);
        }

        /* 模式図に加えて、アートボード上のプレビューも合わせる / Update the artboard preview as well as the schematic */
        function refreshResult() {
            applyFieldChanges();
            updateLayout();
            refreshSchematic();
            if (cbPreview.value && gridLayout.canSplit) {
                gridPreview.show(collectDrawSettings());
            } else {
                gridPreview.clear();
            }
        }

        /* 連動中なら、変えた欄の値をもう片方へ写してから反映する / When linked, copy the edited value to the other field first */
        function applyCountChange(editedInput) {
            if (countLinkToggle.value) {
                var otherInput = (editedInput === rowsInput) ? columnsInput : rowsInput;
                otherInput.text = editedInput.text;
            }
            refreshResult();
        }

        /* 間隔も同じように反映する / Do the same for the gaps */
        function applyGutterChange(editedInput) {
            if (gutterLinkToggle.value) {
                var otherInput = (editedInput === rowGutterInput) ? columnGutterInput : rowGutterInput;
                otherInput.text = editedInput.text;
            }
            refreshResult();
        }

        /* 連動中なら、変えたマージンをほかの3辺へ写してから反映する / When linked, copy the edited margin to the other three sides first */
        function applyMarginChange(editedInput) {
            if (marginLinkToggle.value) {
                var marginText = editedInput.text;
                marginTopInput.text = marginText;
                marginBottomInput.text = marginText;
                marginLeftInput.text = marginText;
                marginRightInput.text = marginText;
            }
            updateSizeTexts();
            refreshResult();
        }

        /* サイズの1行（項目名と値）を追加し、値の欄を返す / Add one size row and return its value text */
        function addSizeRow(labelEntry, tooltipEntry) {
            var sizeRow = sizeGroup.add("group");
            setupRow(sizeRow, "left", 6);
            var sizeLabel = sizeRow.add("statictext", undefined, labelText(labelEntry));
            sizeLabel.preferredSize.width = SIZE_LABEL_WIDTH[uiLang];
            sizeLabel.justify = "right";
            var sizeText = sizeRow.add("statictext", undefined, "");
            sizeText.preferredSize.width = SIZE_VALUE_WIDTH;
            sizeLabel.helpTip = sizeText.helpTip = getLabel(tooltipEntry);
            return sizeText;
        }

        /* 幅と高さを「210 × 297 mm」の形にする / Format a width and height as "210 x 297 mm" */
        function formatSize(width, height) {
            return formatSteppedValue(width, { min: 0 }) + " × " + formatSteppedValue(height, { min: 0 }) + " " + rulerUnit.label;
        }

        /* サイズの表示を、いまのマージンに合わせる / Bring the displayed sizes in line with the current margins */
        function updateSizeTexts() {
            var areaWidth = ptToUnit(areaBounds[2] - areaBounds[0], rulerUnit);
            var areaHeight = ptToUnit(areaBounds[1] - areaBounds[3], rulerUnit);
            areaSizeText.text = formatSize(areaWidth, areaHeight);
            effectiveSizeText.text = formatSize(
                areaWidth - parseFloat(marginLeftInput.text) - parseFloat(marginRightInput.text),
                areaHeight - parseFloat(marginTopInput.text) - parseFloat(marginBottomInput.text)
            );
        }

        /* アートボードに描くための情報をまとめる / Collect what is needed to draw on the artboard */
        function collectDrawSettings() {
            var cornerRadius = unitToPt(parseFloat(cornerRadiusInput.text), rulerUnit);
            return {
                boxes: collectBoxes(gridLayout, fixedBoxes),
                cornerRadius: cbRoundCorners.value ? cornerRadius : 0,
                lockedCornerRadius: cbRoundLocked.value ? cornerRadius : 0,
                keepOriginal: cbKeepOriginal.value,
                guidePositions: cbAddGuides.value ? computeGuidePositions(gridLayout, readGridSettings()) : null,
                guideExtension: unitToPt(parseFloat(guideExtensionInput.text), rulerUnit)
            };
        }

        cbAddGuides.onClick = function () {
            setSteppedFieldEnabled(guideExtensionInput, cbAddGuides.value);
            refreshResult();
        };
        btnResplit.onClick = function () {
            splitRemainder();
            refreshResult();
        };
        cbRoundCorners.onClick = function () {
            if (getLockedBoxes(fixedBoxes).length === 0) cbRoundLocked.value = cbRoundCorners.value;
            refreshResult();
        };
        cbRoundLocked.onClick = refreshResult;
        cbKeepOriginal.onClick = refreshResult;
        cbPreview.onClick = refreshResult;
        gridDialog.onShow = refreshResult;
        updateLayout();

        alignRightOnlyButtonRow(buttonRow);
        addVersionFooter(gridDialog);
        prepareDialogWindow(gridDialog, SCRIPT_NAME);
        var dialogResult = gridDialog.show();
        gridPreview.clear();
        if (dialogResult !== 1) return null;

        applyFieldChanges();
        updateLayout();
        if (!gridLayout.canSplit) return null;
        settingsStore.save({
            rows: rowsInput.text,
            columns: columnsInput.text,
            rowGutter: rowGutterInput.text,
            columnGutter: columnGutterInput.text,
            linkCounts: countLinkToggle.value,
            linkGutters: gutterLinkToggle.value,
            addGuides: cbAddGuides.value,
            guideExtension: guideExtensionInput.text,
            marginTop: marginTopInput.text,
            marginBottom: marginBottomInput.text,
            marginLeft: marginLeftInput.text,
            marginRight: marginRightInput.text,
            linkMargins: marginLinkToggle.value,
            roundCorners: cbRoundCorners.value,
            cornerRadius: cornerRadiusInput.text,
            preview: cbPreview.value,
            /* 残りの範囲だけの結合は、次の図形には当てはまらない / merges within the remainder do not fit the next object */
            merges: fixedBoxes.length > 0 ? "" : serializeMerges(merges),
            unitLabel: rulerUnit.label
        });
        return collectDrawSettings();
    }

    // =========================================
    // プレビュー / Preview
    // =========================================

    /**
     * アートボード上に結果を見せ、元のオブジェクトを一時的に隠すプレビューを作る
     * @param {PageItem[]} targets - 選択しているオブジェクト（アートボードが対象なら空）
     * @param {number[]} areaBounds - 全体の範囲 [左, 上, 右, 下]（pt）
     * @returns {{show: Function, clear: Function}} show(drawSettings) で作り直し、clear() で消す
     */
    function createGridPreview(targets, areaBounds) {
        var previewItems = [];
        var hiddenItems = [];

        /* 画面を更新せずに片付ける / Clean up without redrawing */
        function removePreview() {
            for (var i = 0; i < previewItems.length; i++) previewItems[i].remove();
            for (var j = 0; j < hiddenItems.length; j++) hiddenItems[j].hidden = false;
            previewItems = [];
            hiddenItems = [];
        }

        return {
            show: function (drawSettings) {
                removePreview();
                previewItems = drawCells(targets, areaBounds, drawSettings).concat(drawGuides(targets, areaBounds, drawSettings));
                if (!drawSettings.keepOriginal) {
                    for (var i = 0; i < targets.length; i++) {
                        targets[i].hidden = true;
                        hiddenItems.push(targets[i]);
                    }
                }
                app.redraw();
            },
            clear: function () {
                if (previewItems.length === 0 && hiddenItems.length === 0) return;
                removePreview();
                app.redraw();
            }
        };
    }

    // =========================================
    // セルの作成 / Drawing the cells
    // =========================================

    /**
     * すべてパスか複合パスかを判定する
     * @param {PageItem[]} items - オブジェクト
     * @returns {boolean} すべてパスか複合パスなら true
     */
    function isAllPaths(items) {
        for (var i = 0; i < items.length; i++) {
            if (items[i].typename !== "PathItem" && items[i].typename !== "CompoundPathItem") return false;
        }
        return true;
    }

    /**
     * 塗り・線を引き継ぐ元になるパスを探す（最前面から、塗りか線のあるもの）
     * @param {PageItem[]} items - オブジェクト
     * @returns {PathItem|null} 見つからなければ null
     */
    function findPaintSource(items) {
        for (var i = 0; i < items.length; i++) {
            var pathItem = items[i];
            if (pathItem.typename === "CompoundPathItem" && pathItem.pathItems.length > 0) pathItem = pathItem.pathItems[0];
            if (pathItem.typename === "PathItem" && (pathItem.filled || pathItem.stroked)) return pathItem;
        }
        return null;
    }

    /**
     * 引き継ぐ塗り・線がないときの塗りの色を、ドキュメントのカラーモードに合わせて作る
     * @returns {Color} グレーの色
     */
    function createFallbackFillColor() {
        var fillColor;
        if (app.activeDocument.documentColorSpace === DocumentColorSpace.CMYK) {
            fillColor = new CMYKColor();
            fillColor.cyan = 0;
            fillColor.magenta = 0;
            fillColor.yellow = 0;
            fillColor.black = FALLBACK_FILL_GRAY;
            return fillColor;
        }
        var channelValue = Math.round(255 * (100 - FALLBACK_FILL_GRAY) / 100);
        fillColor = new RGBColor();
        fillColor.red = channelValue;
        fillColor.green = channelValue;
        fillColor.blue = channelValue;
        return fillColor;
    }

    /**
     * セルに塗り・線・不透明度を付ける
     * @param {PathItem} cellPath - セルのパス
     * @param {PathItem|null} paintSource - 引き継ぐ元のパス
     * @returns {void}
     */
    function applyPaint(cellPath, paintSource) {
        if (!paintSource) {
            cellPath.filled = true;
            cellPath.fillColor = createFallbackFillColor();
            cellPath.stroked = false;
            return;
        }
        cellPath.filled = paintSource.filled;
        if (paintSource.filled) cellPath.fillColor = paintSource.fillColor;
        cellPath.stroked = paintSource.stroked;
        if (paintSource.stroked) {
            cellPath.strokeColor = paintSource.strokeColor;
            cellPath.strokeWidth = paintSource.strokeWidth;
            cellPath.strokeDashes = paintSource.strokeDashes;
            cellPath.strokeCap = paintSource.strokeCap;
            cellPath.strokeJoin = paintSource.strokeJoin;
        }
        cellPath.opacity = paintSource.opacity;
        cellPath.blendingMode = paintSource.blendingMode;
    }

    /**
     * ［角を丸くする］効果を付ける。パスは直角のままなので、半径はアピアランスパネルで変えられる
     * @param {PathItem} cellPath - セルのパス
     * @param {number} radius - 半径（pt）
     * @returns {void}
     */
    function applyRoundCorners(cellPath, radius) {
        cellPath.applyEffect('<LiveEffect name="Adobe Round Corners"><Dict data="R radius ' + radius + ' "/></LiveEffect>');
    }

    /**
     * @typedef {Object} DrawSettings
     * @property {Object[]} boxes - セルの矩形（pt、全体の左上が原点で下向きが正）
     * @property {number} cornerRadius - 角丸の半径（pt）。0なら直角
     * @property {number} lockedCornerRadius - ロックしたセルの角丸の半径（pt）。0なら直角
     * @property {boolean} keepOriginal - 元のオブジェクトを残すか
     * @property {{xs: number[], ys: number[]}|null} guidePositions - ガイドの位置（pt、全体の左上が原点で下向きが正）。引かないときは null
     * @property {number} guideExtension - ガイドを全体の範囲の外側へ伸ばす距離（pt）
     */

    /**
     * セルを、いちばん前面の対象のすぐ前面に描く。対象がなければ、選択中のレイヤーの最前面に描く
     * @param {PageItem[]} targets - 選択しているオブジェクト（前面から。アートボードが対象なら空）
     * @param {number[]} areaBounds - 全体の範囲 [左, 上, 右, 下]（pt）
     * @param {DrawSettings} drawSettings - 描く内容
     * @returns {PathItem[]} 作ったセル
     */
    function drawCells(targets, areaBounds, drawSettings) {
        var cellPaths = [];
        var paintSource = findPaintSource(targets);
        for (var i = 0; i < drawSettings.boxes.length; i++) {
            var cellBox = drawSettings.boxes[i];
            var left = areaBounds[0] + cellBox.left;
            var top = areaBounds[1] - cellBox.top;
            var requestedRadius = cellBox.isLocked ? drawSettings.lockedCornerRadius : drawSettings.cornerRadius;
            var radius = Math.min(requestedRadius, cellBox.width / 2, cellBox.height / 2);
            var layerPaths = getTargetLayer(targets).pathItems;
            var cellPath = layerPaths.rectangle(top, left, cellBox.width, cellBox.height);
            applyPaint(cellPath, paintSource);
            if (radius > 0) applyRoundCorners(cellPath, radius);
            if (targets.length > 0) cellPath.move(targets[0], ElementPlacement.PLACEBEFORE);
            cellPaths.push(cellPath);
        }
        return cellPaths;
    }

    /**
     * ガイドを、セルと同じレイヤーに引く
     * @param {PageItem[]} targets - 選択しているオブジェクト（アートボードが対象なら空）
     * @param {number[]} areaBounds - 全体の範囲 [左, 上, 右, 下]（pt）
     * @param {DrawSettings} drawSettings - 描く内容
     * @returns {PathItem[]} 引いたガイド
     */
    function drawGuides(targets, areaBounds, drawSettings) {
        var guides = [];
        if (!drawSettings.guidePositions) return guides;
        var layer = getTargetLayer(targets);
        var extension = drawSettings.guideExtension;
        var xs = drawSettings.guidePositions.xs, ys = drawSettings.guidePositions.ys;
        for (var i = 0; i < xs.length; i++) {
            var lineX = areaBounds[0] + xs[i];
            guides.push(addGuideLine(layer, [lineX, areaBounds[1] + extension], [lineX, areaBounds[3] - extension]));
        }
        for (var j = 0; j < ys.length; j++) {
            var lineY = areaBounds[1] - ys[j];
            guides.push(addGuideLine(layer, [areaBounds[0] - extension, lineY], [areaBounds[2] + extension, lineY]));
        }
        return guides;
    }

    /**
     * ガイドを1本追加する（塗り・線なしのパスをガイドにする）
     * @param {Layer} layer - 追加先のレイヤー
     * @param {number[]} startPoint - 始点 [x, y]
     * @param {number[]} endPoint - 終点 [x, y]
     * @returns {PathItem} 追加したガイド
     */
    function addGuideLine(layer, startPoint, endPoint) {
        var guideLine = layer.pathItems.add();
        guideLine.setEntirePath([startPoint, endPoint]);
        guideLine.stroked = false;
        guideLine.filled = false;
        guideLine.guides = true;
        return guideLine;
    }

    // =========================================
    // ヒストリー汚染対策 / Undo history cleanup
    // =========================================

    /* プレビューの描き直しごとに取り消しの履歴が増える。ダイアログを開く前に目印を置き、
       閉じたら目印が消えるまで取り消して、プレビューの履歴を残さない
       Every preview redraw adds an undo step. Place a marker before the dialog and undo until it is gone */
    var HISTORY_MARKER_NAME = "__BentoGridMaker_HistoryMarker__";
    var MAX_ROLLBACK_UNDOS = 5000; /* 取り消しの上限（無限ループ防止）/ cap on undos to avoid an endless loop */

    /**
     * 取り消しの目印になる非表示のパスを置く。前後で redraw して、目印だけで1段の履歴にする。
     * @param {Layer} layer - 目印を置くレイヤー（対象と同じ、ロックされていないレイヤー）
     * @returns {void}
     */
    function placeHistoryMarker(layer) {
        app.redraw();
        var historyMarker = layer.pathItems.add();
        historyMarker.name = HISTORY_MARKER_NAME;
        historyMarker.hidden = true;
        app.redraw();
    }

    /**
     * 目印がドキュメントに残っているかを判定する。
     * @param {Document} doc - 対象ドキュメント
     * @returns {boolean} 残っていれば true
     */
    function hasHistoryMarker(doc) {
        /* getByName は見つからないと例外になる / getByName throws when nothing matches */
        try {
            doc.pageItems.getByName(HISTORY_MARKER_NAME);
            return true;
        } catch (e) {
            return false;
        }
    }

    /**
     * 目印が消えるまで取り消し、ダイアログを開く前の状態と履歴に戻す。
     * 取り消しきれなかったときは、目印だけ直接削除する。
     * @param {Document} doc - 対象ドキュメント
     * @returns {void}
     */
    function rollbackToHistoryMarker(doc) {
        for (var i = 0; i < MAX_ROLLBACK_UNDOS && hasHistoryMarker(doc); i++) {
            /* 取り消す履歴が尽きると例外になる / app.undo() throws when the history runs out */
            try {
                app.undo();
            } catch (e) {
                break;
            }
        }
        if (hasHistoryMarker(doc)) doc.pageItems.getByName(HISTORY_MARKER_NAME).remove();
        app.redraw();
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 選択から対象のオブジェクトを取り出す（ガイドは除く）
     * @param {Document} doc - 対象ドキュメント
     * @returns {PageItem[]} 対象（前面から）
     */
    function collectTargets(doc) {
        var targets = [];
        var selectedItems = collectSelectionItems(doc.selection, { accept: function () { return true; } }); /* グループはまとめて1つと見なす / a group counts as one object */
        for (var i = 0; i < selectedItems.length; i++) {
            if (selectedItems[i].typename === "PathItem" && selectedItems[i].guides) continue;
            targets.push(selectedItems[i]);
        }
        return targets;
    }

    /**
     * 何も選択していないかを判定する（文字の編集中は、選択ありとみなす）
     * @param {Document} doc - 対象ドキュメント
     * @returns {boolean} 何も選択していなければ true
     */
    function isSelectionEmpty(doc) {
        var currentSelection = doc.selection;
        return !currentSelection || (!currentSelection.typename && currentSelection.length === 0);
    }

    /**
     * セルを作るレイヤーを返す
     * @param {PageItem[]} targets - 選択しているオブジェクト（アートボードが対象なら空）
     * @returns {Layer} いちばん前面の対象のレイヤー。対象がなければ選択中のレイヤー
     */
    function getTargetLayer(targets) {
        return targets.length > 0 ? targets[0].layer : app.activeDocument.activeLayer;
    }

    /**
     * レイヤーに描けるかを、親のレイヤーまでたどって判定する
     * @param {Layer} layer - レイヤー
     * @returns {boolean} ロックも非表示もされていなければ true
     */
    function isLayerEditable(layer) {
        for (var current = layer; current && current.typename === "Layer"; current = current.parent) {
            if (current.locked || !current.visible) return false;
        }
        return true;
    }

    /**
     * ダイアログで指定を受け取り、セルを作る
     * @param {Document} doc - 対象ドキュメント
     * @param {PageItem[]} targets - 選択しているオブジェクト（アートボードが対象なら空）
     * @param {number[]} areaBounds - 全体の範囲 [左, 上, 右, 下]（pt）
     * @returns {void}
     */
    function makeBentoGrid(doc, targets, areaBounds) {
        placeHistoryMarker(getTargetLayer(targets));
        var drawSettings = null;
        try {
            drawSettings = showGridDialog(doc, targets, areaBounds);
        } finally {
            rollbackToHistoryMarker(doc);
        }
        if (!drawSettings) return;

        /* 取り消しで古い参照が使えなくなることがあるので、戻った選択から取り直す
           Undo can invalidate old references, so re-collect the targets from the restored selection */
        var currentTargets = collectTargets(doc);
        if (currentTargets.length > 0) targets = currentTargets;

        var cellPaths = drawCells(targets, areaBounds, drawSettings);
        drawGuides(targets, areaBounds, drawSettings);
        if (!drawSettings.keepOriginal) {
            for (var i = 0; i < targets.length; i++) targets[i].remove();
        }
        doc.selection = null;
        for (var j = 0; j < cellPaths.length; j++) cellPaths[j].selected = true;
    }

    /**
     * 対象を確かめ、境界線を隠した状態で実行する
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel(LABELS.alert.noDocument));
            return;
        }
        var doc = app.activeDocument;
        var targets = collectTargets(doc);
        var areaBounds = null;
        if (targets.length > 0) {
            areaBounds = getClipAwareUnionBounds(targets, false);
        } else if (isSelectionEmpty(doc)) {
            /* 何も選択していなければ、現在のアートボードを対象にする / with nothing selected, use the active artboard */
            if (!isLayerEditable(doc.activeLayer)) {
                alert(getLabel(LABELS.alert.lockedLayer));
                return;
            }
            areaBounds = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
        }
        /* 幅か高さのないもの（直線など）は分割できない / nothing to split when the area has no width or height */
        if (!areaBounds || areaBounds[2] - areaBounds[0] <= 0 || areaBounds[1] - areaBounds[3] <= 0) {
            alert(getLabel(LABELS.alert.noSelection));
            return;
        }

        /* ［境界線を隠す］はトグルなので、キャンセルや例外でも必ずもう一度実行して戻す
           Hide Edges is a toggle, so run it again on every exit, including cancel and errors */
        app.executeMenuCommand("edge");
        try {
            makeBentoGrid(doc, targets, areaBounds);
        } catch (e) {
            alert(getLabel(LABELS.alert.failed) + e);
        } finally {
            app.executeMenuCommand("edge");
        }
    }

    main();

})();
