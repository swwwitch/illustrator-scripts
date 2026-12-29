#target illustrator
#targetengine "ArrangeLikeTableCellsEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.ArrangeLikeTableCells
Meta-Default-language=ja
Name=罫線で区切った表を整え、テキストをセルの中央に配置
Name[en]=Tidy up a ruled table and center texts in its cells
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.10.5
Release-Date=2026-10-20
Tags=table,表
X-com.swwwitch-Script-Name=ArrangeLikeTableCells
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ArrangeLikeTableCells.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ArrangeLikeTableCells.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n22aa0e767930
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/table/ArrangeLikeTableCells.jsx
Description-BEGIN
[ja]
外枠と罫線で区切った表で、外枠の大きさ・罫線の間隔・線幅を整え、各テキストをセルの中央に配置します（天地は欧文のベースラインをそろえる）。テキストだけ、縦罫だけ・横罫だけ、または縦罫と横罫1本（横罫と縦罫1本）だけを選択したときは、足りない外枠と罫線を作ります。
[en]
In a table drawn with an outer frame and rules, adjusts the frame size, the rule spacing and the stroke weights, then centers each text in its cell, keeping Latin baselines aligned. With only texts, only vertical or horizontal rules, or rules crossed by a single rule in the other direction selected, it draws the missing frame and rules.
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
    "Version": "1.10.5",
    "Name": "罫線で区切った表を整え、テキストをセルの中央に配置",
    "X-com.swwwitch-Script-Name": "ArrangeLikeTableCells",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ArrangeLikeTableCells.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ArrangeLikeTableCells.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n22aa0e767930",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/table/ArrangeLikeTableCells.jsx"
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

    /*
        ［縦罫の間隔］［横罫の間隔］の初期値 / Initial value of "Vertical / Horizontal rule spacing"
        "even"    : 罫線を等間隔に並べる
                    Space the rules evenly.
        "content" : セルの大きさをテキストに合わせ、テキストの両側の余白をそろえる（テキストが無ければ "even"）
                    Size each cell to its texts, with equal space around them ("even" without texts).
        "keep"    : 罫線を動かさない
                    Leave the rules where they are.
    */
    var RULE_SPACING_MODE = "even";

    /*
        間隔を調整した罫線の長さ（ダイアログボックスには出さない） / Length of the adjusted rules (not shown in the dialog)
        true  : 縦罫の上下、横罫の左右を外枠に合わせる（2点の罫線のみ）
                Snap rule endpoints to the outer frame (two-point rules only).
        false : 罫線の長さは変えず、位置だけ平均化する
                Keep rule lengths; redistribute positions only.
    */
    var MATCH_RULE_LENGTHS = true;

    /* ［外枠を長方形に変換］の初期値 / Initial value of "Convert frame to rectangle" */
    var CONVERT_FRAME_TO_RECT = false;

    /* ［外枠を4本の線に変換］の初期値 / Initial value of "Convert frame to four lines" */
    var CONVERT_FRAME_TO_LINES = false;

    /* ［角を丸くする］の初期値と、半径の初期値（pt） / Initial value of "Round corners" and the initial radius (pt) */
    var ROUND_CORNERS = false;
    var CORNER_RADIUS_PT = 8;

    /* ［カプセル形状］の初期値（オンなら［角を丸くする］より優先） / Initial value of "Capsule shape" (overrides "Round corners" when on) */
    var CAPSULE_SHAPE = false;

    /* ［線のカラー］の初期値 / Initial value of "Stroke color" */
    var APPLY_STROKE_COLOR = false;

    /* ［線幅を調整］の初期値 / Initial value of "Adjust stroke weight" */
    var MATCH_STROKE_WIDTHS = false;

    /*
        線幅の合わせ方の初期値 / Initial way to set the stroke weight
        "max"       : 外枠・罫線でいちばん太い線に合わせる
                      Match the thickest stroke of the frame and rules.
        "min"       : いちばん細い線に合わせる
                      Match the thinnest stroke.
        "average"   : 線幅の平均に合わせる
                      Match the average stroke weight.
        "specified" : 欄に入れた値にする（欄の初期値は、外枠・罫線でもっとも多い線幅）
                      Use the value in the field (it starts at the most common weight among the frame and rules).
    */
    var STROKE_WIDTH_MODE = "average";

    /* ［図形を作成］の初期値 / Initial value of "Create cell shapes" */
    var CREATE_CELL_SHAPES = false;

    /*
        セルの図形の塗り方の初期値 / Initial fill of the cell shapes
        "uniform" : すべてのセルを FILL_UNIFORM_TINT の濃さで塗る
                    Fill every cell with the FILL_UNIFORM_TINT tint.
        "random"  : セルごとに FILL_TINT_MIN〜FILL_TINT_MAX のランダムな濃さで塗る
                    Fill each cell with a random tint from FILL_TINT_MIN to FILL_TINT_MAX.
    */
    var CELL_FILL_MODE = "uniform";

    /* ［すべてのセルを…で塗る］の濃さと、ランダムに選ぶ濃さの範囲（K%） / Tint for "Fill all cells" and the range of random tints (K%) */
    var FILL_UNIFORM_TINT = 15;
    var FILL_TINT_MIN = 10;
    var FILL_TINT_MAX = 60;

    /* ［グループ化］の初期値（セルの図形を1つのグループにまとめる） / Initial value of "Group" (group the cell shapes) */
    var GROUP_CELL_FILLS = true;

    /* ［セルごとにエリア内文字にする］の初期値 / Initial value of "Convert to area type per cell" */
    var CONVERT_TO_AREA_TEXT = false;

    /* ［セルの中央に配置］の初期値 / Initial value of "Center in cells" */
    var CENTER_IN_CELLS = true;

    /* ［中央揃えにする］の初期値 / Initial value of "Align center" */
    var JUSTIFY_CENTER = true;

    /* ［テキストのカラー］の初期値 / Initial value of "Text color" */
    var APPLY_TEXT_COLOR = false;

    /* ［グレースケール］の初期値（線とテキストを黒、セルの塗りをグレースケールにする） / Initial value of "Grayscale" (black strokes and text, grayscale cell fills) */
    var GRAYSCALE = false;

    /* テキストだけを選択したときに作る表の、テキストの上下左右の余白（文字サイズに対する割合）と線幅（pt）
       Space around each text in a table made from texts alone (ratio to the text size) and its stroke weight (pt) */
    var AUTO_TABLE_PADDING_EM = 0.4;
    var AUTO_TABLE_STROKE_WIDTH_PT = 1;

    /* 縦・横の辺・罫線とみなす傾きの許容値（pt） / Tolerance for treating a segment or rule as vertical or horizontal (pt) */
    var TOLERANCE = 0.5;

    /* 位置の比較に挟む許容値（pt） / Tolerance for comparing positions (pt) */
    var EPSILON = 0.001;

    /* 線を除いた外枠の幅・高さの下限（pt） / Minimum frame width and height without the stroke (pt) */
    var MIN_FRAME_SIZE_PT = 0.01;

    /* 縦・横の辺とみなす傾き（長さに対するずれの割合。0.02 で約1°） / Slope still treated as vertical or horizontal (offset per length; 0.02 is about 1 degree) */
    var SLOPE_TOLERANCE = 0.02;

    // =========================================
    // レイアウト / Layout
    // =========================================

    /* ダイアログの余白・字下げ・欄の幅 / Gaps, indents and field widths in the dialog */
    var PREVIEW_BOUNDS_TOP_GAP    = 5;   /* ［プレビュー境界］の上に足す余白 / extra space above "Preview bounds" */
    var STROKE_COLOR_TOP_GAP      = 10;  /* ［線のカラー］の上に足す余白 / extra space above "Stroke color" */
    var SUB_OPTION_INDENT         = 12;  /* チェックボックスの下に置く項目（塗り方・線幅のラジオボタン）の字下げ / indent of items placed under a checkbox (fill radios, stroke weight options) */
    var COLOR_SWATCH_SIZE         = [40, 20];  /* 線・テキストのカラーの色見本の大きさ / stroke and text color swatch size */
    var COLOR_SWATCH_DIM_OPACITY  = 0.3; /* 操作できない色見本の不透明度 / opacity of a disabled color swatch */
    var CORNER_RADIUS_FIELD_CHARS = 4;   /* ［角を丸くする］の欄の幅（文字数） / width of the "Round corners" field (characters) */
    var AREA_TEXT_TOP_GAP         = 10;  /* ［セルごとにエリア内文字にする］の上に足す余白 / extra space above "Convert to area type per cell" */
    var TEXT_COLOR_TOP_GAP        = 10;  /* ［テキストのカラー］の上に足す余白 / extra space above "Text color" */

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

    /* 日英ラベル定義 / Japanese-English label definitions */
    var LABELS = {
        dialog: {
            title: { ja: "表のように整える", en: "Arrange Like a Table" }
        },
        panel: {
            size: { ja: "大きさ", en: "Size" },
            frame: { ja: "外枠", en: "Frame" },
            verticalSpacing: { ja: "縦罫の間隔", en: "Vertical Rule Spacing" },
            horizontalSpacing: { ja: "横罫の間隔", en: "Horizontal Rule Spacing" },
            stroke: { ja: "線のカラーと線幅", en: "Stroke Color and Weight" },
            text: { ja: "テキスト", en: "Text" },
            cells: { ja: "セル", en: "Cells" },
            options: { ja: "オプション", en: "Options" }
        },
        checkbox: {
            previewBounds: { ja: "プレビュー境界", en: "Preview bounds" },
            applyStrokeColor: { ja: "線のカラー", en: "Stroke color" },
            convertFrame: { ja: "外枠を長方形に変換", en: "Convert frame to rectangle" },
            convertFrameToLines: { ja: "外枠を4本の線に変換", en: "Convert frame to four lines" },
            roundCorners: { ja: "角を丸くする", en: "Round corners" },
            capsule: { ja: "カプセル形状", en: "Capsule shape" },
            matchStrokeWidths: { ja: "線幅を調整", en: "Adjust stroke weight" },
            createCellShapes: { ja: "図形を作成", en: "Create cell shapes" },
            groupFills: { ja: "グループ化", en: "Group" },
            convertToAreaText: { ja: "セルごとにエリア内文字にする", en: "Convert to area type per cell" },
            centerInCells: { ja: "セルの中央に配置", en: "Center in cells" },
            justifyCenter: { ja: "中央揃えにする", en: "Align center" },
            applyTextColor: { ja: "テキストのカラー", en: "Text color" },
            grayscale: { ja: "グレースケール", en: "Grayscale" }
        },
        fieldLabel: {
            frameWidth: { ja: "幅", en: "Width" },
            frameHeight: { ja: "高さ", en: "Height" },
            fill: { ja: "塗り", en: "Fill" }
        },
        radio: {
            even: { ja: "均等", en: "Even" },
            content: { ja: "テキストに合わせる", en: "Fit to text" },
            keep: { ja: "そのまま", en: "Keep" },
            uniformFill: { ja: "同じ濃さ（K{tint}）", en: "Same tint (K{tint})" },
            randomFill: { ja: "ランダムな濃さ", en: "Random tints" },
            strokeWidthMax: { ja: "最大", en: "Max" },
            strokeWidthMin: { ja: "最小", en: "Min" },
            strokeWidthAverage: { ja: "平均（{width}）", en: "Average ({width})" },
            strokeWidthSpecified: { ja: "指定", en: "Specified" }
        },
        tooltip: {
            frameSize: {
                ja: "外枠の大きさを変えます。左上を基準に、外枠と罫線を伸縮します（線幅とテキストの大きさは変えません）。",
                en: "Changes the size of the frame. The frame and rules are scaled from the top-left corner (stroke widths and text sizes are kept)."
            },
            even: {
                ja: "罫線を等間隔に並べます。Option キーを押しながらクリックすると、もう一方の向きも同じにします。",
                en: "Spaces the rules evenly. Option-click to set the other direction the same way."
            },
            content: {
                ja: "セルの幅（高さ）をテキストに合わせ、テキストの両側の余白をそろえます。Option キーを押しながらクリックすると、もう一方の向きも同じにします。",
                en: "Sizes each column (row) to its texts, with equal space on both sides. Option-click to set the other direction the same way."
            },
            keep: {
                ja: "罫線を動かしません（外枠の大きさを変えたときは、外枠と一緒に伸縮します）。Option キーを押しながらクリックすると、もう一方の向きも同じにします。",
                en: "Leaves the rules where they are (they are scaled with the frame when its size changes). Option-click to set the other direction the same way."
            },
            previewBounds: {
                ja: "［幅］［高さ］を、線幅を含めた大きさで指定します。線幅を変えても、線を含めた大きさは変わりません。",
                en: "Width and Height include the stroke weight. Changing the stroke weight keeps the size including the stroke."
            },
            roundCorners: {
                ja: "外枠の長方形に、指定した半径で［角を丸くする］効果を適用します。外枠が長方形のとき（［外枠を長方形に変換］を含む）に使えます。セルの塗りも外枠の角に合わせて丸めます。",
                en: "Applies the Round Corners effect with the given radius to the frame rectangle. Available when the frame is a rectangle (including \"Convert frame to rectangle\"). Cell fills are rounded at the frame corners too."
            },
            capsule: {
                ja: "外枠の短いほうの辺の半分を半径にして［角を丸くする］効果を適用し、両端を半円にします（［角を丸くする］より優先）。セルの塗りも外枠の形に合わせて丸めます。",
                en: "Applies the Round Corners effect with half the shorter side of the frame as the radius, making both ends semicircles (overrides \"Round corners\"). Cell fills are rounded to match the frame too."
            },
            matchStrokeWidths: {
                ja: "外枠と罫線の線幅をそろえます（線の無いパスは変えません）。",
                en: "Makes the stroke weights of the frame and rules the same (paths without a stroke are left as they are)."
            },
            applyStrokeColor: {
                ja: "外枠と罫線のうち、線のあるパスの線を右の色にします。",
                en: "Applies the color on the right to the frame and rules that have a stroke."
            },
            strokeColor: {
                ja: "クリックしてカラーピッカーで線の色を選びます。選ぶと［線のカラー］がオンになります。",
                en: "Click to pick the stroke color in the Color Picker. Picking a color turns on \"Stroke color\"."
            },
            applyTextColor: {
                ja: "選択したテキストの文字の塗りを右の色にします。",
                en: "Applies the color on the right to the fill of the selected texts."
            },
            textColor: {
                ja: "クリックしてカラーピッカーで文字の色を選びます。選ぶと［テキストのカラー］がオンになります。",
                en: "Click to pick the text color in the Color Picker. Picking a color turns on \"Text color\"."
            },
            grayscale: {
                ja: "選択したパスの線とテキストの塗りを黒（グレースケール）に、パスの塗り（元の長方形の塗りなど）とセルの図形の塗りをグレースケールにします（［線のカラー］［テキストのカラー］より優先）。",
                en: "Makes the strokes of the selected paths and the fill of the texts black (grayscale), and turns path fills (such as the fill of an existing rectangle) and the cell shapes grayscale (overrides \"Stroke color\" and \"Text color\")."
            },
            strokeWidthMax: {
                ja: "いちばん太い線に合わせます。",
                en: "Matches the thickest stroke."
            },
            strokeWidthMin: {
                ja: "いちばん細い線に合わせます。",
                en: "Matches the thinnest stroke."
            },
            strokeWidthAverage: {
                ja: "線幅の平均に合わせます。",
                en: "Matches the average stroke weight."
            },
            strokeWidthSpecified: {
                ja: "線幅を数値で指定します。",
                en: "Sets the stroke weight to the given value."
            },
            convertToAreaText: {
                ja: "各テキストを、セルと同じ大きさのエリア内文字にします（左右は中央揃え、天地は［テキストの配置］を中央）。横組みのポイント文字とエリア内文字が対象です。",
                en: "Turns each text into area type the size of its cell (centered horizontally, with the vertical alignment set to Center). Applies to horizontal point type and area type."
            },
            groupFills: {
                ja: "セルの図形を1つのグループにまとめます。オフにすると、図形を1つずつ最背面に置きます。",
                en: "Groups the cell shapes. When off, the shapes are placed individually at the back."
            },
            createCellShapes: {
                ja: "各セルに、グレーで塗った長方形を作り、最背面に置きます。",
                en: "Adds a rectangle filled with gray in each cell, sent to the back."
            },
            uniformFill: {
                ja: "すべてのセルを K{tint} のグレーで塗ります。",
                en: "Fills every cell with a K{tint} gray."
            },
            randomFill: {
                ja: "セルごとに、K{min}〜K{max} のランダムな濃さのグレーで塗ります。プレビューを更新しても濃さは変わりません。",
                en: "Fills each cell with a random gray tint from K{min} to K{max}. The tints stay the same while the preview updates."
            },
            convertFrame: {
                ja: "外枠を作っている罫線4本を、同じ位置の長方形1つに置き換えます。線の設定は上辺の罫線から引き継ぎます。長方形を使わず罫線で囲んだ枠のときだけ使えます。",
                en: "Replaces the four rules forming the frame with a single rectangle in the same place, taking the stroke from the top rule. Available only when the frame is drawn with rules."
            },
            convertFrameToLines: {
                ja: "外枠の長方形を、同じ位置の線4本（上・右・下・左）に置き換えます。線の設定は長方形から引き継ぎます（塗りは引き継ぎません）。外枠が4点の長方形のときだけ使えます。",
                en: "Replaces the frame rectangle with four lines (top, right, bottom, left) in the same place, taking the stroke from the rectangle (the fill is not kept). Available only when the frame is a four-point rectangle."
            },
            centerInCells: {
                ja: "テキストを、枠・罫線で区切られたセルの中央へ移動します。左右は字形の見た目、天地は欧文のベースラインからキャップハイトまでを基準にします。",
                en: "Moves each text to the center of its cell: horizontally by its glyph outlines, vertically by the band from the baseline to the cap height, so baselines line up."
            },
            justifyCenter: {
                ja: "段落の行揃えを中央揃えにします。",
                en: "Sets the paragraph alignment to center."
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
            ok: { ja: "OK", en: "OK" },
            cancel: { ja: "キャンセル", en: "Cancel" }
        },
        alert: {
            areaTextActionFailed: {
                ja: "エリア内文字の［自動サイズ調整］のオフと、天地中央の設定ができませんでした。",
                en: "Could not turn off Auto Size or center the area type vertically."
            },
            noRule: {
                ja: "セルの枠・罫線が選択されていません。",
                en: "No cell frame or rules are selected."
            },
            skipped: {
                ja: "{count} 個のテキストは、囲むセルが見つからなかったため移動しませんでした。",
                en: "{count} text(s) were not moved because no enclosing cell was found."
            }
        }
    };

    // =========================================
    // 選択 / Selection
    // =========================================

    /**
     * 処理対象の選択オブジェクトを返す
     * @returns {PageItem[]|null} 選択オブジェクト（前面→背面の順）。ドキュメントがない・未選択・文字の選択中は null
     */
    function getValidSelection() {
        if (!app.documents.length) return null;
        var selectedItems = app.activeDocument.selection;
        /* 文字ツールで文字を選択中は、添字で要素を取れない TextRange が返る
           A text selection returns a TextRange that cannot be indexed */
        if (!selectedItems || !selectedItems.length || selectedItems.typename === "TextRange") return null;
        return selectedItems;
    }

    /**
     * グループ・複合パスの中までたどって、テキストとパスを振り分ける
     * @param {PageItem} item - 対象のオブジェクト
     * @param {TextFrame[]} textFrames - テキストの追加先
     * @param {PathItem[]} pathItems - パスの追加先
     * @returns {void}
     */
    function collectItems(item, textFrames, pathItems) {
        var i;
        switch (item.typename) {
            case "TextFrame":
                textFrames.push(item);
                break;
            case "PathItem":
                if (!item.guides) pathItems.push(item);
                break;
            case "CompoundPathItem":
                for (i = 0; i < item.pathItems.length; i++) pathItems.push(item.pathItems[i]);
                break;
            case "GroupItem":
                for (i = 0; i < item.pageItems.length; i++) collectItems(item.pageItems[i], textFrames, pathItems);
                break;
        }
    }

    // =========================================
    // セルの辺 / Cell edges
    // =========================================

    /**
     * パスのアンカー間の線分から、垂直・水平の辺を拾う（SLOPE_TOLERANCE までの傾きも含める）
     * @param {PathItem[]} pathItems - 枠・罫線のパス
     * @returns {{vertical: Object[], horizontal: Object[]}} 辺ごとの {pathItem, startAlong, startPos, endAlong, endPos}。
     *     along は辺に沿う軸（垂直なら Y）、pos は直交する軸（垂直なら X）の座標で、startAlong ≦ endAlong
     */
    function collectEdges(pathItems) {
        var edges = { vertical: [], horizontal: [] };
        for (var i = 0; i < pathItems.length; i++) {
            var points = pathItems[i].pathPoints;
            var pointCount = points.length;
            var segmentCount = pathItems[i].closed ? pointCount : pointCount - 1;
            for (var j = 0; j < segmentCount; j++) {
                var startPoint = points[j].anchor;
                var endPoint = points[(j + 1) % pointCount].anchor;
                var dx = Math.abs(startPoint[0] - endPoint[0]);
                var dy = Math.abs(startPoint[1] - endPoint[1]);
                if (dy > TOLERANCE && dx <= Math.max(TOLERANCE, dy * SLOPE_TOLERANCE)) {
                    edges.vertical.push(createEdge(pathItems[i], startPoint[1], startPoint[0], endPoint[1], endPoint[0]));
                } else if (dx > TOLERANCE && dy <= Math.max(TOLERANCE, dx * SLOPE_TOLERANCE)) {
                    edges.horizontal.push(createEdge(pathItems[i], startPoint[0], startPoint[1], endPoint[0], endPoint[1]));
                }
            }
        }
        /* 途中で止まった辺は、その先で交わる辺まで伸ばす（交わる辺は伸ばす前の位置で見る）
           Extend edges that stop short to the next crossing edge (measured before extending) */
        var verticalExtents = getExtendedEdgeEnds(edges.vertical, edges.horizontal);
        var horizontalExtents = getExtendedEdgeEnds(edges.horizontal, edges.vertical);
        applyEdgeEnds(edges.vertical, verticalExtents);
        applyEdgeEnds(edges.horizontal, horizontalExtents);
        return edges;
    }

    /**
     * 辺ごとに、両端の先でいちばん近く交わる辺の位置を求める
     * （セルの途中から始まる短い罫線でも、そのセルを区切る辺として使えるようにする）
     * @param {Object[]} edges - 伸ばす辺（collectEdges の vertical または horizontal）
     * @param {Object[]} crossEdges - 直交する辺
     * @returns {Object[]} 辺ごとの {startAlong, endAlong}。交わる辺が無い端はそのまま
     */
    function getExtendedEdgeEnds(edges, crossEdges) {
        var extents = [];
        for (var i = 0; i < edges.length; i++) {
            var edge = edges[i];
            var startAlong = edge.startAlong;
            var endAlong = edge.endAlong;
            var startTarget = null;
            var endTarget = null;
            for (var j = 0; j < crossEdges.length; j++) {
                var crossEdge = crossEdges[j];
                var crossAlong;
                if (isCrossingEdge(crossEdge, edge.startPos)) {
                    crossAlong = getEdgePosAt(crossEdge, edge.startPos);
                    if (crossAlong <= startAlong + TOLERANCE && (startTarget === null || crossAlong > startTarget)) startTarget = crossAlong;
                }
                if (isCrossingEdge(crossEdge, edge.endPos)) {
                    crossAlong = getEdgePosAt(crossEdge, edge.endPos);
                    if (crossAlong >= endAlong - TOLERANCE && (endTarget === null || crossAlong < endTarget)) endTarget = crossAlong;
                }
            }
            extents.push({
                startAlong: startTarget === null ? startAlong : Math.min(startAlong, startTarget),
                endAlong: endTarget === null ? endAlong : Math.max(endAlong, endTarget)
            });
        }
        return extents;
    }

    /**
     * 辺が、沿う軸の座標 along の位置を通っているかどうか
     * @param {Object} edge - createEdge() の戻り値
     * @param {number} along - 辺に沿う軸の座標
     * @returns {boolean} 通っていれば true
     */
    function isCrossingEdge(edge, along) {
        return along >= edge.startAlong - TOLERANCE && along <= edge.endAlong + TOLERANCE;
    }

    /**
     * getExtendedEdgeEnds() で求めた両端を辺に書き込む
     * @param {Object[]} edges - 書き込む辺
     * @param {Object[]} extents - getExtendedEdgeEnds() の戻り値
     * @returns {void}
     */
    function applyEdgeEnds(edges, extents) {
        for (var i = 0; i < edges.length; i++) {
            edges[i].startAlong = extents[i].startAlong;
            edges[i].endAlong = extents[i].endAlong;
        }
    }

    /**
     * 線分を、沿う軸の小さい端から大きい端への辺の情報にする
     * @param {PathItem} pathItem - 線分を含むパス
     * @param {number} alongA - 一方の端の、辺に沿う軸の座標
     * @param {number} posA - 一方の端の、直交する軸の座標
     * @param {number} alongB - もう一方の端の、辺に沿う軸の座標
     * @param {number} posB - もう一方の端の、直交する軸の座標
     * @returns {{pathItem: PathItem, startAlong: number, startPos: number, endAlong: number, endPos: number}} 辺の情報
     */
    function createEdge(pathItem, alongA, posA, alongB, posB) {
        if (alongA <= alongB) return { pathItem: pathItem, startAlong: alongA, startPos: posA, endAlong: alongB, endPos: posB };
        return { pathItem: pathItem, startAlong: alongB, startPos: posB, endAlong: alongA, endPos: posA };
    }

    /**
     * 辺に沿う軸の座標での、辺の位置を返す（傾いた辺は両端から補間する）
     * @param {Object} edge - createEdge() の戻り値
     * @param {number} along - 辺に沿う軸の座標
     * @returns {number} 直交する軸の座標
     */
    function getEdgePosAt(edge, along) {
        var span = edge.endAlong - edge.startAlong;
        if (span <= 0) return edge.startPos;
        var ratio = Math.max(0, Math.min(1, (along - edge.startAlong) / span));
        return edge.startPos + (edge.endPos - edge.startPos) * ratio;
    }

    /**
     * 基準位置の両側で、いちばん近い辺を返す
     * @param {Object[]} edges - collectEdges の vertical または horizontal
     * @param {number} pos - 辺と直交する軸での基準位置
     * @param {number} along - 辺に沿う軸での基準位置（この位置を覆う辺だけを使う）
     * @returns {{lower: number, upper: number, lowerItem: PathItem, upperItem: PathItem}|null} 両側の辺の位置とパス。片側でも無ければ null
     */
    function findNearestEdges(edges, pos, along) {
        var nearest = { lower: null, upper: null, lowerItem: null, upperItem: null };
        for (var i = 0; i < edges.length; i++) {
            var edge = edges[i];
            if (!isCrossingEdge(edge, along)) continue;
            var edgePos = getEdgePosAt(edge, along);
            if (edgePos < pos - EPSILON && (nearest.lower === null || edgePos > nearest.lower)) {
                nearest.lower = edgePos;
                nearest.lowerItem = edge.pathItem;
            }
            if (edgePos > pos + EPSILON && (nearest.upper === null || edgePos < nearest.upper)) {
                nearest.upper = edgePos;
                nearest.upperItem = edge.pathItem;
            }
        }
        if (nearest.lower === null || nearest.upper === null) return null;
        return nearest;
    }

    /**
     * 罫線を動かす前の辺の位置を、動かしたあとの位置に置き換える
     * @param {Object[]} positionMap - {pathItem, from: 前の位置, to: 後の位置} の配列
     * @param {number} pos - 動かす前の辺の位置
     * @param {PathItem} pathItem - その辺を含むパス
     * @param {{pathItems: PathItem[], origin: number, ratio: number}} axisScale - 外枠の伸縮（この軸の基準と倍率、伸縮したパス）
     * @returns {number} 動かしたあとの位置。並べ直した罫線ならその位置、伸縮したパスなら伸縮後の位置、どちらでもなければそのまま
     */
    function mapPosition(positionMap, pos, pathItem, axisScale) {
        var i;
        for (i = 0; i < positionMap.length; i++) {
            /* DOM の参照は === で同じものと判定できる / DOM references compare equal with === */
            if (positionMap[i].pathItem === pathItem) return positionMap[i].to;
        }
        for (i = 0; i < axisScale.pathItems.length; i++) {
            if (axisScale.pathItems[i] === pathItem) return axisScale.origin + (pos - axisScale.origin) * axisScale.ratio;
        }
        return pos;
    }

    // =========================================
    // 外枠と罫線の判定 / Detecting the frame and rules
    // =========================================

    /**
     * もっとも面積の大きい閉じたパスを外枠とみなす
     * @param {PathItem[]} candidatePathItems - 候補のパス
     * @returns {PathItem|null} 外枠のパス。見つからなければ null
     */
    function findOuterRectangle(candidatePathItems) {
        var outerRectangleCandidate = null;
        var maxArea = 0;

        for (var i = 0; i < candidatePathItems.length; i++) {
            var pathItem = candidatePathItems[i];
            if (!pathItem.closed) continue;

            var geometricBounds = pathItem.geometricBounds;
            var pathWidth = geometricBounds[2] - geometricBounds[0];
            var pathHeight = geometricBounds[1] - geometricBounds[3];
            if (pathWidth <= 0 || pathHeight <= 0) continue;

            var pathArea = pathWidth * pathHeight;
            if (pathArea > maxArea) {
                maxArea = pathArea;
                outerRectangleCandidate = pathItem;
            }
        }
        return outerRectangleCandidate;
    }

    /**
     * 外枠の座標と寸法をまとめて返す
     * @param {PathItem} outerRect - 外枠のパス
     * @returns {{left: number, top: number, right: number, bottom: number, width: number, height: number}} 外枠の範囲
     */
    function getRectBounds(outerRect) {
        var outerBounds = outerRect.geometricBounds;
        return {
            left: outerBounds[0],
            top: outerBounds[1],
            right: outerBounds[2],
            bottom: outerBounds[3],
            width: outerBounds[2] - outerBounds[0],
            height: outerBounds[1] - outerBounds[3]
        };
    }

    /**
     * 外枠の中にある縦罫・横罫を振り分け、縦罫は左から右、横罫は上から下に並べる
     * @param {PathItem[]} candidatePathItems - 候補のパス
     * @param {PathItem|null} outerRect - 外枠のパス（対象から除く）。罫線で囲んだ枠なら null
     * @param {Object} rectBounds - getRectBounds() の戻り値
     * @returns {{vertical: PathItem[], horizontal: PathItem[]}} 縦罫と横罫
     */
    function classifyRules(candidatePathItems, outerRect, rectBounds) {
        var verticalRules = [];
        var horizontalRules = [];

        for (var i = 0; i < candidatePathItems.length; i++) {
            var pathItem = candidatePathItems[i];
            if (pathItem === outerRect) continue;

            if (isRuleInRect(pathItem, rectBounds, true)) {
                verticalRules.push(pathItem);
            } else if (isRuleInRect(pathItem, rectBounds, false)) {
                horizontalRules.push(pathItem);
            }
        }

        /* 縦罫は左から右へ、横罫は上から下へソート / Sort vertical L→R, horizontal T→B */
        verticalRules.sort(function (firstRule, secondRule) {
            return getCenterX(firstRule) - getCenterX(secondRule);
        });
        horizontalRules.sort(function (firstRule, secondRule) {
            return getCenterY(secondRule) - getCenterY(firstRule);
        });

        return { vertical: verticalRules, horizontal: horizontalRules };
    }

    /**
     * 外枠の中にある縦罫（または横罫）かどうかを判定する
     * 縦罫は「長さ＝高さ、並ぶ方向＝X」、横罫は「長さ＝幅、並ぶ方向＝Y」として同じ条件で見る
     * @param {PathItem} pathItem - 判定するパス
     * @param {Object} rectBounds - getRectBounds() の戻り値
     * @param {boolean} isVertical - true なら縦罫、false なら横罫として判定する
     * @returns {boolean} 罫線とみなせるとき true
     */
    function isRuleInRect(pathItem, rectBounds, isVertical) {
        if (pathItem.closed) return false;

        var geometricBounds = pathItem.geometricBounds;
        var pathWidth = Math.abs(geometricBounds[2] - geometricBounds[0]);
        var pathHeight = Math.abs(geometricBounds[1] - geometricBounds[3]);

        /* 罫線の幅（傾いた罫線ならその振れ幅）ごと外枠の内側にあるものだけを罫線とする。外枠の辺に重なる線は辺とみなす。
           長さは外枠の内側に入っている部分で見る（外枠からはみ出した短い罫線は、中心が外枠の外に出ることがある）
           Only lines lying entirely inside the frame across their thickness (or tilt) are rules; lines on a frame edge count as the edge.
           The length is measured on the part inside the frame (a short rule sticking out may have its center outside) */
        if (isVertical) {
            return hasRuleShape(getOverlapLength(geometricBounds[3], geometricBounds[1], rectBounds.bottom, rectBounds.top), pathWidth, rectBounds.height) &&
                isInsideRange(geometricBounds[0], rectBounds.left, rectBounds.right) &&
                isInsideRange(geometricBounds[2], rectBounds.left, rectBounds.right);
        }
        return hasRuleShape(getOverlapLength(geometricBounds[0], geometricBounds[2], rectBounds.left, rectBounds.right), pathHeight, rectBounds.width) &&
            isInsideRange(geometricBounds[3], rectBounds.bottom, rectBounds.top) &&
            isInsideRange(geometricBounds[1], rectBounds.bottom, rectBounds.top);
    }

    /**
     * 2つの範囲が重なっている長さを返す
     * @param {number} firstMin - 一方の範囲の最小値
     * @param {number} firstMax - 一方の範囲の最大値
     * @param {number} secondMin - もう一方の範囲の最小値
     * @param {number} secondMax - もう一方の範囲の最大値
     * @returns {number} 重なっている長さ（重ならなければ 0）
     */
    function getOverlapLength(firstMin, firstMax, secondMin, secondMax) {
        return Math.max(0, Math.min(firstMax, secondMax) - Math.max(firstMin, secondMin));
    }

    /**
     * 細長い形で、外枠の辺の 20% 以上の長さがあるかどうか
     * @param {number} ruleLength - 罫線の方向の長さ
     * @param {number} ruleThickness - 罫線と直交する方向の幅
     * @param {number} outerLength - 同じ方向の外枠の長さ
     * @returns {boolean} 罫線の形とみなせるとき true
     */
    function hasRuleShape(ruleLength, ruleThickness, outerLength) {
        if (ruleLength <= 0) return false;
        if (!(ruleThickness <= TOLERANCE || ruleLength > ruleThickness * 5)) return false;
        return !(ruleLength < outerLength * 0.2);
    }

    /**
     * 値が範囲の内側に、許容値より離れて収まっているかどうか（両端ちょうどは外）
     * @param {number} value - 調べる値
     * @param {number} rangeMin - 範囲の最小値
     * @param {number} rangeMax - 範囲の最大値
     * @returns {boolean} 内側なら true
     */
    function isInsideRange(value, rangeMin, rangeMax) {
        return value > rangeMin + TOLERANCE && value < rangeMax - TOLERANCE;
    }

    /**
     * 値が範囲に、許容値の はみ出しまで含めて収まっているかどうか
     * @param {number} value - 調べる値
     * @param {number} rangeMin - 範囲の最小値
     * @param {number} rangeMax - 範囲の最大値
     * @returns {boolean} 収まっていれば true
     */
    function isNearRange(value, rangeMin, rangeMax) {
        return value >= rangeMin - TOLERANCE && value <= rangeMax + TOLERANCE;
    }

    /**
     * パスの外接矩形の中心 X を返す
     * @param {PathItem} pathItem - 対象のパス
     * @returns {number} 中心の X 座標
     */
    function getCenterX(pathItem) {
        var geometricBounds = pathItem.geometricBounds;
        return (geometricBounds[0] + geometricBounds[2]) / 2;
    }

    /**
     * パスの外接矩形の中心 Y を返す
     * @param {PathItem} pathItem - 対象のパス
     * @returns {number} 中心の Y 座標
     */
    function getCenterY(pathItem) {
        var geometricBounds = pathItem.geometricBounds;
        return (geometricBounds[1] + geometricBounds[3]) / 2;
    }

    // =========================================
    // 罫線の再配置 / Redistributing rules
    // =========================================

    /**
     * 外枠と、その中の縦罫・横罫を見つける。
     * 外枠は、いちばん大きい閉じたパス。閉じたパスが無いときだけ、罫線4本で囲んだ枠を使う
     * （長方形を領域として置き、罫線をその外まで伸ばした表でも、長方形を外枠にする）
     * @param {PathItem[]} pathItems - 選択中のパス
     * @returns {{rectBounds: Object, vertical: PathItem[], horizontal: PathItem[], frameLines: Object|null, outerRect: PathItem|null}|null} 外枠の範囲と罫線（罫線で囲んだ枠なら、その4辺の罫線も。閉じたパスの外枠ならそのパスも）。外枠が無ければ null
     */
    function findRules(pathItems) {
        var outerRect = findOuterRectangle(pathItems);
        var rectBounds = outerRect ? getRectBounds(outerRect) : null;
        var lineFrame = outerRect ? null : findLineFrame(pathItems);
        if (lineFrame) {
            /* 外側の罫線は外枠の辺になり、classifyRules() で罫線から外れる / The outermost rules become the frame and are left out by classifyRules() */
            outerRect = null;
            rectBounds = lineFrame.bounds;
        }
        if (!rectBounds) return null;

        var rules = classifyRules(pathItems, outerRect, rectBounds);
        return {
            rectBounds: rectBounds,
            vertical: rules.vertical,
            horizontal: rules.horizontal,
            frameLines: lineFrame ? { vertical: lineFrame.vertical, horizontal: lineFrame.horizontal } : null,
            outerRect: outerRect
        };
    }

    /**
     * 長方形を使わず、罫線4本で囲んだ枠を見つける。
     * 左右は外側の縦罫の位置、上下は外側の横罫の位置で決める（罫線の端がはみ出していても枠は広がらない）
     * @param {PathItem[]} pathItems - 選択中のパス
     * @returns {{bounds: Object, vertical: PathItem[], horizontal: PathItem[]}|null} 枠の範囲と、枠になる縦罫・横罫。縦・横とも2本以上なければ null
     */
    function findLineFrame(pathItems) {
        var straightLines = splitStraightLines(pathItems);
        var verticalLines = straightLines.vertical;
        var horizontalLines = straightLines.horizontal;
        var i;
        if (verticalLines.length < 2 || horizontalLines.length < 2) return null;

        var left = Infinity;
        var right = -Infinity;
        var top = -Infinity;
        var bottom = Infinity;
        for (i = 0; i < verticalLines.length; i++) {
            left = Math.min(left, getCenterX(verticalLines[i]));
            right = Math.max(right, getCenterX(verticalLines[i]));
        }
        for (i = 0; i < horizontalLines.length; i++) {
            top = Math.max(top, getCenterY(horizontalLines[i]));
            bottom = Math.min(bottom, getCenterY(horizontalLines[i]));
        }
        if (right - left <= TOLERANCE || top - bottom <= TOLERANCE) return null;

        var frameVertical = [];
        var frameHorizontal = [];
        for (i = 0; i < verticalLines.length; i++) {
            var centerX = getCenterX(verticalLines[i]);
            if (Math.abs(centerX - left) <= TOLERANCE || Math.abs(centerX - right) <= TOLERANCE) frameVertical.push(verticalLines[i]);
        }
        for (i = 0; i < horizontalLines.length; i++) {
            var centerY = getCenterY(horizontalLines[i]);
            if (Math.abs(centerY - top) <= TOLERANCE || Math.abs(centerY - bottom) <= TOLERANCE) frameHorizontal.push(horizontalLines[i]);
        }

        return {
            bounds: { left: left, top: top, right: right, bottom: bottom, width: right - left, height: top - bottom },
            vertical: frameVertical,
            horizontal: frameHorizontal
        };
    }

    /**
     * 開いたパスのうち、垂直・水平の線を振り分ける（SLOPE_TOLERANCE までの傾きは垂直・水平とみなす）
     * @param {PathItem[]} pathItems - 選択中のパス
     * @returns {{vertical: PathItem[], horizontal: PathItem[]}} 垂直の線と水平の線
     */
    function splitStraightLines(pathItems) {
        var straightLines = { vertical: [], horizontal: [] };
        for (var i = 0; i < pathItems.length; i++) {
            if (pathItems[i].closed) continue;
            var geometricBounds = pathItems[i].geometricBounds;
            var pathWidth = geometricBounds[2] - geometricBounds[0];
            var pathHeight = geometricBounds[1] - geometricBounds[3];
            /* セルの辺と同じく、SLOPE_TOLERANCE までの傾きは縦・横とみなす / Allow the same slope as cell edges */
            if (pathHeight > TOLERANCE && pathWidth <= Math.max(TOLERANCE, pathHeight * SLOPE_TOLERANCE)) straightLines.vertical.push(pathItems[i]);
            else if (pathWidth > TOLERANCE && pathHeight <= Math.max(TOLERANCE, pathWidth * SLOPE_TOLERANCE)) straightLines.horizontal.push(pathItems[i]);
        }
        return straightLines;
    }

    /**
     * 閉じたパスが無く、縦罫2本以上に横罫が0〜1本（横罫2本以上に縦罫が0〜1本）のとき、線を足して罫線4本で囲んだ枠にする。
     * 横罫が無ければ、外側の縦罫の上端・下端を結ぶ横線を2本作る（線の設定は外側の罫線から引き継ぐ）。
     * 横罫が1本なら、それを枠の1辺とし、縦罫がより長く伸びている側の端を結ぶ横線を1本作る（線の設定はその横罫から引き継ぐ）。
     * 横罫だけ（縦罫1本）のときは縦横を入れ替えて同じように作る
     * @param {PathItem[]} pathItems - 選択中のパス
     * @returns {{lines: PathItem[], startsAsRectangle: boolean}} 作った線（足す必要が無ければ空）と、［外枠を長方形に変換］をオンにして開くかどうか
     */
    function addMissingFrameLines(pathItems) {
        var noLines = { lines: [], startsAsRectangle: false };
        for (var i = 0; i < pathItems.length; i++) {
            if (pathItems[i].closed) return noLines;
        }
        var straightLines = splitStraightLines(pathItems);
        var isVertical;
        if (straightLines.vertical.length >= 2 && straightLines.horizontal.length <= 1) isVertical = true;
        else if (straightLines.horizontal.length >= 2 && straightLines.vertical.length <= 1) isVertical = false;
        else return noLines;

        /* 縦罫は「並ぶ方向＝X、長さ＝Y」、横罫はその逆として同じ処理で見る / Vertical rules line up along X and run along Y; horizontal ones the other way round */
        var lines = isVertical ? straightLines.vertical : straightLines.horizontal;
        var crossLines = isVertical ? straightLines.horizontal : straightLines.vertical;
        var firstLine = lines[0];
        var lastLine = lines[0];
        var alongMin = Infinity;
        var alongMax = -Infinity;
        for (i = 0; i < lines.length; i++) {
            var geometricBounds = lines[i].geometricBounds;
            alongMin = Math.min(alongMin, isVertical ? geometricBounds[3] : geometricBounds[0]);
            alongMax = Math.max(alongMax, isVertical ? geometricBounds[1] : geometricBounds[2]);
            var linePos = isVertical ? getCenterX(lines[i]) : getCenterY(lines[i]);
            if (linePos < (isVertical ? getCenterX(firstLine) : getCenterY(firstLine))) firstLine = lines[i];
            if (linePos > (isVertical ? getCenterX(lastLine) : getCenterY(lastLine))) lastLine = lines[i];
        }
        var posMin = isVertical ? getCenterX(firstLine) : getCenterY(firstLine);
        var posMax = isVertical ? getCenterX(lastLine) : getCenterY(lastLine);
        if (posMax - posMin <= TOLERANCE) return noLines;

        var alongEnds = [alongMin, alongMax];
        var styleSource = firstLine;
        if (crossLines.length) {
            /* 罫線がはみ出している短い側は捨て、長く伸びている側の端だけに線を足す
               Drop the shorter overhang and add a line only at the end of the longer side */
            var crossPos = isVertical ? getCenterY(crossLines[0]) : getCenterX(crossLines[0]);
            var farEnd = (alongMax - crossPos >= crossPos - alongMin) ? alongMax : alongMin;
            if (Math.abs(farEnd - crossPos) <= TOLERANCE) return noLines;
            alongEnds = [farEnd];
            styleSource = crossLines[0];
        }

        var createdLines = [];
        for (i = 0; i < alongEnds.length; i++) {
            var points = isVertical ? [[posMin, alongEnds[i]], [posMax, alongEnds[i]]] : [[alongEnds[i], posMin], [alongEnds[i], posMax]];
            createdLines.push(addLineLike(styleSource, points));
        }
        /* 線を2本足して閉じた枠は長方形にした形で開く。罫線を1辺に使った枠は、線のまま開く
           A frame closed with two added lines starts as a rectangle; one that uses an existing rule as a side stays as lines */
        return { lines: createdLines, startsAsRectangle: !crossLines.length };
    }

    /**
     * 線の設定を引き継いだ、塗りなしの線を元の線の直前に作る
     * @param {PathItem} styleSource - 線の設定を引き継ぐパス
     * @param {number[][]} points - 両端の座標
     * @returns {PathItem} 作った線
     */
    function addLineLike(styleSource, points) {
        var placementTarget = getPlacementTarget(styleSource);
        var line = placementTarget.parent.pathItems.add();
        line.setEntirePath(points);
        line.move(placementTarget, ElementPlacement.PLACEBEFORE);
        copyStrokeStyle(styleSource, line);
        return line;
    }

    /**
     * 新しいパスを置く基準のオブジェクトを返す（複合パスの中のパスなら、複合パスそのもの）
     * （複合パスの中に作ると、その複合パスの一部になってしまうため）
     * @param {PathItem} pathItem - 基準にしたいパス
     * @returns {PageItem} この直前に新しいパスを置くオブジェクト
     */
    function getPlacementTarget(pathItem) {
        return pathItem.parent.typename === "CompoundPathItem" ? pathItem.parent : pathItem;
    }

    /**
     * 塗りをなしにし、線の有無・カラー・線幅・破線・オーバープリントと不透明度を写す
     * @param {PathItem} sourcePath - 写す元のパス
     * @param {PathItem} targetPath - 写す先のパス
     * @returns {void}
     */
    function copyStrokeStyle(sourcePath, targetPath) {
        targetPath.filled = false;
        targetPath.stroked = sourcePath.stroked;
        if (sourcePath.stroked) {
            targetPath.strokeColor = sourcePath.strokeColor;
            targetPath.strokeWidth = sourcePath.strokeWidth;
            targetPath.strokeDashes = sourcePath.strokeDashes;
            targetPath.strokeDashOffset = sourcePath.strokeDashOffset;
            targetPath.strokeOverprint = sourcePath.strokeOverprint;
        }
        targetPath.opacity = sourcePath.opacity;
    }

    /**
     * 罫線で囲んだ枠の4辺を、枠の角から角までの長さにそろえる（2点の罫線のみ）
     * @param {Object} frameLines - findRules() の frameLines
     * @param {Object} rectBounds - 枠の範囲
     * @returns {void}
     */
    function matchFrameLineLengths(frameLines, rectBounds) {
        var i;
        for (i = 0; i < frameLines.vertical.length; i++) {
            if (frameLines.vertical[i].pathPoints.length !== 2) continue;
            setTwoPointVerticalLine(frameLines.vertical[i], getCenterX(frameLines.vertical[i]), rectBounds.top, rectBounds.bottom);
        }
        for (i = 0; i < frameLines.horizontal.length; i++) {
            if (frameLines.horizontal[i].pathPoints.length !== 2) continue;
            setTwoPointHorizontalLine(frameLines.horizontal[i], getCenterY(frameLines.horizontal[i]), rectBounds.left, rectBounds.right);
        }
    }

    /**
     * 縦罫・横罫を、設定に従って並べ直す
     * @param {Object|null} rules - findRules() の戻り値（columnSizes・rowSizes・hasAddedFrameLines を足したもの）
     * @param {{verticalSpacing: string, horizontalSpacing: string, matchRuleLengths: boolean}} settings - 設定（間隔は "even" / "content" / "keep"）
     * @returns {{vertical: Object[], horizontal: Object[]}} 罫線ごとの {from: 前の位置, to: 後の位置}
     */
    function adjustRuleSpacing(rules, settings) {
        var positionMap = { vertical: [], horizontal: [] };
        if (!rules) return positionMap;

        var adjustsVertical = settings.verticalSpacing !== "keep";
        var adjustsHorizontal = settings.horizontalSpacing !== "keep";
        if (adjustsVertical) {
            var columnOffsets = computeRuleOffsets(rules.rectBounds.width, rules.vertical.length,
                settings.verticalSpacing === "content" ? rules.columnSizes : null);
            positionMap.vertical = redistributeVerticalRules(rules.vertical, rules.rectBounds, settings.matchRuleLengths, columnOffsets);
        }
        if (adjustsHorizontal) {
            var rowOffsets = computeRuleOffsets(rules.rectBounds.height, rules.horizontal.length,
                settings.horizontalSpacing === "content" ? rules.rowSizes : null);
            positionMap.horizontal = redistributeHorizontalRules(rules.horizontal, rules.rectBounds, settings.matchRuleLengths, rowOffsets);
        }
        /* 線を足して閉じた枠は、間隔を動かさなくても、はみ出した罫線を枠の角まで詰める / A frame closed with added lines is trimmed to its corners even when the spacing is kept */
        if (rules.frameLines && settings.matchRuleLengths && (adjustsVertical || adjustsHorizontal || rules.hasAddedFrameLines)) {
            matchFrameLineLengths(rules.frameLines, rules.rectBounds);
        }
        return positionMap;
    }

    /**
     * 罫線を置く位置を、外枠の辺からの距離で返す。
     * 区画ごとに「中身の大きさ＋共通の余白」を割り当てる（中身が無ければ等間隔）
     * @param {number} totalLength - 外枠の幅（高さ）
     * @param {number} ruleCount - 罫線の数
     * @param {number[]|null} contentSizes - 区画ごとの中身の大きさ（罫線の数＋1 個）。null なら等間隔
     * @returns {number[]} 罫線ごとの、外枠の左辺（上辺）からの距離
     */
    function computeRuleOffsets(totalLength, ruleCount, contentSizes) {
        var sectionCount = ruleCount + 1;
        var sectionSizes = [];
        var contentTotal = 0;
        var i;
        for (i = 0; i < sectionCount; i++) {
            var sectionSize = contentSizes ? (contentSizes[i] || 0) : 0;
            sectionSizes.push(sectionSize);
            contentTotal += sectionSize;
        }

        var padding = (totalLength - contentTotal) / sectionCount;
        var scale = 1;
        /* 中身が外枠に収まらないときは、余白なしで中身の比率に縮める / If the content does not fit, drop the padding and scale by the content ratio */
        if (padding < 0) {
            padding = 0;
            scale = totalLength / contentTotal;
        }

        var offsets = [];
        var offset = 0;
        for (i = 0; i < ruleCount; i++) {
            offset += sectionSizes[i] * scale + padding;
            offsets.push(offset);
        }
        return offsets;
    }

    /**
     * 罫線で区切られた区画ごとに、中にあるテキストの最大の幅（高さ）を測る
     * @param {Object[]} textCells - main() で集めたテキストの情報
     * @param {Object} rules - findRules() の戻り値
     * @param {boolean} isVertical - true なら縦罫で区切った列の幅、false なら横罫で区切った行の高さ
     * @returns {number[]} 区画ごとの大きさ（左から右、上から下。罫線の数＋1 個）
     */
    function measureContentSizes(textCells, rules, isVertical) {
        var sortedRules = isVertical ? rules.vertical : rules.horizontal;
        var rulePositions = [];
        var sizes = [0];
        var i;
        for (i = 0; i < sortedRules.length; i++) {
            rulePositions.push(isVertical ? getCenterX(sortedRules[i]) : getCenterY(sortedRules[i]));
            sizes.push(0);
        }

        var rectBounds = rules.rectBounds;
        for (i = 0; i < textCells.length; i++) {
            var glyphCenter = textCells[i].glyphCenter;
            if (!glyphCenter) continue;
            /* 外枠の外にあるテキストは数えない / Ignore texts outside the frame */
            if (!isNearRange(glyphCenter[0], rectBounds.left, rectBounds.right) ||
                !isNearRange(glyphCenter[1], rectBounds.bottom, rectBounds.top)) continue;

            var center = isVertical ? glyphCenter[0] : glyphCenter[1];
            var size = isVertical ? textCells[i].glyphSize[0] : textCells[i].glyphSize[1];
            /* 縦罫は左から右、横罫は上から下（Y は下ほど小さい）に並んでいる / Vertical rules run left to right, horizontal top to bottom (Y decreases downward) */
            var sectionIndex = 0;
            for (var j = 0; j < rulePositions.length; j++) {
                if (isVertical ? rulePositions[j] < center : rulePositions[j] > center) sectionIndex++;
            }
            if (size > sizes[sectionIndex]) sizes[sectionIndex] = size;
        }
        return sizes;
    }

    /**
     * 縦罫を指定の位置に並べ直す
     * @param {PathItem[]} verticalRules - 左から右に並んだ縦罫
     * @param {Object} rectBounds - getRectBounds() の戻り値
     * @param {boolean} matchRuleLengths - 2点の罫線の上下を外枠に合わせるかどうか
     * @param {number[]} ruleOffsets - 罫線ごとの、外枠の左辺からの距離
     * @returns {Object[]} 罫線ごとの {from: 前の X, to: 後の X}
     */
    function redistributeVerticalRules(verticalRules, rectBounds, matchRuleLengths, ruleOffsets) {
        var positionMap = [];
        var ruleCount = verticalRules.length;

        for (var i = 0; i < ruleCount; i++) {
            var verticalRule = verticalRules[i];
            var currentX = getCenterX(verticalRule);
            var targetX = rectBounds.left + ruleOffsets[i];
            positionMap.push({ pathItem: verticalRule, from: currentX, to: targetX });

            if (matchRuleLengths && verticalRule.pathPoints.length === 2) {
                setTwoPointVerticalLine(verticalRule, targetX, rectBounds.top, rectBounds.bottom);
            } else {
                translatePath(verticalRule, targetX - currentX, 0);
            }
        }
        return positionMap;
    }

    /**
     * 横罫を指定の位置に並べ直す
     * @param {PathItem[]} horizontalRules - 上から下に並んだ横罫
     * @param {Object} rectBounds - getRectBounds() の戻り値
     * @param {boolean} matchRuleLengths - 2点の罫線の左右を外枠に合わせるかどうか
     * @param {number[]} ruleOffsets - 罫線ごとの、外枠の上辺からの距離
     * @returns {Object[]} 罫線ごとの {from: 前の Y, to: 後の Y}
     */
    function redistributeHorizontalRules(horizontalRules, rectBounds, matchRuleLengths, ruleOffsets) {
        var positionMap = [];
        var ruleCount = horizontalRules.length;

        for (var i = 0; i < ruleCount; i++) {
            var horizontalRule = horizontalRules[i];
            var currentY = getCenterY(horizontalRule);
            var targetY = rectBounds.top - ruleOffsets[i];
            positionMap.push({ pathItem: horizontalRule, from: currentY, to: targetY });

            if (matchRuleLengths && horizontalRule.pathPoints.length === 2) {
                setTwoPointHorizontalLine(horizontalRule, targetY, rectBounds.left, rectBounds.right);
            } else {
                translatePath(horizontalRule, 0, targetY - currentY);
            }
        }
        return positionMap;
    }

    /**
     * パスのすべてのアンカーポイントとハンドルを平行移動する
     * @param {PathItem} pathItem - 対象のパス
     * @param {number} deltaX - X 方向の移動量
     * @param {number} deltaY - Y 方向の移動量
     * @returns {void}
     */
    function translatePath(pathItem, deltaX, deltaY) {
        for (var i = 0; i < pathItem.pathPoints.length; i++) {
            movePathPoint(pathItem.pathPoints[i], deltaX, deltaY);
        }
    }

    /**
     * 2点の縦罫を、指定の X 位置で上端から下端までの線にする
     * @param {PathItem} pathItem - 2点のパス
     * @param {number} x - 配置する X 座標
     * @param {number} top - 上端の Y 座標
     * @param {number} bottom - 下端の Y 座標
     * @returns {void}
     */
    function setTwoPointVerticalLine(pathItem, x, top, bottom) {
        var firstPoint = pathItem.pathPoints[0];
        var secondPoint = pathItem.pathPoints[1];
        var isFirstOnTop = firstPoint.anchor[1] >= secondPoint.anchor[1];

        movePointTo(isFirstOnTop ? firstPoint : secondPoint, x, top);
        movePointTo(isFirstOnTop ? secondPoint : firstPoint, x, bottom);
    }

    /**
     * 2点の横罫を、指定の Y 位置で左端から右端までの線にする
     * @param {PathItem} pathItem - 2点のパス
     * @param {number} y - 配置する Y 座標
     * @param {number} left - 左端の X 座標
     * @param {number} right - 右端の X 座標
     * @returns {void}
     */
    function setTwoPointHorizontalLine(pathItem, y, left, right) {
        var firstPoint = pathItem.pathPoints[0];
        var secondPoint = pathItem.pathPoints[1];
        var isFirstOnLeft = firstPoint.anchor[0] <= secondPoint.anchor[0];

        movePointTo(isFirstOnLeft ? firstPoint : secondPoint, left, y);
        movePointTo(isFirstOnLeft ? secondPoint : firstPoint, right, y);
    }

    /**
     * アンカーポイントを指定の座標へ移動する（ハンドルも同じ量だけ動かす）
     * @param {PathPoint} pathPoint - 対象のアンカーポイント
     * @param {number} targetX - 移動先の X 座標
     * @param {number} targetY - 移動先の Y 座標
     * @returns {void}
     */
    function movePointTo(pathPoint, targetX, targetY) {
        movePathPoint(pathPoint, targetX - pathPoint.anchor[0], targetY - pathPoint.anchor[1]);
    }

    /**
     * アンカーポイントと両ハンドルを同じ量だけ動かす
     * @param {PathPoint} pathPoint - 対象のアンカーポイント
     * @param {number} deltaX - X 方向の移動量
     * @param {number} deltaY - Y 方向の移動量
     * @returns {void}
     */
    function movePathPoint(pathPoint, deltaX, deltaY) {
        pathPoint.anchor = [pathPoint.anchor[0] + deltaX, pathPoint.anchor[1] + deltaY];
        pathPoint.leftDirection = [pathPoint.leftDirection[0] + deltaX, pathPoint.leftDirection[1] + deltaY];
        pathPoint.rightDirection = [pathPoint.rightDirection[0] + deltaX, pathPoint.rightDirection[1] + deltaY];
    }

    // =========================================
    // 外枠の大きさ / Frame size
    // =========================================

    /**
     * 外枠の大きさを変えるときに伸縮するパス（外枠・枠の罫線・中の罫線）を返す
     * @param {Object} rules - findRules() の戻り値
     * @returns {PathItem[]} 伸縮するパス
     */
    function getTablePathItems(rules) {
        var tablePaths = rules.outerRect ? [rules.outerRect] : [];
        if (rules.frameLines) tablePaths = tablePaths.concat(rules.frameLines.vertical, rules.frameLines.horizontal);
        return tablePaths.concat(rules.vertical, rules.horizontal);
    }

    /**
     * 線のあるパスのうち、もっとも多い線幅を返す
     * @param {PathItem[]} targetPathItems - 対象のパス
     * @returns {number} 線幅（pt）。線のあるパスが無ければ 1
     */
    function getMostCommonStrokeWidth(targetPathItems) {
        var widthCounts = {};
        var mostCommonWidth = 1;
        var maxCount = 0;
        for (var i = 0; i < targetPathItems.length; i++) {
            if (!targetPathItems[i].stroked) continue;
            var strokeWidth = targetPathItems[i].strokeWidth;
            var widthKey = String(Math.round(strokeWidth * 1000) / 1000);
            widthCounts[widthKey] = (widthCounts[widthKey] || 0) + 1;
            if (widthCounts[widthKey] > maxCount) {
                maxCount = widthCounts[widthKey];
                mostCommonWidth = strokeWidth;
            }
        }
        return mostCommonWidth;
    }

    /**
     * 線のあるパスの線幅の最大・最小・平均を返す
     * @param {PathItem[]} targetPathItems - 対象のパス
     * @returns {{max: number, min: number, average: number}} 線幅（pt）。線のあるパスが無ければすべて 1
     */
    function getStrokeWidthStats(targetPathItems) {
        var maxWidth = 0;
        var minWidth = Infinity;
        var widthSum = 0;
        var strokedCount = 0;
        for (var i = 0; i < targetPathItems.length; i++) {
            if (!targetPathItems[i].stroked) continue;
            var strokeWidth = targetPathItems[i].strokeWidth;
            if (strokeWidth > maxWidth) maxWidth = strokeWidth;
            if (strokeWidth < minWidth) minWidth = strokeWidth;
            widthSum += strokeWidth;
            strokedCount++;
        }
        if (!strokedCount) return { max: 1, min: 1, average: 1 };
        return { max: maxWidth, min: minWidth, average: widthSum / strokedCount };
    }

    /**
     * パスの線幅をそろえる。線の無いパスには、指定のカラーで線を付ける
     * @param {PathItem[]} targetPathItems - 対象のパス
     * @param {number} strokeWidth - 線幅（pt）
     * @param {Color} strokeColor - 線の無いパスに付ける線のカラー
     * @returns {void}
     */
    function setStrokeWidths(targetPathItems, strokeWidth, strokeColor) {
        for (var i = 0; i < targetPathItems.length; i++) {
            if (!targetPathItems[i].stroked) {
                targetPathItems[i].stroked = true;
                targetPathItems[i].strokeColor = strokeColor;
            }
            targetPathItems[i].strokeWidth = strokeWidth;
        }
    }

    /**
     * 線のあるパスの線のカラーを変える（線の無いパスはそのまま）
     * @param {PathItem[]} targetPathItems - 対象のパス
     * @param {Color} strokeColor - 線のカラー
     * @returns {void}
     */
    function setStrokeColors(targetPathItems, strokeColor) {
        for (var i = 0; i < targetPathItems.length; i++) {
            if (targetPathItems[i].stroked) targetPathItems[i].strokeColor = strokeColor;
        }
    }

    /**
     * 線のあるパスのうち、最初のパスの線のカラーを返す（色見本の初期値に使う）
     * @param {PathItem[]} targetPathItems - 対象のパス
     * @returns {Color|null} 線のカラー。線のあるパスが無ければ null
     */
    function getFirstStrokeColor(targetPathItems) {
        for (var i = 0; i < targetPathItems.length; i++) {
            if (targetPathItems[i].stroked) return targetPathItems[i].strokeColor;
        }
        return null;
    }

    /**
     * パスの線端をそろえる
     * @param {PathItem[]} targetPathItems - 対象のパス
     * @param {StrokeCap} strokeCap - 線端
     * @returns {void}
     */
    function setStrokeCaps(targetPathItems, strokeCap) {
        for (var i = 0; i < targetPathItems.length; i++) targetPathItems[i].strokeCap = strokeCap;
    }

    /**
     * パスのアンカーポイントとハンドルを、基準点から縦横の倍率で伸縮する（線幅は変えない）
     * @param {PathItem[]} targetPathItems - 対象のパス
     * @param {number} originX - 基準点の X
     * @param {number} originY - 基準点の Y
     * @param {number} ratioX - 横の倍率
     * @param {number} ratioY - 縦の倍率
     * @returns {void}
     */
    function scalePathItems(targetPathItems, originX, originY, ratioX, ratioY) {
        /**
         * 座標を伸縮する
         * @param {number[]} point - 座標
         * @returns {number[]} 伸縮後の座標
         */
        function scalePoint(point) {
            return [originX + (point[0] - originX) * ratioX, originY + (point[1] - originY) * ratioY];
        }
        for (var i = 0; i < targetPathItems.length; i++) {
            var pathPoints = targetPathItems[i].pathPoints;
            for (var j = 0; j < pathPoints.length; j++) {
                var pathPoint = pathPoints[j];
                pathPoint.anchor = scalePoint(pathPoint.anchor);
                pathPoint.leftDirection = scalePoint(pathPoint.leftDirection);
                pathPoint.rightDirection = scalePoint(pathPoint.rightDirection);
            }
        }
    }

    // =========================================
    // 外枠の変換 / Converting the frame
    // =========================================

    /**
     * 外枠になる横罫のうち、いちばん上の線を返す（［外枠を長方形に変換］で線の設定を引き継ぐ元）
     * @param {{vertical: PathItem[], horizontal: PathItem[]}} frameLines - 外枠になる縦罫・横罫
     * @returns {PathItem} 上辺の罫線
     */
    function getTopFrameLine(frameLines) {
        var topLine = frameLines.horizontal[0];
        for (var i = 1; i < frameLines.horizontal.length; i++) {
            if (getCenterY(frameLines.horizontal[i]) > getCenterY(topLine)) topLine = frameLines.horizontal[i];
        }
        return topLine;
    }

    /**
     * パスの線幅の平均を返す（線の無いパスは 0 として数える）
     * @param {PathItem[]} targetPathItems - 対象のパス
     * @returns {number} 線幅（pt）。パスが無ければ 0
     */
    function getAverageStrokeWidth(targetPathItems) {
        if (!targetPathItems.length) return 0;
        var widthSum = 0;
        for (var i = 0; i < targetPathItems.length; i++) {
            if (targetPathItems[i].stroked) widthSum += targetPathItems[i].strokeWidth;
        }
        return widthSum / targetPathItems.length;
    }

    /**
     * 罫線で囲んだ枠と同じ位置に長方形を作り、枠の罫線を隠す（プレビュー中は隠すだけで、確定時に削除する）
     * @param {Object} frameLines - findRules() の frameLines
     * @param {Object} rectBounds - 枠の範囲
     * @returns {PathItem} 作った長方形
     */
    function createFrameRectangle(frameLines, rectBounds) {
        /* 線の設定は上辺の罫線から引き継ぐ / Take the stroke from the top rule */
        var styleSource = getTopFrameLine(frameLines);

        var placementTarget = getPlacementTarget(styleSource);
        var frameRect = placementTarget.parent.pathItems.rectangle(rectBounds.top, rectBounds.left, rectBounds.width, rectBounds.height);
        frameRect.move(placementTarget, ElementPlacement.PLACEBEFORE);
        copyStrokeStyle(styleSource, frameRect);
        /* 角が欠けないようにマイター結合にする / Use miter joins so the corners stay square */
        if (frameRect.stroked) frameRect.strokeJoin = StrokeJoin.MITERENDJOIN;

        setFrameLinesHidden(frameLines, true);
        return frameRect;
    }

    /**
     * 枠の罫線の表示・非表示を切り替える
     * @param {Object} frameLines - findRules() の frameLines
     * @param {boolean} isHidden - 隠すなら true
     * @returns {void}
     */
    function setFrameLinesHidden(frameLines, isHidden) {
        var lines = frameLines.vertical.concat(frameLines.horizontal);
        for (var i = 0; i < lines.length; i++) lines[i].hidden = isHidden;
    }

    /**
     * 枠の罫線を削除する（［OK］で変換を確定したとき）
     * @param {Object} frameLines - findRules() の frameLines
     * @returns {void}
     */
    function removeFrameLines(frameLines) {
        var lines = frameLines.vertical.concat(frameLines.horizontal);
        for (var i = 0; i < lines.length; i++) lines[i].remove();
    }

    /**
     * 外枠を線4本に置き換えられるか（傾いていない4点の長方形で、複合パスの中でもクリッピングパスでもないとき）
     * @param {PathItem|null} outerRect - 外枠のパス
     * @returns {boolean} 置き換えられるなら true
     */
    function canConvertFrameToLines(outerRect) {
        if (!outerRect || outerRect.pathPoints.length !== 4) return false;
        if (outerRect.clipping || outerRect.parent.typename === "CompoundPathItem") return false;
        return isUprightRectangle(outerRect.pathPoints, outerRect.geometricBounds);
    }

    /**
     * 4点のアンカーがすべて外接矩形の角にあり、ハンドルが出ていないか（傾いていない長方形か。ひし形や曲線は除く）
     * @param {PathPoints} pathPoints - パスのアンカーポイント（4点）
     * @param {number[]} geometricBounds - パスの外接矩形 [左, 上, 右, 下]
     * @returns {boolean} 傾いていない長方形なら true
     */
    function isUprightRectangle(pathPoints, geometricBounds) {
        if (pathPoints.length !== 4) return false;
        for (var i = 0; i < pathPoints.length; i++) {
            var pathPoint = pathPoints[i];
            var anchor = pathPoint.anchor;
            var isOnCornerX = Math.abs(anchor[0] - geometricBounds[0]) <= TOLERANCE || Math.abs(anchor[0] - geometricBounds[2]) <= TOLERANCE;
            var isOnCornerY = Math.abs(anchor[1] - geometricBounds[1]) <= TOLERANCE || Math.abs(anchor[1] - geometricBounds[3]) <= TOLERANCE;
            if (!isOnCornerX || !isOnCornerY) return false;
            if (!isSamePoint(pathPoint.leftDirection, anchor) || !isSamePoint(pathPoint.rightDirection, anchor)) return false;
        }
        return true;
    }

    /**
     * 2点が許容値の範囲で同じ位置かどうか
     * @param {number[]} firstPoint - 一方の座標
     * @param {number[]} secondPoint - もう一方の座標
     * @returns {boolean} 同じ位置なら true
     */
    function isSamePoint(firstPoint, secondPoint) {
        return Math.abs(firstPoint[0] - secondPoint[0]) <= EPSILON && Math.abs(firstPoint[1] - secondPoint[1]) <= EPSILON;
    }

    /**
     * 外枠の長方形と同じ位置に線4本（上・右・下・左）を作り、長方形を隠す（プレビュー中は隠すだけで、確定時に削除する）
     * @param {PathItem} outerRect - 外枠の長方形
     * @param {Object} rectBounds - 枠の範囲
     * @returns {PathItem[]} 作った線
     */
    function createFrameLinesFromRect(outerRect, rectBounds) {
        var corners = [
            [rectBounds.left, rectBounds.top],
            [rectBounds.right, rectBounds.top],
            [rectBounds.right, rectBounds.bottom],
            [rectBounds.left, rectBounds.bottom]
        ];
        var lines = [];
        for (var i = 0; i < corners.length; i++) {
            var line = addLineLike(outerRect, [corners[i], corners[(i + 1) % corners.length]]);
            /* 角が欠けないように突出線端にする / Use projecting caps so the corners close */
            if (line.stroked) line.strokeCap = StrokeCap.PROJECTINGENDCAP;
            lines.push(line);
        }
        outerRect.hidden = true;
        return lines;
    }

    // =========================================
    // 角丸とセルの塗り / Rounded corners and cell fills
    // =========================================

    /**
     * ［効果］→［スタイライズ］→［角を丸くする］を適用する
     * @param {PathItem} pathItem - 対象のパス
     * @param {number} radiusPt - 半径（pt）
     * @returns {void}
     */
    function applyRoundCornersEffect(pathItem, radiusPt) {
        pathItem.applyEffect('<LiveEffect name="Adobe Round Corners"><Dict data="R radius ' + radiusPt + ' "/></LiveEffect>');
    }

    /* 円弧をベジェで近似するハンドルの長さ（半径に対する比） / Handle length approximating a quarter circle (ratio to the radius) */
    var CIRCLE_KAPPA = 0.5523;

    /**
     * 角ごとに半径を指定した長方形のアンカーポイントを、左上から時計回りに返す
     * @param {number} left - 左端
     * @param {number} top - 上端
     * @param {number} right - 右端
     * @param {number} bottom - 下端
     * @param {number[]} radii - [左上, 右上, 右下, 左下] の半径（0 なら角は丸めない）
     * @returns {Object[]} {anchor, leftDirection, rightDirection} の配列
     */
    function buildRoundedRectPoints(left, top, right, bottom, radii) {
        /* 同じ辺の両端の半径の和が辺の長さを超えるときだけ、4つの半径を同じ比率で縮める（片側だけ丸めるセルは辺いっぱいまで丸められる）
           Shrink all four radii by one ratio only when the two radii on a side exceed its length (a cell rounded on one end can use the full side) */
        var width = right - left;
        var height = top - bottom;
        var radiusScale = 1;
        var sideChecks = [[width, radii[0] + radii[1]], [height, radii[1] + radii[2]], [width, radii[2] + radii[3]], [height, radii[3] + radii[0]]];
        for (var sideIndex = 0; sideIndex < sideChecks.length; sideIndex++) {
            if (sideChecks[sideIndex][1] > 0) radiusScale = Math.min(radiusScale, sideChecks[sideIndex][0] / sideChecks[sideIndex][1]);
        }
        var clampedRadii = [];
        for (var i = 0; i < 4; i++) clampedRadii.push(Math.max(0, radii[i] * radiusScale));
        var points = [];

        /**
         * 角を1つ足す（丸めるなら円弧の両端の2点、丸めないなら角の1点）
         * @param {number[]} cornerPoint - 角の座標
         * @param {number[]} arcStart - 円弧の始点
         * @param {number[]} arcEnd - 円弧の終点
         * @param {number} radius - 半径
         * @returns {void}
         */
        function addCorner(cornerPoint, arcStart, arcEnd, radius) {
            if (radius <= 0) {
                points.push({ anchor: cornerPoint, leftDirection: cornerPoint, rightDirection: cornerPoint });
                return;
            }
            /* ハンドルは円弧の端から角の方向へ伸ばす / Handles point from each arc end toward the corner */
            var startHandle = [arcStart[0] + (cornerPoint[0] - arcStart[0]) * CIRCLE_KAPPA, arcStart[1] + (cornerPoint[1] - arcStart[1]) * CIRCLE_KAPPA];
            var endHandle = [arcEnd[0] + (cornerPoint[0] - arcEnd[0]) * CIRCLE_KAPPA, arcEnd[1] + (cornerPoint[1] - arcEnd[1]) * CIRCLE_KAPPA];
            points.push({ anchor: arcStart, leftDirection: arcStart, rightDirection: startHandle });
            points.push({ anchor: arcEnd, leftDirection: endHandle, rightDirection: arcEnd });
        }

        addCorner([left, top], [left, top - clampedRadii[0]], [left + clampedRadii[0], top], clampedRadii[0]);
        addCorner([right, top], [right - clampedRadii[1], top], [right, top - clampedRadii[1]], clampedRadii[1]);
        addCorner([right, bottom], [right, bottom + clampedRadii[2]], [right - clampedRadii[2], bottom], clampedRadii[2]);
        addCorner([left, bottom], [left + clampedRadii[3], bottom], [left, bottom + clampedRadii[3]], clampedRadii[3]);

        /* 辺いっぱいまで丸めると隣の円弧の端と重なるので、1点にまとめる（カプセル形状の両端など）
           Arcs filling a whole side meet at one spot; merge those points into one (such as the ends of a capsule) */
        var mergedPoints = [];
        for (var j = 0; j < points.length; j++) {
            var lastPoint = mergedPoints.length ? mergedPoints[mergedPoints.length - 1] : null;
            if (lastPoint && isSamePoint(lastPoint.anchor, points[j].anchor)) lastPoint.rightDirection = points[j].rightDirection;
            else mergedPoints.push(points[j]);
        }
        if (mergedPoints.length > 1 && isSamePoint(mergedPoints[mergedPoints.length - 1].anchor, mergedPoints[0].anchor)) {
            mergedPoints[0].leftDirection = mergedPoints.pop().leftDirection;
        }
        return mergedPoints;
    }

    /**
     * パスの形を、指定したアンカーポイントで置き換える（閉じたパスにする）
     * @param {PathItem} pathItem - 対象のパス
     * @param {Object[]} points - buildRoundedRectPoints() の戻り値
     * @returns {void}
     */
    function setPathShape(pathItem, points) {
        var anchors = [];
        for (var i = 0; i < points.length; i++) anchors.push(points[i].anchor);
        pathItem.setEntirePath(anchors);
        for (var j = 0; j < points.length; j++) {
            var pathPoint = pathItem.pathPoints[j];
            pathPoint.leftDirection = points[j].leftDirection;
            pathPoint.rightDirection = points[j].rightDirection;
            pathPoint.pointType = PointType.CORNER;
        }
        pathItem.closed = true;
    }

    /**
     * セルの塗りに使う、K の濃さの色を返す（CMYK ドキュメントは K だけの CMYK、RGB ドキュメントと isGrayscale のときはグレースケール）
     * @param {number} tint - 濃さ（%）
     * @param {boolean} [isGrayscale] - true ならカラーモードを問わずグレースケール
     * @returns {Color} 塗りの色
     */
    function createTintColor(tint, isGrayscale) {
        if (!isGrayscale && app.activeDocument.documentColorSpace === DocumentColorSpace.CMYK) {
            var cmykColor = new CMYKColor();
            cmykColor.cyan = 0;
            cmykColor.magenta = 0;
            cmykColor.yellow = 0;
            cmykColor.black = tint;
            return cmykColor;
        }
        var grayColor = new GrayColor();
        grayColor.gray = tint;
        return grayColor;
    }

    /**
     * 外枠と、今の罫線の位置で区切られたセルを、左上から右下の順に返す
     * @param {Object} rules - findRules() の戻り値（罫線は並べ直したあとの位置で読む）
     * @returns {{columnEdges: number[], rowEdges: number[]}} 列の境界の X（左から右）と、行の境界の Y（上から下）
     */
    function getCellGrid(rules) {
        var rectBounds = rules.rectBounds;
        var columnEdges = [rectBounds.left];
        var rowEdges = [rectBounds.top];
        var i;
        for (i = 0; i < rules.vertical.length; i++) columnEdges.push(getCenterX(rules.vertical[i]));
        for (i = 0; i < rules.horizontal.length; i++) rowEdges.push(getCenterY(rules.horizontal[i]));
        columnEdges.push(rectBounds.right);
        rowEdges.push(rectBounds.bottom);
        /* 並べ直さなかった罫線も含め、位置の順に並べる / Sort by position, including rules that were not redistributed */
        columnEdges.sort(function (a, b) { return a - b; });
        rowEdges.sort(function (a, b) { return b - a; });
        return { columnEdges: columnEdges, rowEdges: rowEdges };
    }

    /**
     * 各セルに塗りの長方形を作り、最背面に置く（1つのグループにまとめるか、ばらのまま）
     * @param {Object} rules - findRules() の戻り値
     * @param {number} cornerRadius - 外枠の角丸の半径（pt。角丸にしないなら 0）
     * @param {string} fillMode - "uniform"（すべて FILL_UNIFORM_TINT）または "random"（セルごとにランダム）
     * @param {number[]} cellTints - セルごとのランダムな濃さ（足りない分はここに足していき、プレビューのたびに色が変わらないようにする）
     * @param {PageItem} backmostItem - 選択の中でいちばん背面のオブジェクト（このオブジェクトのレイヤー・グループの最背面に置く）
     * @param {boolean} isGrouped - グループにまとめるなら true
     * @param {boolean} isGrayscale - グレースケールで塗るなら true
     * @returns {PageItem[]} 作ったもの（グループなら1つ、ばらなら長方形の配列）
     */
    function createCellFills(rules, cornerRadius, fillMode, cellTints, backmostItem, isGrouped, isGrayscale) {
        var grid = getCellGrid(rules);
        var lastColumn = grid.columnEdges.length - 2;
        var lastRow = grid.rowEdges.length - 2;
        var fillGroup = app.activeDocument.groupItems.add();

        for (var row = 0; row <= lastRow; row++) {
            for (var column = 0; column <= lastColumn; column++) {
                var cellIndex = row * (lastColumn + 1) + column;
                if (fillMode === "random" && cellTints[cellIndex] === undefined) {
                    cellTints[cellIndex] = FILL_TINT_MIN + Math.floor(Math.random() * (FILL_TINT_MAX - FILL_TINT_MIN + 1));
                }
                /* 外枠の角に当たる角だけを丸める / Round only the corners that sit on the frame corners */
                var radii = [
                    (row === 0 && column === 0) ? cornerRadius : 0,
                    (row === 0 && column === lastColumn) ? cornerRadius : 0,
                    (row === lastRow && column === lastColumn) ? cornerRadius : 0,
                    (row === lastRow && column === 0) ? cornerRadius : 0
                ];
                var cellFill = fillGroup.pathItems.add();
                setPathShape(cellFill, buildRoundedRectPoints(
                    grid.columnEdges[column], grid.rowEdges[row], grid.columnEdges[column + 1], grid.rowEdges[row + 1], radii));
                cellFill.stroked = false;
                cellFill.filled = true;
                cellFill.fillColor = createTintColor(fillMode === "random" ? cellTints[cellIndex] : FILL_UNIFORM_TINT, isGrayscale);
            }
        }

        /* 選択のいちばん背面のオブジェクトと同じレイヤー（グループ）に入れ、その中の最背面へ送る
           Put it in the same layer (or group) as the backmost selected item, then send it to the back there */
        fillGroup.move(backmostItem, ElementPlacement.PLACEAFTER);
        fillGroup.zOrder(ZOrderMethod.SENDTOBACK);
        if (isGrouped) return [fillGroup];

        /* グループにしないときは、前面の長方形から順にグループの直前へ出して重なり順を保ち、空のグループを消す
           When not grouping, move the rectangles out front to back just before the group to keep their order, then delete the empty group */
        var looseFills = [];
        while (fillGroup.pageItems.length > 0) {
            var looseFill = fillGroup.pageItems[0];
            looseFill.move(fillGroup, ElementPlacement.PLACEBEFORE);
            looseFills.push(looseFill);
        }
        fillGroup.remove();
        return looseFills;
    }

    // =========================================
    // テキスト / Text
    // =========================================

    /**
     * 字形の外形で測ったテキストの範囲を返す（アウトライン化した複製で測る）
     * @param {TextFrame} textFrame - 対象のテキスト
     * @returns {number[]|null} [左, 上, 右, 下]。字形が無ければ null
     */
    function getGlyphBounds(textFrame) {
        var duplicateFrame = textFrame.duplicate();
        var outlineGroup = null;
        var bounds = null;
        try {
            outlineGroup = duplicateFrame.createOutline();
            bounds = outlineGroup.geometricBounds;
        } catch (e) {
            bounds = null;
        }
        /* createOutline() は複製を消費するので、残っていれば消す / createOutline() consumes the duplicate; remove it only if it remains */
        try { duplicateFrame.remove(); } catch (e) { }
        if (outlineGroup) outlineGroup.remove();
        return bounds;
    }


    /**
     * 欧文の文字をすべて「H」に置き換えた複製で、ベースラインからキャップハイトまでの範囲を返す
     * （アセンダー・ディセンダーの有無で天地の中心がずれないようにする）
     * @param {TextFrame} textFrame - 対象のテキスト
     * @returns {number[]|null} [左, 上, 右, 下]。欧文が無い、置き換えで行数が変わった、字形が無いときは null
     */
    function getCapHeightBounds(textFrame) {
        var text = textFrame.contents;
        var duplicateFrame = textFrame.duplicate();
        var outlineGroup = null;
        var bounds = null;
        try {
            var lineCount = duplicateFrame.lines.length;
            var replacedCount = 0;
            /* characters の番号は contents と1対1 / character indices match contents one to one */
            for (var i = 0; i < text.length; i++) {
                if (!isCapHeightTarget(text.charCodeAt(i))) continue;
                duplicateFrame.characters[i].contents = "H";
                replacedCount++;
            }
            /* エリア内文字で折り返しが変わったら使わない / Skip when area text rewraps */
            if (replacedCount > 0 && duplicateFrame.lines.length === lineCount) {
                outlineGroup = duplicateFrame.createOutline();
                bounds = outlineGroup.geometricBounds;
            }
        } catch (e) {
            bounds = null;
        }
        /* createOutline() は複製を消費するので、残っていれば消す / createOutline() consumes the duplicate; remove it only if it remains */
        try { duplicateFrame.remove(); } catch (e) { }
        if (outlineGroup) outlineGroup.remove();
        return bounds;
    }

    /**
     * 「H」に置き換えて天地を測る文字か（空白・改行・和文・絵文字は除く）
     * @param {number} charCode - 文字コード
     * @returns {boolean} 置き換える文字なら true
     */
    function isCapHeightTarget(charCode) {
        return charCode > 0x20 && charCode < 0x2E80 && charCode !== 0x2028 && charCode !== 0x2029;
    }

    /**
     * テキストの中心と大きさを求める（左右と大きさは字形の外形、天地の中心はキャップハイトの範囲）
     * @param {TextFrame} textFrame - 対象のテキスト
     * @returns {{center: number[], size: number[], bounds: number[]}|null} 中心 [X, Y]、大きさ [幅, 高さ]、字形の範囲 [左, 上, 右, 下]。字形が無ければ null
     */
    function getTextGeometry(textFrame) {
        var bounds = getGlyphBounds(textFrame);
        if (!bounds) return null;
        var capBounds = getCapHeightBounds(textFrame);
        var verticalBounds = capBounds || bounds;
        return {
            center: [(bounds[0] + bounds[2]) / 2, (verticalBounds[1] + verticalBounds[3]) / 2],
            size: [bounds[2] - bounds[0], bounds[1] - bounds[3]],
            bounds: bounds
        };
    }

    /**
     * テキストごとに getTextGeometry() で測る
     * @param {TextFrame[]} textFrames - 対象のテキスト
     * @returns {Array} テキストと同じ順の getTextGeometry() の戻り値（字形が無ければ null）
     */
    function measureTextGeometries(textFrames) {
        var textGeometries = [];
        for (var i = 0; i < textFrames.length; i++) textGeometries.push(getTextGeometry(textFrames[i]));
        return textGeometries;
    }

    /**
     * テキストごとに、字形の中心・大きさと、それを囲むセルの辺を集める
     * @param {TextFrame[]} textFrames - 対象のテキスト
     * @param {Array} textGeometries - measureTextGeometries() の戻り値
     * @param {{vertical: Object[], horizontal: Object[]}} cellEdges - collectEdges() の戻り値
     * @returns {Object[]} テキストごとの {textFrame, glyphCenter, glyphSize, column, row}（字形やセルが無ければ null）
     */
    function collectTextCells(textFrames, textGeometries, cellEdges) {
        var textCells = [];
        for (var i = 0; i < textFrames.length; i++) {
            var glyphGeometry = textGeometries[i];
            var glyphCenter = glyphGeometry ? glyphGeometry.center : null;
            textCells.push({
                textFrame: textFrames[i],
                glyphCenter: glyphCenter,
                glyphSize: glyphGeometry ? glyphGeometry.size : null,
                column: glyphCenter ? findNearestEdges(cellEdges.vertical, glyphCenter[0], glyphCenter[1]) : null,
                row: glyphCenter ? findNearestEdges(cellEdges.horizontal, glyphCenter[1], glyphCenter[0]) : null
            });
        }
        return textCells;
    }

    /**
     * 行揃えを設定し、テキストを動かしたあとのセルの中央へ移動する
     * @param {Object[]} textCells - collectTextCells() の戻り値
     * @param {{centerInCells: boolean, justifyCenter: boolean}} settings - 設定
     * @param {{vertical: Object[], horizontal: Object[]}} positionMap - adjustRuleSpacing() の戻り値
     * @param {{vertical: Object, horizontal: Object}} frameScale - 外枠の伸縮（mapPosition() に渡す）
     * @returns {number} セルが見つからず移動しなかったテキストの数
     */
    function placeTextsInCells(textCells, settings, positionMap, frameScale) {
        var skippedCount = 0;
        for (var i = 0; i < textCells.length; i++) {
            var textCell = textCells[i];
            if (settings.justifyCenter) setJustifyCenter(textCell.textFrame);
            if (!settings.centerInCells) continue;

            if (!textCell.column || !textCell.row) {
                skippedCount++;
                continue;
            }

            var currentCenter = textCell.glyphCenter;
            if (settings.justifyCenter) {
                /* 行揃えを変えると字形が動くので測り直す / Re-measure, since changing the alignment moves the glyphs */
                var currentGeometry = getTextGeometry(textCell.textFrame);
                currentCenter = currentGeometry ? currentGeometry.center : null;
            }
            if (!currentCenter) {
                skippedCount++;
                continue;
            }
            var cellBounds = getMappedCellBounds(textCell, positionMap, frameScale);
            textCell.textFrame.translate((cellBounds.left + cellBounds.right) / 2 - currentCenter[0],
                (cellBounds.top + cellBounds.bottom) / 2 - currentCenter[1]);
        }
        return skippedCount;
    }

    /**
     * テキストを囲むセルの、罫線を動かしたあとの範囲を返す
     * @param {Object} textCell - collectTextCells() の要素（column・row があるもの）
     * @param {{vertical: Object[], horizontal: Object[]}} positionMap - adjustRuleSpacing() の戻り値
     * @param {{vertical: Object, horizontal: Object}} frameScale - 外枠の伸縮（mapPosition() に渡す）
     * @returns {{left: number, top: number, right: number, bottom: number}} セルの範囲（辺は線の中心）
     */
    function getMappedCellBounds(textCell, positionMap, frameScale) {
        var column = textCell.column;
        var row = textCell.row;
        return {
            left: mapPosition(positionMap.vertical, column.lower, column.lowerItem, frameScale.vertical),
            right: mapPosition(positionMap.vertical, column.upper, column.upperItem, frameScale.vertical),
            bottom: mapPosition(positionMap.horizontal, row.lower, row.lowerItem, frameScale.horizontal),
            top: mapPosition(positionMap.horizontal, row.upper, row.upperItem, frameScale.horizontal)
        };
    }

    /**
     * セルのある横組みのテキストを、セルと同じ大きさのエリア内文字に置き換える（元のテキストは隠し、［OK］で削除する）。
     * エリア内文字は、いったんポイント文字にしてからエリア内文字に作り直す
     * @param {Object[]} textCells - collectTextCells() の戻り値
     * @param {{vertical: Object[], horizontal: Object[]}} positionMap - adjustRuleSpacing() の戻り値
     * @param {{vertical: Object, horizontal: Object}} frameScale - 外枠の伸縮（mapPosition() に渡す）
     * @param {boolean} isFinal - ［OK］で確定するとき true（天地はあとで［テキストの配置］の中央にするので、先頭ベースラインを固定しない）
     * @returns {Object[]} 置き換えたテキストごとの {areaText: 作ったエリア内文字, sourceText: 隠した元のテキスト, cellBounds: セルの範囲}
     */
    function createCellAreaTexts(textCells, positionMap, frameScale, isFinal) {
        var cellAreaTexts = [];
        for (var i = 0; i < textCells.length; i++) {
            var textCell = textCells[i];
            var sourceText = textCell.textFrame;
            if (!textCell.column || !textCell.row) continue;
            if (sourceText.orientation !== TextOrientation.HORIZONTAL) continue;
            var isPointText = sourceText.kind === TextType.POINTTEXT;
            if (!isPointText && !isUnthreadedAreaText(sourceText)) continue;
            var cellBounds = getMappedCellBounds(textCell, positionMap, frameScale);
            /* エリア内文字は、いったんポイント文字にした複製から作り直す / Area type is rebuilt from a point-type duplicate */
            var pointText = isPointText ? sourceText : convertAreaTextToPointText(sourceText);
            var areaText = createAreaTextInCell(pointText, cellBounds, !isFinal);
            if (!isPointText) pointText.remove();
            /* duplicate() は hidden を引き継ぐので、複製してから隠す / duplicate() inherits hidden, so hide after duplicating */
            sourceText.hidden = true;
            cellAreaTexts.push({ areaText: areaText, sourceText: sourceText, cellBounds: cellBounds });
        }
        return cellAreaTexts;
    }

    /**
     * ポイント文字の複製をエリア内文字に変換し、セルの範囲に合わせる
     * @param {TextFrame} pointText - 元のポイント文字（横組み）
     * @param {{left: number, top: number, right: number, bottom: number}} cellBounds - セルの範囲
     * @param {boolean} usesFixedBaseline - true なら先頭ベースラインを［固定］にして、元のテキストのベースラインの位置に置く
     *     （プレビュー用。［テキストの配置］のアクションはダイアログボックスを開いている間は実行できないので、見た目だけ天地中央に合わせる）
     * @returns {TextFrame} 作ったエリア内文字
     */
    function createAreaTextInCell(pointText, cellBounds, usesFixedBaseline) {
        var baselineY = pointText.anchor[1];
        /* 変換で参照が置き換わっても拾えるよう、複製を一時グループの中で変換する / Convert inside a temporary group so the result can be found even if the reference is replaced */
        var holderGroup = pointText.parent.groupItems.add();
        holderGroup.move(pointText, ElementPlacement.PLACEBEFORE);
        pointText.duplicate(holderGroup, ElementPlacement.PLACEATEND).convertPointObjectToAreaObject();
        var areaText = holderGroup.textFrames[0];
        areaText.move(holderGroup, ElementPlacement.PLACEBEFORE);
        holderGroup.remove();

        areaText.spacing = 0;
        fitAreaTextToCell(areaText, cellBounds);
        areaText.textRange.paragraphAttributes.justification = Justification.CENTER;
        if (usesFixedBaseline) {
            areaText.firstBaseline = FirstBaselineType.BASELINEFIXED;
            areaText.firstBaselineMin = Math.max(cellBounds.top - baselineY, 0);
        }
        return areaText;
    }

    /**
     * スレッドでつながっていないエリア内文字か
     * @param {TextFrame} textFrame - 対象のテキスト
     * @returns {boolean} 1つの枠だけのエリア内文字なら true
     */
    function isUnthreadedAreaText(textFrame) {
        return textFrame.kind === TextType.AREATEXT && textFrame.story.textFrames.length === 1;
    }

    /**
     * エリア内文字の複製をポイント文字に変換して返す（元のエリア内文字は変えない）
     * @param {TextFrame} areaText - 元のエリア内文字
     * @returns {TextFrame} 変換したポイント文字（使い終わったら呼び出し側で削除する）
     */
    function convertAreaTextToPointText(areaText) {
        /* convertAreaObjectToPointObject() は null を返し、参照も置き換わるので、一時グループの中で変換して拾う
           convertAreaObjectToPointObject() returns null and replaces the reference, so convert inside a temporary group and pick it up */
        var holderGroup = areaText.parent.groupItems.add();
        holderGroup.move(areaText, ElementPlacement.PLACEBEFORE);
        areaText.duplicate(holderGroup, ElementPlacement.PLACEATEND).convertAreaObjectToPointObject();
        var pointText = holderGroup.textFrames[0];
        pointText.move(holderGroup, ElementPlacement.PLACEBEFORE);
        holderGroup.remove();
        return pointText;
    }

    /**
     * エリア内文字の枠を、セルの範囲と同じ大きさ・位置にする
     * @param {TextFrame} areaText - 対象のエリア内文字
     * @param {{left: number, top: number, right: number, bottom: number}} cellBounds - セルの範囲
     * @returns {void}
     */
    function fitAreaTextToCell(areaText, cellBounds) {
        areaText.textPath.width = Math.max(cellBounds.right - cellBounds.left, MIN_FRAME_SIZE_PT);
        areaText.textPath.height = Math.max(cellBounds.top - cellBounds.bottom, MIN_FRAME_SIZE_PT);
        /* エリア内文字の geometricBounds は枠のパスの範囲 / The geometricBounds of area type is its frame path */
        var frameBounds = areaText.geometricBounds;
        areaText.translate(cellBounds.left - frameBounds[0], cellBounds.top - frameBounds[1]);
    }

    // =========================================
    // 一時アクション / Temporary action
    // =========================================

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

    var AREA_TEXT_ACTION_SET_NAME = "ArrangeLikeTableCells_AreaText"; /* アクションセット名 / action set name */

    /* エリア内文字のアクション（AreaTypeToolkit と同じイベント）。自動サイズ調整は 2=オフ、テキストの配置は 1=中央
       Area type actions (the same events as AreaTypeToolkit): auto size 2 = off, vertical alignment 1 = center */
    var AREA_TEXT_ACTIONS = {
        autoSizeOff: { name: "AutoSizeOff", internalName: "adobe_SLOAreaTextDialog", localizedName: "エリア内文字オプション", key: 1952539754, value: 2 },
        alignCenter: { name: "AlignCenter", internalName: "adobe_frameAlignment", localizedName: "エリア内文字のフレーム整列", key: 1717660782, value: 1 }
    };

    /**
     * AREA_TEXT_ACTIONS の2つのアクションを持つセットの定義を返す
     * @returns {string} アクション定義のテキスト
     */
    function buildAreaTextActionSet() {
        var actionKeys = ["autoSizeOff", "alignCenter"];
        var actionLines = ["/version 3"].concat(
            buildActionNameLines("", AREA_TEXT_ACTION_SET_NAME),
            ["/isOpen 1", "/actionCount " + actionKeys.length]
        );
        for (var i = 0; i < actionKeys.length; i++) {
            var actionDef = AREA_TEXT_ACTIONS[actionKeys[i]];
            actionLines = actionLines.concat(
                ["/action-" + (i + 1) + " {"],
                buildActionNameLines("\t", actionDef.name),
                [
                    "\t/keyIndex 0",
                    "\t/colorIndex 0",
                    "\t/isOpen 1",
                    "\t/eventCount 1",
                    "\t/event-1 {",
                    "\t\t/useRulersIn1stQuadrant 0",
                    "\t\t/internalName (" + actionDef.internalName + ")"
                ],
                buildActionNameLines("\t\t", actionDef.localizedName, "localizedName"),
                [
                    "\t\t/isOpen 0",
                    "\t\t/isOn 1",
                    "\t\t/hasDialog 0",
                    "\t\t/parameterCount 1",
                    "\t\t/parameter-1 {",
                    "\t\t\t/key " + actionDef.key,
                    "\t\t\t/showInPalette 4294967295",
                    "\t\t\t/type (integer)",
                    "\t\t\t/value " + actionDef.value,
                    "\t\t}",
                    "\t}",
                    "}"
                ]
            );
        }
        return actionLines.concat([""]).join("\n");
    }

    /**
     * エリア内文字をまとめて選択し、自動サイズ調整をオフにして枠をセルに合わせ直し、［テキストの配置］を天地中央にする
     * （ダイアログボックスを閉じてから呼ぶ。変換したエリア内文字は自動サイズ調整がオンで、枠が文字に合わせて縮むため）
     * @param {Object[]} cellAreaTexts - createCellAreaTexts() の戻り値
     * @returns {boolean} アクションを実行できたら true
     */
    function finishCellAreaTexts(cellAreaTexts) {
        var areaTexts = [];
        var i;
        for (i = 0; i < cellAreaTexts.length; i++) areaTexts.push(cellAreaTexts[i].areaText);
        var doc = app.activeDocument;
        doc.selection = null;
        doc.selection = areaTexts;
        /* Illustrator に選択状態を確定させる / Let Illustrator commit the selection */
        app.redraw();

        if (!loadTemporaryActionSet(buildAreaTextActionSet(), AREA_TEXT_ACTION_SET_NAME)) return false;
        try {
            app.doScript(AREA_TEXT_ACTIONS.autoSizeOff.name, AREA_TEXT_ACTION_SET_NAME, false);
            for (i = 0; i < cellAreaTexts.length; i++) fitAreaTextToCell(cellAreaTexts[i].areaText, cellAreaTexts[i].cellBounds);
            app.doScript(AREA_TEXT_ACTIONS.alignCenter.name, AREA_TEXT_ACTION_SET_NAME, false);
            return true;
        } catch (e) {
            $.writeln("finishCellAreaTexts: " + e);
            return false;
        } finally {
            unloadTemporaryActionSet(AREA_TEXT_ACTION_SET_NAME);
        }
    }

    /**
     * 段落の行揃えを中央揃えにする
     * @param {TextFrame} textFrame - 対象のテキスト
     * @returns {void}
     */
    function setJustifyCenter(textFrame) {
        textFrame.textRange.paragraphAttributes.justification = Justification.CENTER;
    }

    // =========================================
    // テキストだけの表 / Tables from texts alone
    // =========================================

    /**
     * テキストの並びから列・行を割り出し、外枠の長方形と罫線を作る（パスを選択していないとき）。
     * 字形の範囲が左右（天地）に重なるテキストを同じ列（行）とし、隣り合う列（行）のすき間の中央に罫線を引く
     * @param {Array} textGeometries - measureTextGeometries() の戻り値
     * @param {number} padding - 外枠とテキストの間の余白（pt）
     * @param {PageItem} frontmostItem - 選択でいちばん前面のオブジェクト（この直前に作る）
     * @returns {PathItem[]} 作った外枠と罫線。字形のあるテキストが無ければ空
     */
    function createTableFromTexts(textGeometries, padding, frontmostItem) {
        var columnSpans = [];
        var rowSpans = [];
        var i;
        for (i = 0; i < textGeometries.length; i++) {
            if (!textGeometries[i]) continue;
            var bounds = textGeometries[i].bounds;
            columnSpans.push({ min: bounds[0], max: bounds[2] });
            rowSpans.push({ min: bounds[3], max: bounds[1] });
        }
        if (!columnSpans.length) return [];

        /* 列は左から右、行は下から上に並ぶ / Columns run left to right, rows bottom to top */
        var columns = mergeOverlappingSpans(columnSpans);
        var rows = mergeOverlappingSpans(rowSpans);
        var left = columns[0].min - padding;
        var right = columns[columns.length - 1].max + padding;
        var bottom = rows[0].min - padding;
        var top = rows[rows.length - 1].max + padding;

        var tablePaths = [addAutoTablePath(frontmostItem, [[left, top], [right, top], [right, bottom], [left, bottom]], true)];
        for (i = 1; i < columns.length; i++) {
            var ruleX = (columns[i - 1].max + columns[i].min) / 2;
            tablePaths.push(addAutoTablePath(frontmostItem, [[ruleX, top], [ruleX, bottom]], false));
        }
        for (i = 1; i < rows.length; i++) {
            var ruleY = (rows[i - 1].max + rows[i].min) / 2;
            tablePaths.push(addAutoTablePath(frontmostItem, [[left, ruleY], [right, ruleY]], false));
        }
        return tablePaths;
    }

    /**
     * 重なり合う範囲をまとめ、小さい順に並べて返す
     * （比較関数つきの sort() は ExtendScript で並びが狂うことがあるので、挿入で並べる）
     * @param {Object[]} spans - {min, max} の配列
     * @returns {Object[]} まとめた {min, max} の配列（min の小さい順）
     */
    function mergeOverlappingSpans(spans) {
        var sortedSpans = [];
        var i;
        for (i = 0; i < spans.length; i++) {
            var insertIndex = sortedSpans.length;
            while (insertIndex > 0 && sortedSpans[insertIndex - 1].min > spans[i].min) insertIndex--;
            sortedSpans.splice(insertIndex, 0, spans[i]);
        }

        var mergedSpans = [];
        for (i = 0; i < sortedSpans.length; i++) {
            var lastSpan = mergedSpans.length ? mergedSpans[mergedSpans.length - 1] : null;
            if (lastSpan && sortedSpans[i].min < lastSpan.max) {
                lastSpan.max = Math.max(lastSpan.max, sortedSpans[i].max);
            } else {
                mergedSpans.push({ min: sortedSpans[i].min, max: sortedSpans[i].max });
            }
        }
        return mergedSpans;
    }

    /**
     * 塗りなし・黒い線のパスを、選択のいちばん前面のオブジェクトの直前に作る
     * @param {PageItem} frontmostItem - 選択でいちばん前面のオブジェクト
     * @param {number[][]} points - アンカーポイントの座標
     * @param {boolean} isClosed - 閉じたパスにするなら true
     * @returns {PathItem} 作ったパス
     */
    function addAutoTablePath(frontmostItem, points, isClosed) {
        var pathItem = frontmostItem.parent.pathItems.add();
        pathItem.setEntirePath(points);
        pathItem.closed = isClosed;
        pathItem.move(frontmostItem, ElementPlacement.PLACEBEFORE);
        pathItem.filled = false;
        pathItem.stroked = true;
        pathItem.strokeColor = createBlackColor();
        pathItem.strokeWidth = AUTO_TABLE_STROKE_WIDTH_PT;
        /* 角が欠けないようにマイター結合にする / Use miter joins so the corners stay square */
        pathItem.strokeJoin = StrokeJoin.MITERENDJOIN;
        return pathItem;
    }

    /**
     * テキストのうち、いちばん大きい文字サイズを返す（テキストごとに先頭の文字のサイズで見る）
     * @param {TextFrame[]} textFrames - 対象のテキスト
     * @returns {number} 文字サイズ（pt）。文字が無ければ 0
     */
    function getMaxTextSize(textFrames) {
        var maxSize = 0;
        for (var i = 0; i < textFrames.length; i++) {
            if (!textFrames[i].characters.length) continue;
            var textSize = textFrames[i].characters[0].characterAttributes.size;
            if (textSize > maxSize) maxSize = textSize;
        }
        return maxSize;
    }

    /**
     * 数値の合計を返す
     * @param {number[]} values - 足す数値
     * @returns {number} 合計
     */
    function sumNumbers(values) {
        var total = 0;
        for (var i = 0; i < values.length; i++) total += values[i];
        return total;
    }

    /**
     * パスを削除する（作った外枠・罫線をキャンセルで消すとき）
     * @param {PathItem[]} targetPathItems - 削除するパス
     * @returns {void}
     */
    function removePathItems(targetPathItems) {
        for (var i = 0; i < targetPathItems.length; i++) targetPathItems[i].remove();
    }

    // =========================================
    // 状態の保存と復元 / Saving and restoring state
    // =========================================

    /**
     * 編集前のパスの座標・線の有無・線幅・線端・線と塗りのカラーを保存する
     * @param {PathItem[]} targetPathItems - 保存するパス
     * @returns {Object[]} パスごとのアンカーポイントの状態・線の有無・線幅・線端・線と塗りのカラー（線・塗りが無ければ null）
     */
    function savePathState(targetPathItems) {
        var pathStates = [];

        for (var pathIndex = 0; pathIndex < targetPathItems.length; pathIndex++) {
            var pathItem = targetPathItems[pathIndex];
            var pointStates = [];

            for (var pointIndex = 0; pointIndex < pathItem.pathPoints.length; pointIndex++) {
                var pathPoint = pathItem.pathPoints[pointIndex];

                pointStates.push({
                    anchor: [pathPoint.anchor[0], pathPoint.anchor[1]],
                    leftDirection: [pathPoint.leftDirection[0], pathPoint.leftDirection[1]],
                    rightDirection: [pathPoint.rightDirection[0], pathPoint.rightDirection[1]],
                    pointType: pathPoint.pointType
                });
            }

            pathStates.push({
                pathItem: pathItem, pointStates: pointStates, stroked: pathItem.stroked, strokeWidth: pathItem.strokeWidth, strokeCap: pathItem.strokeCap,
                strokeColor: pathItem.stroked ? pathItem.strokeColor : null,
                fillColor: pathItem.filled ? pathItem.fillColor : null
            });
        }

        return pathStates;
    }

    /**
     * 保存しておいた座標・線の有無・線幅・線端・線のカラー・塗りのカラーへ戻す
     * @param {Object[]} pathStates - savePathState() の戻り値
     * @returns {void}
     */
    function restorePathState(pathStates) {
        for (var pathIndex = 0; pathIndex < pathStates.length; pathIndex++) {
            var pathItem = pathStates[pathIndex].pathItem;
            var pointStates = pathStates[pathIndex].pointStates;

            for (var pointIndex = 0; pointIndex < pointStates.length; pointIndex++) {
                var pathPoint = pathItem.pathPoints[pointIndex];
                var pointState = pointStates[pointIndex];

                pathPoint.anchor = [pointState.anchor[0], pointState.anchor[1]];
                pathPoint.leftDirection = [pointState.leftDirection[0], pointState.leftDirection[1]];
                pathPoint.rightDirection = [pointState.rightDirection[0], pointState.rightDirection[1]];
                pathPoint.pointType = pointState.pointType;
            }
            /* ［線幅を調整］で付けた線を外す / Remove the stroke added by "Adjust stroke weight" */
            pathItem.stroked = pathStates[pathIndex].stroked;
            pathItem.strokeWidth = pathStates[pathIndex].strokeWidth;
            pathItem.strokeCap = pathStates[pathIndex].strokeCap;
            if (pathStates[pathIndex].strokeColor) pathItem.strokeColor = pathStates[pathIndex].strokeColor;
            if (pathStates[pathIndex].fillColor) pathItem.fillColor = pathStates[pathIndex].fillColor;
        }
    }

    /**
     * 選択したパスの線を黒に、塗りを元の色の明るさのグレースケールにする（元からの長方形・閉じたパスも含む）
     * @param {Object[]} pathStates - savePathState() の戻り値（元の塗りから換算する）
     * @returns {void}
     */
    function setPathsGrayscale(pathStates) {
        for (var i = 0; i < pathStates.length; i++) {
            var pathItem = pathStates[i].pathItem;
            if (pathItem.stroked) pathItem.strokeColor = createBlackColor();
            if (!pathItem.filled || !pathStates[i].fillColor) continue;
            var grayFill = createGrayscaleColor(pathStates[i].fillColor);
            if (grayFill) pathItem.fillColor = grayFill;
        }
    }

    /**
     * 色を、見た目の明るさが同じグレースケールにする
     * @param {Color} sourceColor - 色
     * @returns {GrayColor|null} グレースケールの色。グラデーション・パターンなど換算できない色は null
     */
    function createGrayscaleColor(sourceColor) {
        var displayRgb = getDisplayRgb(sourceColor);
        if (!displayRgb) return null;
        var luminance = 0.299 * displayRgb[0] + 0.587 * displayRgb[1] + 0.114 * displayRgb[2];
        var grayColor = new GrayColor();
        grayColor.gray = Math.round((1 - luminance) * 1000) / 10;
        return grayColor;
    }

    /**
     * 編集前のテキストの位置と、段落ごとの行揃えを保存する
     * @param {TextFrame[]} textFrames - 保存するテキスト
     * @returns {Object[]} テキストごとの {textFrame, position, justifications, fillColors}（fillColors は色を変えるまで null）
     */
    function saveTextState(textFrames) {
        var textStates = [];
        for (var i = 0; i < textFrames.length; i++) {
            var textFrame = textFrames[i];
            var justifications = [];
            for (var j = 0; j < textFrame.paragraphs.length; j++) {
                justifications.push(textFrame.paragraphs[j].paragraphAttributes.justification);
            }
            textStates.push({
                textFrame: textFrame,
                position: [textFrame.position[0], textFrame.position[1]],
                justifications: justifications,
                fillColors: null
            });
        }
        return textStates;
    }

    /**
     * 保存しておいた行揃えと位置へ戻す（行揃えで字形が動くので、位置はそのあとで戻す）
     * @param {Object[]} textStates - saveTextState() の戻り値
     * @returns {void}
     */
    function restoreTextState(textStates) {
        for (var i = 0; i < textStates.length; i++) {
            var textState = textStates[i];
            if (textState.fillColors) {
                var characters = textState.textFrame.characters;
                for (var k = 0; k < textState.fillColors.length && k < characters.length; k++) {
                    characters[k].characterAttributes.fillColor = textState.fillColors[k];
                }
            }
            var paragraphs = textState.textFrame.paragraphs;
            for (var j = 0; j < textState.justifications.length && j < paragraphs.length; j++) {
                paragraphs[j].paragraphAttributes.justification = textState.justifications[j];
            }
            textState.textFrame.position = [textState.position[0], textState.position[1]];
        }
    }

    /**
     * テキストの文字の塗りを1色にする。初めて変えるときに、文字ごとの元の塗りを textState に控える
     * @param {Object[]} textStates - saveTextState() の戻り値
     * @param {Color} textColor - 塗りの色
     * @returns {void}
     */
    function setTextFillColors(textStates, textColor) {
        for (var i = 0; i < textStates.length; i++) {
            var textState = textStates[i];
            if (!textState.fillColors) {
                textState.fillColors = [];
                var characters = textState.textFrame.characters;
                for (var k = 0; k < characters.length; k++) textState.fillColors.push(characters[k].characterAttributes.fillColor);
            }
            textState.textFrame.textRange.characterAttributes.fillColor = textColor;
        }
    }

    /**
     * 最初のテキストの1文字目の塗りを返す（色見本で表せない塗りなら黒）
     * @param {TextFrame[]} textFrames - 対象のテキスト
     * @returns {Color} 色
     */
    function getFirstTextFillColor(textFrames) {
        for (var i = 0; i < textFrames.length; i++) {
            if (!textFrames[i].characters.length) continue;
            var fillColor = textFrames[i].characters[0].characterAttributes.fillColor;
            return getDisplayRgb(fillColor) ? fillColor : createBlackColor();
        }
        return createBlackColor();
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 選択からテキスト・枠・罫線を集め、ダイアログで均等化・配置を確定する
     * @returns {void}
     */
    function main() {
        var selectedItems = getValidSelection();
        if (!selectedItems) {
            alert(getLabel("alert.noRule"));
            return;
        }

        /* テキストが無くても、外枠・罫線だけを整えられる / Without texts, only the frame and rules are adjusted */
        var textFrames = [];
        var pathItems = [];
        for (var i = 0; i < selectedItems.length; i++) collectItems(selectedItems[i], textFrames, pathItems);
        var hasText = textFrames.length > 0;
        var textGeometries = measureTextGeometries(textFrames);

        /* パスを選ばずテキストだけなら、テキストの並びから外枠と罫線を作る（［OK］以外で閉じたら削除する）
           With texts alone, make a frame and rules from their layout (removed unless confirmed with OK) */
        var autoTablePadding = 0;
        var autoTablePaths = [];
        if (!pathItems.length && hasText) {
            autoTablePadding = getMaxTextSize(textFrames) * AUTO_TABLE_PADDING_EM;
            autoTablePaths = createTableFromTexts(textGeometries, autoTablePadding, selectedItems[0]);
            pathItems = autoTablePaths;
        }

        /* 縦罫だけ（横罫だけ）なら、両端を結ぶ線を足して枠にする（［OK］以外で閉じたら削除する）
           With only vertical (or horizontal) rules, add lines joining their ends to close the frame (removed unless confirmed with OK) */
        var missingFrameLines = autoTablePaths.length ? { lines: [], startsAsRectangle: false } : addMissingFrameLines(pathItems);
        var addedFrameLines = missingFrameLines.lines;
        pathItems = pathItems.concat(addedFrameLines);
        var createdPaths = autoTablePaths.concat(addedFrameLines); /* ［OK］以外で閉じたら削除するパス / paths removed unless confirmed with OK */

        var cellEdges = collectEdges(pathItems);
        if (!cellEdges.vertical.length || !cellEdges.horizontal.length) {
            removePathItems(createdPaths);
            alert(getLabel("alert.noRule"));
            return;
        }

        /* 罫線を動かすとセルの判定がずれるので、先に今のセルを決めておく
           Find each text's cell before moving rules, since moving them changes the result */
        var textCells = collectTextCells(textFrames, textGeometries, cellEdges);

        var rules = findRules(pathItems);
        if (rules) {
            /* ［テキストに合わせる］で使う区画ごとの大きさは、動かす前に測っておく / Measure section sizes for "Fit to text" before anything moves */
            rules.columnSizes = measureContentSizes(textCells, rules, true);
            rules.rowSizes = measureContentSizes(textCells, rules, false);
            rules.hasAddedFrameLines = addedFrameLines.length > 0;
        }
        var verticalRuleCount = rules ? rules.vertical.length : 0;
        var horizontalRuleCount = rules ? rules.horizontal.length : 0;
        var pathState = savePathState(pathItems);
        var textState = saveTextState(textFrames);
        var frameRectangle = null; /* ［外枠を長方形に変換］で作った長方形 / rectangle made by "Convert frame to rectangle" */
        var convertedFrameLines = []; /* ［外枠を4本の線に変換］で作った線 / lines made by "Convert frame to four lines" */
        var roundedFramePreview = null; /* 角丸のプレビュー用に作った外枠の複製（効果は取り消せないので、元は隠しておく） / duplicate of the frame for the round-corner preview (effects cannot be removed, so the original stays hidden) */
        var cellFillItems = [];    /* ［図形を作成］で作ったグループ、またはばらの長方形 / group or loose rectangles made by "Create cell shapes" */
        var cellTints = [];        /* セルごとの塗りの濃さ / fill tint of each cell */
        var cellAreaTexts = [];    /* ［セルごとにエリア内文字にする］で作ったエリア内文字と、隠した元のテキスト / area type made by "Convert to area type per cell" and the hidden source texts */
        var backmostItem = selectedItems[selectedItems.length - 1]; /* 選択は前面→背面の順 / the selection runs front to back */
        var originalBounds = rules ? rules.rectBounds : null; /* 大きさを変える前の外枠の範囲 / frame bounds before resizing */
        var tablePathItems = rules ? getTablePathItems(rules) : []; /* 外枠の大きさに合わせて伸縮するパス / paths scaled with the frame size */

        /**
         * 罫線・テキストを元に戻し、作った長方形・塗り・角丸の複製を消して、隠したパスを表示し直す
         * @returns {void}
         */
        function restoreOriginalState() {
            for (var fillIndex = 0; fillIndex < cellFillItems.length; fillIndex++) cellFillItems[fillIndex].remove();
            cellFillItems = [];
            if (roundedFramePreview) {
                roundedFramePreview.remove();
                roundedFramePreview = null;
                rules.outerRect.hidden = false;
            }
            if (frameRectangle) {
                frameRectangle.remove();
                frameRectangle = null;
                setFrameLinesHidden(rules.frameLines, false);
            }
            if (convertedFrameLines.length) {
                for (var lineIndex = 0; lineIndex < convertedFrameLines.length; lineIndex++) convertedFrameLines[lineIndex].remove();
                convertedFrameLines = [];
                rules.outerRect.hidden = false;
            }
            for (var areaIndex = 0; areaIndex < cellAreaTexts.length; areaIndex++) {
                cellAreaTexts[areaIndex].areaText.remove();
                cellAreaTexts[areaIndex].sourceText.hidden = false;
            }
            cellAreaTexts = [];
            restorePathState(pathState);
            restoreTextState(textState);
            if (rules) rules.rectBounds = originalBounds;
        }

        /**
         * 外枠と罫線を、左上を基準に指定の大きさへ伸縮し、rules.rectBounds を伸縮後の範囲にする
         * @param {number} frameWidth - 外枠の幅（pt）
         * @param {number} frameHeight - 外枠の高さ（pt）
         * @returns {{vertical: Object, horizontal: Object}} mapPosition() に渡す、軸ごとの伸縮
         */
        function resizeFrame(frameWidth, frameHeight) {
            var ratioX = frameWidth / originalBounds.width;
            var ratioY = frameHeight / originalBounds.height;
            if (Math.abs(frameWidth - originalBounds.width) > EPSILON || Math.abs(frameHeight - originalBounds.height) > EPSILON) {
                scalePathItems(tablePathItems, originalBounds.left, originalBounds.top, ratioX, ratioY);
            }
            rules.rectBounds = {
                left: originalBounds.left,
                top: originalBounds.top,
                right: originalBounds.left + frameWidth,
                bottom: originalBounds.top - frameHeight,
                width: frameWidth,
                height: frameHeight
            };
            return {
                vertical: { pathItems: tablePathItems, origin: originalBounds.left, ratio: ratioX },
                horizontal: { pathItems: tablePathItems, origin: originalBounds.top, ratio: ratioY }
            };
        }

        /**
         * 線幅をそろえるときの線幅を返す（最大・最小・平均は開いた時点の線幅から求める）
         * @param {{strokeWidthMode: string, strokeWidth: number}} settings - 設定
         * @returns {number} 線幅（pt）
         */
        function getTargetStrokeWidth(settings) {
            return settings.strokeWidthMode === "specified" ? settings.strokeWidth : strokeWidthStats[settings.strokeWidthMode];
        }

        /**
         * 外枠の線がパスの外へはみ出す分を、左右・上下の合計で返す（線は中央揃えとして、線幅の半分ずつ）。
         * 線幅をそろえる・長方形に変換するときは、そのあとの線幅で求める
         * @param {Object} settings - 設定（matchStrokeWidths・strokeWidthMode・strokeWidth・convertFrame を使う）
         * @returns {{x: number, y: number}} 幅・高さに足す長さ（pt）
         */
        function getFrameStrokeExtents(settings) {
            var extents = frameStrokeExtents;
            if (settings.convertFrame && rules.frameLines) {
                var topLine = getTopFrameLine(rules.frameLines);
                var topWidth = topLine.stroked ? topLine.strokeWidth : 0;
                extents = { x: topWidth, y: topWidth };
            }
            if (!settings.matchStrokeWidths) return extents;
            /* 線の無いパスにも線を付けるので、どの辺も線幅の分 / Paths without a stroke get one too, so every side adds the width */
            var targetWidth = getTargetStrokeWidth(settings);
            return { x: targetWidth, y: targetWidth };
        }

        /**
         * 元の状態に戻したうえで、設定どおりに均等化・配置する
         * @param {{frameWidth: number, frameHeight: number, usePreviewBounds: boolean, verticalSpacing: string, horizontalSpacing: string, matchRuleLengths: boolean, convertFrame: boolean, convertFrameToLines: boolean, roundCorners: boolean, cornerRadius: number, capsule: boolean, matchStrokeWidths: boolean, strokeWidthMode: string, strokeWidth: number, applyStrokeColor: boolean, strokeColor: Color, createCellShapes: boolean, fillMode: string, groupFills: boolean, convertToAreaText: boolean, centerInCells: boolean, justifyCenter: boolean, applyTextColor: boolean, textColor: Color, grayscale: boolean}} settings - 設定（frameWidth・frameHeight・cornerRadius・strokeWidth は pt）
         * @param {boolean} [isFinal] - ［OK］で確定するとき true（角丸の効果を複製ではなく外枠そのものに適用する）
         * @returns {number} セルが見つからず移動しなかったテキストの数
         */
        function applySettings(settings, isFinal) {
            restoreOriginalState();

            var identityScale = { pathItems: [], origin: 0, ratio: 1 };
            var frameScale = { vertical: identityScale, horizontal: identityScale };
            if (rules) {
                /* プレビュー境界では、欄の大きさから線の分を引いたものがパスの大きさ / With preview bounds, the path size is the field size minus the stroke */
                var strokeExtents = settings.usePreviewBounds ? getFrameStrokeExtents(settings) : { x: 0, y: 0 };
                frameScale = resizeFrame(Math.max(settings.frameWidth - strokeExtents.x, MIN_FRAME_SIZE_PT),
                    Math.max(settings.frameHeight - strokeExtents.y, MIN_FRAME_SIZE_PT));
            }
            var positionMap = adjustRuleSpacing(rules, settings);
            if (settings.convertFrame && rules && rules.frameLines) {
                frameRectangle = createFrameRectangle(rules.frameLines, rules.rectBounds);
            } else if (settings.convertFrameToLines && rules && canConvertFrameToLines(rules.outerRect)) {
                convertedFrameLines = createFrameLinesFromRect(rules.outerRect, rules.rectBounds);
            } else if (rules && rules.frameLines) {
                /* 罫線で囲んだ外枠は、角が欠けないよう突出線端にする / A frame drawn with rules gets projecting caps so the corners close */
                setStrokeCaps(rules.frameLines.vertical.concat(rules.frameLines.horizontal), StrokeCap.PROJECTINGENDCAP);
            }
            /* 線幅・カラーは角丸の複製より先に掛け、複製にも引き継がせる / Set before the round-corner duplicate so it inherits them */
            var strokedPathItems = frameRectangle ? tablePathItems.concat([frameRectangle]) : tablePathItems.concat(convertedFrameLines);
            /* ［グレースケール］は［線のカラー］より優先して黒にする / "Grayscale" overrides "Stroke color" with black */
            var strokeColor = settings.grayscale ? createBlackColor() : settings.strokeColor;
            if (settings.matchStrokeWidths && rules) setStrokeWidths(strokedPathItems, getTargetStrokeWidth(settings), strokeColor || createBlackColor());
            if ((settings.grayscale || settings.applyStrokeColor) && strokeColor && rules) setStrokeColors(strokedPathItems, strokeColor);
            /* 外枠・罫線と認識しなかったパスも含め、選択したパスの塗り・線をグレースケールにする / Gray out every selected path, including those not taken as the frame or rules */
            if (settings.grayscale) setPathsGrayscale(pathState);

            /* 角丸は外枠が長方形のときだけ（線4本にしたときは掛けない） / Round corners only when the frame is a rectangle (not after converting it to lines) */
            var frameShape = frameRectangle || ((rules && !convertedFrameLines.length) ? rules.outerRect : null);
            var cornerRadius = 0;
            if (frameShape && settings.capsule) {
                /* カプセル形状は短いほうの辺の半分を半径にする / A capsule uses half the shorter side as the radius */
                var frameBounds = frameShape.geometricBounds;
                cornerRadius = Math.min(frameBounds[2] - frameBounds[0], frameBounds[1] - frameBounds[3]) / 2;
            } else if (frameShape && settings.roundCorners) {
                cornerRadius = settings.cornerRadius;
            }
            if (cornerRadius > 0) {
                /* 作った長方形は消せば戻るので直接、元からある外枠はプレビュー中だけ複製に掛ける
                   The created rectangle is simply removed on restore; an existing frame gets the effect on a duplicate while previewing */
                if (frameShape === rules.outerRect && !isFinal) {
                    /* duplicate() は hidden を引き継ぐので、隠す前に複製する / duplicate() inherits hidden, so duplicate before hiding */
                    roundedFramePreview = rules.outerRect.duplicate();
                    rules.outerRect.hidden = true;
                    frameShape = roundedFramePreview;
                }
                applyRoundCornersEffect(frameShape, cornerRadius);
            }
            if (settings.createCellShapes && rules) {
                cellFillItems = createCellFills(rules, cornerRadius, settings.fillMode, cellTints, backmostItem, settings.groupFills, settings.grayscale);
            }
            /* エリア内文字の複製にも引き継がせるので、配置より先に掛ける / Set before placing so the area type duplicates inherit it */
            if (settings.grayscale) setTextFillColors(textState, createBlackColor());
            else if (settings.applyTextColor && settings.textColor) setTextFillColors(textState, settings.textColor);
            var skippedCount = placeTextsInCells(textCells, settings, positionMap, frameScale);
            if (settings.convertToAreaText && rules) cellAreaTexts = createCellAreaTexts(textCells, positionMap, frameScale, !!isFinal);
            return skippedCount;
        }

        var strokeWidthStats = getStrokeWidthStats(tablePathItems);
        /* 開いた時点の外枠の線のはみ出し（左右・上下の合計） / Stroke overhang of the frame at launch (sum of both sides) */
        var frameStrokeExtents = { x: 0, y: 0 };
        if (rules && rules.outerRect) {
            var outerStrokeWidth = rules.outerRect.stroked ? rules.outerRect.strokeWidth : 0;
            frameStrokeExtents = { x: outerStrokeWidth, y: outerStrokeWidth };
        } else if (rules && rules.frameLines) {
            frameStrokeExtents = { x: getAverageStrokeWidth(rules.frameLines.vertical), y: getAverageStrokeWidth(rules.frameLines.horizontal) };
        }

        /* 合わせるテキストが無ければ等間隔にする。テキストから作った表は、テキストに合わせる
           Without texts there is nothing to fit, so space evenly; a table made from texts fits them */
        var initialSpacingMode = (RULE_SPACING_MODE === "content" && !hasText) ? "even" : RULE_SPACING_MODE;
        if (autoTablePaths.length) initialSpacingMode = "content";

        /* 開いた時点の設定 / Initial settings */
        var initialSettings = {
            frameWidth: rules ? rules.rectBounds.width : 0,
            frameHeight: rules ? rules.rectBounds.height : 0,
            usePreviewBounds: app.preferences.getBooleanPreference("includeStrokeInBounds") === true,
            /* 罫線の無い向きは動かさない / A direction without rules is left as it is */
            verticalSpacing: verticalRuleCount > 0 ? initialSpacingMode : "keep",
            horizontalSpacing: horizontalRuleCount > 0 ? initialSpacingMode : "keep",
            matchRuleLengths: MATCH_RULE_LENGTHS,
            /* 線を2本足して閉じた枠は、長方形にした形で開く / A frame closed with two added lines starts as a rectangle */
            convertFrame: (CONVERT_FRAME_TO_RECT || missingFrameLines.startsAsRectangle) && !!(rules && rules.frameLines),
            convertFrameToLines: CONVERT_FRAME_TO_LINES && !!rules && canConvertFrameToLines(rules.outerRect),
            roundCorners: ROUND_CORNERS,
            cornerRadius: CORNER_RADIUS_PT,
            capsule: CAPSULE_SHAPE,
            matchStrokeWidths: MATCH_STROKE_WIDTHS && tablePathItems.length > 0,
            strokeWidthMode: STROKE_WIDTH_MODE,
            strokeWidth: getMostCommonStrokeWidth(tablePathItems),
            averageStrokeWidth: strokeWidthStats.average,
            applyStrokeColor: APPLY_STROKE_COLOR && tablePathItems.length > 0,
            strokeColor: getFirstStrokeColor(tablePathItems),
            createCellShapes: CREATE_CELL_SHAPES && !!rules,
            fillMode: CELL_FILL_MODE,
            groupFills: GROUP_CELL_FILLS,
            convertToAreaText: CONVERT_TO_AREA_TEXT && hasText && !!rules,
            centerInCells: CENTER_IN_CELLS,
            justifyCenter: JUSTIFY_CENTER,
            applyTextColor: APPLY_TEXT_COLOR && hasText,
            textColor: getFirstTextFillColor(textFrames),
            grayscale: GRAYSCALE
        };

        if (rules && autoTablePaths.length) {
            /* テキストから作った表は、列（行）ごとに「テキスト＋両側の余白」の大きさに詰める
               A table made from texts starts packed: each column (row) is its text plus the padding on both sides */
            initialSettings.frameWidth = sumNumbers(rules.columnSizes) + rules.columnSizes.length * autoTablePadding * 2;
            initialSettings.frameHeight = sumNumbers(rules.rowSizes) + rules.rowSizes.length * autoTablePadding * 2;
        }

        if (rules && initialSettings.usePreviewBounds) {
            /* 欄には線を含めた大きさを入れる / The fields show the size including the stroke */
            var initialExtents = getFrameStrokeExtents(initialSettings);
            initialSettings.frameWidth += initialExtents.x;
            initialSettings.frameHeight += initialExtents.y;
        }

        var rulerUnit = getUnitInfo();
        var strokeUnit = getUnitInfo("strokeUnits");
        var dialogControls = buildDialog(verticalRuleCount, horizontalRuleCount, rules, hasText, rulerUnit, strokeUnit, initialSettings);
        var frameWidthInput = dialogControls.frameWidthInput;
        var frameHeightInput = dialogControls.frameHeightInput;
        var previewBoundsCheckbox = dialogControls.previewBoundsCheckbox;
        var verticalSpacingRadios = dialogControls.verticalSpacingRadios;
        var horizontalSpacingRadios = dialogControls.horizontalSpacingRadios;
        var convertFrameCheckbox = dialogControls.convertFrameCheckbox;
        var convertFrameToLinesCheckbox = dialogControls.convertFrameToLinesCheckbox;
        var cornerRow = dialogControls.cornerRow;
        var roundCornersCheckbox = dialogControls.roundCornersCheckbox;
        var cornerRadiusInput = dialogControls.cornerRadiusInput;
        var capsuleCheckbox = dialogControls.capsuleCheckbox;
        var matchStrokeCheckbox = dialogControls.matchStrokeCheckbox;
        var strokeWidthInput = dialogControls.strokeWidthInput;
        var strokeModeRow = dialogControls.strokeModeRow;
        var strokeModeRadios = dialogControls.strokeModeRadios;
        var specifiedStrokeRadio = strokeModeRadios.specified;
        var strokeWidthInputGroup = dialogControls.strokeWidthInputGroup;
        var applyStrokeColorCheckbox = dialogControls.applyStrokeColorCheckbox;
        var strokeColorSwatch = dialogControls.strokeColorSwatch;
        var createCellShapesCheckbox = dialogControls.createCellShapesCheckbox;
        var fillModeGroup = dialogControls.fillModeGroup;
        var uniformFillRadio = dialogControls.uniformFillRadio;
        var randomFillRadio = dialogControls.randomFillRadio;
        var groupFillsCheckbox = dialogControls.groupFillsCheckbox;
        var convertToAreaTextCheckbox = dialogControls.convertToAreaTextCheckbox;
        var centerInCellsCheckbox = dialogControls.centerInCellsCheckbox;
        var justifyCenterCheckbox = dialogControls.justifyCenterCheckbox;
        var applyTextColorCheckbox = dialogControls.applyTextColorCheckbox;
        var textColorSwatch = dialogControls.textColorSwatch;
        var grayscaleCheckbox = dialogControls.grayscaleCheckbox;

        /**
         * チェックボックスの状態を設定にまとめる（表示前は value を読み戻せないので、ユーザー操作のあとだけ呼ぶ）
         * @returns {Object} applySettings() に渡す設定
         */
        function getCheckedSettings() {
            return {
                frameWidth: frameWidthPt,
                frameHeight: frameHeightPt,
                usePreviewBounds: previewBoundsCheckbox.value,
                verticalSpacing: getCheckedKey(verticalSpacingRadios, "keep"),
                horizontalSpacing: getCheckedKey(horizontalSpacingRadios, "keep"),
                matchRuleLengths: MATCH_RULE_LENGTHS,
                convertFrame: convertFrameCheckbox.value,
                convertFrameToLines: convertFrameToLinesCheckbox.value,
                roundCorners: roundCornersCheckbox.value,
                cornerRadius: cornerRadiusPt,
                capsule: capsuleCheckbox.value,
                matchStrokeWidths: matchStrokeCheckbox.value,
                strokeWidthMode: getCheckedKey(strokeModeRadios, STROKE_WIDTH_MODE),
                strokeWidth: strokeWidthPt,
                applyStrokeColor: applyStrokeColorCheckbox.value,
                strokeColor: strokeColorSwatch.swatchColor,
                createCellShapes: createCellShapesCheckbox.value,
                fillMode: randomFillRadio.value ? "random" : "uniform",
                groupFills: groupFillsCheckbox.value,
                convertToAreaText: convertToAreaTextCheckbox.value,
                centerInCells: centerInCellsCheckbox.value,
                justifyCenter: justifyCenterCheckbox.value,
                applyTextColor: applyTextColorCheckbox.value,
                textColor: textColorSwatch.swatchColor,
                grayscale: grayscaleCheckbox.value
            };
        }

        /**
         * ラジオボタンのうち、選ばれているもののキーを返す
         * @param {Object} radiosByKey - キーごとのラジオボタン
         * @param {string} fallbackKey - どれも選ばれていないときのキー
         * @returns {string} 選ばれているラジオボタンのキー
         */
        function getCheckedKey(radiosByKey, fallbackKey) {
            for (var modeKey in radiosByKey) {
                if (radiosByKey[modeKey].value) return modeKey;
            }
            return fallbackKey;
        }

        /* 有効／無効の切り替え。表示前は checkbox.value を読み戻せないので、状態は引数で受け取る
           Enabling helpers take the state as an argument, since checkbox.value cannot be read back before show() */

        /**
         * ［角を丸くする］［カプセル形状］は、外枠が長方形のとき（閉じたパスで［外枠を4本の線に変換］がオフか、［外枠を長方形に変換］がオン）だけ操作できるようにする。
         * ［カプセル形状］がオンなら半径は自動なので、［角を丸くする］の行はディムにする
         * @param {boolean} isConvertingFrame - ［外枠を長方形に変換］がオンなら true
         * @param {boolean} isConvertingToLines - ［外枠を4本の線に変換］がオンなら true
         * @param {boolean} isCapsule - ［カプセル形状］がオンなら true
         * @returns {void}
         */
        function updateCornerRowEnabled(isConvertingFrame, isConvertingToLines, isCapsule) {
            var canRoundFrame = !!(rules && ((rules.outerRect && !isConvertingToLines) || (rules.frameLines && isConvertingFrame)));
            capsuleCheckbox.enabled = canRoundFrame;
            cornerRow.enabled = canRoundFrame && !isCapsule;
            /* ∧∨は自作描画なので、描き直してディム表示を切り替える / Redraw the custom-drawn stepper to update its dimming */
            redrawSteppersIn(cornerRow);
        }

        /**
         * 塗り方と［グループ化］は、セルの図形を作るときだけ操作できるようにする
         * @param {boolean} isCreating - ［図形を作成］がオンなら true
         * @returns {void}
         */
        function updateCellShapeOptionsEnabled(isCreating) {
            fillModeGroup.enabled = isCreating;
            groupFillsCheckbox.enabled = isCreating;
        }

        /**
         * 線幅の合わせ方は［調整する］がオンのときだけ、欄は［指定］を選んだときだけ操作できるようにする
         * @param {boolean} isMatching - ［調整する］がオンなら true
         * @param {boolean} isSpecified - ［指定］を選んでいるなら true
         * @returns {void}
         */
        function updateStrokeOptionsEnabled(isMatching, isSpecified) {
            strokeModeRow.enabled = isMatching;
            strokeWidthInputGroup.enabled = isMatching && isSpecified;
            /* ∧∨は自作描画なので、描き直してディム表示を切り替える / Redraw the custom-drawn stepper to update its dimming */
            redrawSteppersIn(strokeWidthInputGroup);
        }

        updateCornerRowEnabled(initialSettings.convertFrame, initialSettings.convertFrameToLines, initialSettings.capsule);
        /**
         * ［グレースケール］がオンのあいだは、［線のカラー］［テキストのカラー］を操作できないようにする
         * （行のグループを切るだけでは子がディム表示にならないので、チェックボックスと色見本を直接切る）
         * @param {boolean} isGrayscale - ［グレースケール］がオンなら true
         * @returns {void}
         */
        function updateColorOptionsEnabled(isGrayscale) {
            var colorControls = [applyStrokeColorCheckbox, strokeColorSwatch, applyTextColorCheckbox, textColorSwatch];
            for (var i = 0; i < colorControls.length; i++) colorControls[i].enabled = !isGrayscale;
            redrawStepperGroup(strokeColorSwatch);
            redrawStepperGroup(textColorSwatch);
        }

        updateCellShapeOptionsEnabled(initialSettings.createCellShapes);
        updateColorOptionsEnabled(initialSettings.grayscale);
        updateStrokeOptionsEnabled(initialSettings.matchStrokeWidths, initialSettings.strokeWidthMode === "specified");

        /* 欄の値（pt）。不正な値が入ったら直前の値に戻す / Field values in pt; invalid input falls back to the previous value */
        var frameWidthPt = initialSettings.frameWidth;
        var frameHeightPt = initialSettings.frameHeight;
        var cornerRadiusPt = initialSettings.cornerRadius;
        var strokeWidthPt = initialSettings.strokeWidth;

        /**
         * 長さの欄の入力を読み取り、pt に換算して返す（計算式・別の単位も欄の単位へ換算する）。
         * 欄の表示は小数第2位までなので、表示が前回読んだときのままなら控えた値を使い、丸めた分だけ外枠が伸縮しないようにする
         * @param {EditText} valueInput - 対象の欄
         * @param {number} previousPt - 直前の値（pt）
         * @param {boolean} allowsZero - 0 を受け付けるなら true（半径）。false なら 0 より大きい値だけ（幅・高さ）
         * @returns {number} 読み取った値（pt）。不正な値なら直前の値
         */
        function readLengthInput(valueInput, previousPt, allowsZero) {
            if (valueInput.text === valueInput.readText) return previousPt;
            var inputValue = evaluateArithmetic(valueInput.text, valueInput.stepperGroup.stepOptions.unit);
            if (isNaN(inputValue) || (allowsZero ? inputValue < 0 : inputValue <= 0)) return previousPt;
            valueInput.readText = valueInput.text;
            return unitToPt(inputValue, valueInput.lengthUnit);
        }

        /**
         * 長さ（pt）を欄に書き込み、読み取り済みの表示として控える
         * @param {EditText} valueInput - 対象の欄
         * @param {number} valuePt - 長さ（pt）
         * @param {{label: string, pointsPerUnit: number}} lengthUnit - 欄の単位
         * @returns {void}
         */
        function writeLengthInput(valueInput, valuePt, lengthUnit) {
            valueInput.text = formatLength(valuePt, lengthUnit);
            valueInput.lastValidText = valueInput.text;
            valueInput.readText = valueInput.text;
        }

        /**
         * 幅・高さ・半径・線幅の欄をすべて読み取る
         * @returns {void}
         */
        function readLengthInputs() {
            frameWidthPt = readLengthInput(frameWidthInput, frameWidthPt, false);
            frameHeightPt = readLengthInput(frameHeightInput, frameHeightPt, false);
            cornerRadiusPt = readLengthInput(cornerRadiusInput, cornerRadiusPt, true);
            strokeWidthPt = readLengthInput(strokeWidthInput, strokeWidthPt, true);
        }

        /**
         * プレビューを更新する（プレビューは常にオン。［キャンセル］で元に戻す）
         * @returns {void}
         */
        function updatePreview() {
            applySettings(getCheckedSettings());
            app.redraw();
        }

        /**
         * 間隔のラジオボタンのクリック処理（Option／Alt キーでもう一方の向きも同じにする）
         * @param {string} modeKey - クリックした並べ方（"even" / "content" / "keep"）
         * @param {Object} otherRadios - もう一方の向きのラジオボタン
         * @returns {void}
         */
        function handleSpacingRadioClick(modeKey, otherRadios) {
            if (ScriptUI.environment.keyboardState.altKey && otherRadios[modeKey].enabled && otherRadios[modeKey].parent.enabled) {
                /* 代入では同じグループのほかのラジオが外れるとは限らないので、すべて入れ直す / Assignment may not clear the siblings, so set them all */
                for (var otherKey in otherRadios) otherRadios[otherKey].value = otherKey === modeKey;
            }
            updatePreview();
        }

        /**
         * 間隔のラジオボタンに、クリック処理をつなぐ
         * @param {Object} spacingRadios - つなぐ向きのラジオボタン
         * @param {Object} otherRadios - もう一方の向きのラジオボタン
         * @returns {void}
         */
        function wireSpacingRadios(spacingRadios, otherRadios) {
            for (var modeKey in spacingRadios) {
                spacingRadios[modeKey].modeKey = modeKey;
                spacingRadios[modeKey].onClick = function () {
                    handleSpacingRadioClick(this.modeKey, otherRadios);
                };
            }
        }

        wireSpacingRadios(verticalSpacingRadios, horizontalSpacingRadios);
        wireSpacingRadios(horizontalSpacingRadios, verticalSpacingRadios);
        convertFrameCheckbox.onClick = function () {
            updateCornerRowEnabled(convertFrameCheckbox.value, convertFrameToLinesCheckbox.value, capsuleCheckbox.value);
            updatePreview();
        };
        convertFrameToLinesCheckbox.onClick = function () {
            updateCornerRowEnabled(convertFrameCheckbox.value, convertFrameToLinesCheckbox.value, capsuleCheckbox.value);
            updatePreview();
        };
        roundCornersCheckbox.onClick = updatePreview;
        capsuleCheckbox.onClick = function () {
            updateCornerRowEnabled(convertFrameCheckbox.value, convertFrameToLinesCheckbox.value, capsuleCheckbox.value);
            updatePreview();
        };
        previewBoundsCheckbox.onClick = function () {
            /* 外枠の見た目の大きさは変えず、欄の値を線の分だけ増減する / Keep the frame as it is; add or subtract the stroke in the fields */
            readLengthInputs();
            var strokeExtents = getFrameStrokeExtents(getCheckedSettings());
            var direction = previewBoundsCheckbox.value ? 1 : -1;
            frameWidthPt += strokeExtents.x * direction;
            frameHeightPt += strokeExtents.y * direction;
            writeLengthInput(frameWidthInput, frameWidthPt, rulerUnit);
            writeLengthInput(frameHeightInput, frameHeightPt, rulerUnit);
            updatePreview();
        };
        /**
         * 線幅の［調整する］・合わせ方のクリック処理。［指定］の欄は別のグループにあるので、ラジオボタンの排他もここでそろえる
         * @param {RadioButton} [clickedRadio] - クリックされたラジオボタン（［調整する］のときは省く）
         * @returns {void}
         */
        function handleStrokeOptionClick(clickedRadio) {
            if (clickedRadio) {
                for (var modeKey in strokeModeRadios) strokeModeRadios[modeKey].value = strokeModeRadios[modeKey] === clickedRadio;
            }
            updateStrokeOptionsEnabled(matchStrokeCheckbox.value, specifiedStrokeRadio.value);
            updatePreview();
        }

        applyStrokeColorCheckbox.onClick = updatePreview;
        strokeColorSwatch.onColorChange = function () {
            /* 色を選んだら適用するものとしてオンにする / Picking a color means applying it */
            applyStrokeColorCheckbox.value = true;
            updatePreview();
        };
        matchStrokeCheckbox.onClick = function () {
            handleStrokeOptionClick();
        };
        for (var strokeModeKey in strokeModeRadios) {
            strokeModeRadios[strokeModeKey].onClick = function () {
                handleStrokeOptionClick(this);
            };
        }

        var lengthInputs = [frameWidthInput, frameHeightInput, cornerRadiusInput, strokeWidthInput];
        for (var inputIndex = 0; inputIndex < lengthInputs.length; inputIndex++) {
            /* 開いた時点の表示は初期値そのものとして扱う / The initial text stands for the exact initial value */
            lengthInputs[inputIndex].readText = lengthInputs[inputIndex].text;
        }

        /**
         * 欄の値を読み直してプレビューを更新する（∧∨・↑↓キー・直接入力のあと）
         * @returns {void}
         */
        function handleLengthChange() {
            readLengthInputs();
            updatePreview();
        }

        /**
         * 直接入力をそろえる addSteppedField() の onChange のあとで、プレビューを更新する
         * @param {EditText} valueInput - 対象の欄
         * @returns {void}
         */
        function chainLengthOnChange(valueInput) {
            var normalizeInput = valueInput.onChange;
            valueInput.onChange = function () {
                normalizeInput();
                handleLengthChange();
            };
        }

        /**
         * チェックボックスの横の欄（半径・線幅）の直接入力をそろえ、プレビューを更新する
         * @param {EditText} valueInput - 対象の欄
         * @returns {void}
         */
        function wireCheckboxLengthOnChange(valueInput) {
            valueInput.onChange = function () {
                /* 数値でなければ直前の値に戻し、下限と単位をそろえる / Revert non-numbers; apply the minimum and the unit */
                var stepOptions = valueInput.stepperGroup.stepOptions;
                var inputValue = evaluateArithmetic(valueInput.text, stepOptions.unit);
                if (isNaN(inputValue)) valueInput.text = valueInput.lastValidText;
                else writeSteppedValue(valueInput, inputValue, stepOptions);
                handleLengthChange();
            };
        }

        chainLengthOnChange(frameWidthInput);
        chainLengthOnChange(frameHeightInput);
        wireCheckboxLengthOnChange(cornerRadiusInput);
        wireCheckboxLengthOnChange(strokeWidthInput);
        for (inputIndex = 0; inputIndex < lengthInputs.length; inputIndex++) {
            /* 入力中も1文字ごとにプレビューする（数値として読めない途中の入力は直前の値のまま） / Preview on every keystroke; incomplete input keeps the previous value */
            lengthInputs[inputIndex].onChanging = handleLengthChange;
            lengthInputs[inputIndex].stepperGroup.stepOptions.onStep = handleLengthChange;
        }
        uniformFillRadio.onClick = updatePreview;
        randomFillRadio.onClick = updatePreview;
        createCellShapesCheckbox.onClick = function () {
            updateCellShapeOptionsEnabled(createCellShapesCheckbox.value);
            updatePreview();
        };
        groupFillsCheckbox.onClick = updatePreview;
        convertToAreaTextCheckbox.onClick = updatePreview;
        centerInCellsCheckbox.onClick = updatePreview;
        justifyCenterCheckbox.onClick = updatePreview;
        applyTextColorCheckbox.onClick = updatePreview;
        grayscaleCheckbox.onClick = function () {
            updateColorOptionsEnabled(grayscaleCheckbox.value);
            updatePreview();
        };
        textColorSwatch.onColorChange = function () {
            /* 色を選んだら適用するものとしてオンにする / Picking a color means applying it */
            applyTextColorCheckbox.value = true;
            updatePreview();
        };

        var skippedCount = 0;
        dialogControls.btnOK.onClick = function () {
            /* 欄を確定せずに［OK］を押したときも、入力中の値を使う / Use the value being typed even when OK is pressed without committing it */
            readLengthInputs();
            skippedCount = applySettings(getCheckedSettings(), true);
            app.redraw();
            dialogControls.mainDialog.close(1);
        };
        dialogControls.btnCancel.onClick = function () {
            dialogControls.mainDialog.close(0);
        };

        /* 「キャンセル」の文字では Esc の取消ボタンと認識されない / "キャンセル" is not recognized as the Esc button */
        dialogControls.mainDialog.cancelElement = dialogControls.btnCancel;

        /* 初回のプレビュー（プレビューは常にオン） / Initial preview (the preview is always on) */
        applySettings(initialSettings);
        app.redraw();

        addVersionFooter(dialogControls.mainDialog);
        prepareDialogWindow(dialogControls.mainDialog, SCRIPT_NAME);
        /* 表は横に長く、選択範囲を避けると画面の端まで追いやられるので、避けずに前回の位置で開く
           Tables are wide, so avoiding the selection pushes the dialog to the screen edge; open at the last location instead */
        dialogControls.mainDialog.dialogWindowState.selectionSpan = null;

        /* Esc など［OK］以外で閉じたときも元に戻す / Restore however the dialog is closed, unless by OK */
        if (dialogControls.mainDialog.show() !== 1) {
            restoreOriginalState();
            removePathItems(createdPaths);
            app.redraw();
            return;
        }

        /* 変換を確定したら、隠しておいた枠の罫線・長方形を削除する / Once the conversion is confirmed, delete the hidden frame rules or rectangle */
        if (frameRectangle) removeFrameLines(rules.frameLines);
        if (convertedFrameLines.length) rules.outerRect.remove();
        /* エリア内文字にしたテキストの元を削除し、枠をセルに合わせて天地を中央にする / Delete the source texts of the area type, fit it to the cells and center it vertically */
        for (var areaIndex = 0; areaIndex < cellAreaTexts.length; areaIndex++) cellAreaTexts[areaIndex].sourceText.remove();
        if (cellAreaTexts.length && !finishCellAreaTexts(cellAreaTexts)) alert(getLabel("alert.areaTextActionFailed"));

        if (skippedCount) alert(getLabel("alert.skipped", { count: skippedCount }));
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
    // ボタン行（再利用パーツ）ここまで / End of the reusable button row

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
     * ダイアログを組み立てる
     * @param {number} verticalRuleCount - 見つかった縦罫の数
     * @param {number} horizontalRuleCount - 見つかった横罫の数
     * @param {Object|null} rules - findRules() の戻り値
     * @param {boolean} hasText - テキストを選択しているなら true（false なら［テキスト］パネルと［テキストに合わせる］を無効にする）
     * @param {{label: string, pointsPerUnit: number}} rulerUnit - 定規の単位
     * @param {{label: string, pointsPerUnit: number}} strokeUnit - 線の単位
     * @param {{frameWidth: number, frameHeight: number, usePreviewBounds: boolean, verticalSpacing: string, horizontalSpacing: string, matchRuleLengths: boolean, convertFrame: boolean, convertFrameToLines: boolean, roundCorners: boolean, cornerRadius: number, capsule: boolean, matchStrokeWidths: boolean, strokeWidthMode: string, strokeWidth: number, averageStrokeWidth: number, applyStrokeColor: boolean, strokeColor: Color, createCellShapes: boolean, fillMode: string, groupFills: boolean, centerInCells: boolean, justifyCenter: boolean, applyTextColor: boolean, textColor: Color, grayscale: boolean}} initialSettings - コントロールの初期値（strokeWidth・averageStrokeWidth は pt。strokeColor は線のあるパスが無ければ null）
     * @returns {{mainDialog: Window, frameWidthInput: EditText, frameHeightInput: EditText, previewBoundsCheckbox: Checkbox, verticalSpacingRadios: Object, horizontalSpacingRadios: Object, convertFrameCheckbox: Checkbox, convertFrameToLinesCheckbox: Checkbox, cornerRow: Group, roundCornersCheckbox: Checkbox, cornerRadiusInput: EditText, capsuleCheckbox: Checkbox, matchStrokeCheckbox: Checkbox, strokeModeRow: Group, strokeModeRadios: Object, strokeWidthInputGroup: Group, strokeWidthInput: EditText, applyStrokeColorCheckbox: Checkbox, strokeColorSwatch: Group, createCellShapesCheckbox: Checkbox, fillModeGroup: Group, uniformFillRadio: RadioButton, randomFillRadio: RadioButton, groupFillsCheckbox: Checkbox, centerInCellsCheckbox: Checkbox, justifyCenterCheckbox: Checkbox, applyTextColorCheckbox: Checkbox, textColorSwatch: Group, grayscaleCheckbox: Checkbox, btnCancel: Button, btnOK: Button}} ダイアログとコントロール
     */
    function buildDialog(verticalRuleCount, horizontalRuleCount, rules, hasText, rulerUnit, strokeUnit, initialSettings) {
        var hasFrameLines = !!(rules && rules.frameLines);
        var mainDialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(mainDialog);

        /* 2カラム：左に［縦罫の間隔］［横罫の間隔］［線のカラーと線幅］［テキスト］、右に［大きさ］［外枠］［セル］ / Two columns: Vertical / Horizontal Rule Spacing, Stroke Color and Weight and Text on the left, Size, Frame and Cells on the right */
        var columnsGroup = mainDialog.add("group");
        columnsGroup.orientation = "row";
        columnsGroup.alignChildren = ["fill", "top"];
        columnsGroup.spacing = COLUMN_SPACING;
        var leftColumn = columnsGroup.add("group");
        var rightColumn = columnsGroup.add("group");
        setupColumn(leftColumn);
        setupColumn(rightColumn);

        var sizePanel = rightColumn.add("panel", undefined, getLabel("panel.size"));
        setupPanel(sizePanel, 6);
        sizePanel.enabled = !!rules;
        /* 幅・高さの項目名は長いほうの幅にそろえて右揃え / Size labels share the wider label's width, right-aligned */
        var sizeLabelWidth = Math.max(
            mainDialog.graphics.measureString(labelText("fieldLabel.frameWidth"))[0],
            mainDialog.graphics.measureString(labelText("fieldLabel.frameHeight"))[0]);
        var frameWidthInput = addLengthField(sizePanel, "fieldLabel.frameWidth", sizeLabelWidth, initialSettings.frameWidth, rulerUnit);
        var frameHeightInput = addLengthField(sizePanel, "fieldLabel.frameHeight", sizeLabelWidth, initialSettings.frameHeight, rulerUnit);
        /* 大きさの欄との間を少し空ける（コントロールには margins が無いのでグループで包む）
           Leave a little space below the size fields (controls have no margins, so wrap it in a group) */
        var previewBoundsGroup = sizePanel.add("group");
        previewBoundsGroup.alignChildren = ["left", "center"];
        previewBoundsGroup.margins = [0, PREVIEW_BOUNDS_TOP_GAP, 0, 0];
        var previewBoundsCheckbox = addOptionCheckbox(previewBoundsGroup,
            "checkbox.previewBounds", "tooltip.previewBounds", true, initialSettings.usePreviewBounds);

        var framePanel = rightColumn.add("panel", undefined, getLabel("panel.frame"));
        setupPanel(framePanel, 6);
        var convertFrameCheckbox = addOptionCheckbox(framePanel,
            "checkbox.convertFrame", "tooltip.convertFrame", hasFrameLines, initialSettings.convertFrame);
        var convertFrameToLinesCheckbox = addOptionCheckbox(framePanel,
            "checkbox.convertFrameToLines", "tooltip.convertFrameToLines", !!rules && canConvertFrameToLines(rules.outerRect), initialSettings.convertFrameToLines);
        var cornerRowControls = addCheckboxLengthRow(framePanel, "checkbox.roundCorners", "tooltip.roundCorners",
            initialSettings.roundCorners, initialSettings.cornerRadius, rulerUnit);
        var cornerRow = cornerRowControls.row;
        cornerRowControls.input.characters = CORNER_RADIUS_FIELD_CHARS;
        var capsuleCheckbox = addOptionCheckbox(framePanel, "checkbox.capsule", "tooltip.capsule", true, initialSettings.capsule);
        framePanel.enabled = !!rules;

        var verticalSpacingRadios = addSpacingPanel(leftColumn, "panel.verticalSpacing",
            verticalRuleCount > 0, hasText, initialSettings.verticalSpacing);
        var horizontalSpacingRadios = addSpacingPanel(leftColumn, "panel.horizontalSpacing",
            horizontalRuleCount > 0, hasText, initialSettings.horizontalSpacing);

        var strokePanel = leftColumn.add("panel", undefined, getLabel("panel.stroke"));
        setupPanel(strokePanel, 6);
        strokePanel.enabled = !!rules;

        var matchStrokeCheckbox = addOptionCheckbox(strokePanel,
            "checkbox.matchStrokeWidths", "tooltip.matchStrokeWidths", true, initialSettings.matchStrokeWidths);
        /* ［調整する］に従うので少し字下げする / Indented under "Adjust" */
        var strokeModeRow = strokePanel.add("group");
        strokeModeRow.orientation = "column";
        strokeModeRow.alignChildren = ["left", "center"];
        strokeModeRow.spacing = 6;
        strokeModeRow.margins = [SUB_OPTION_INDENT, 0, 0, 0];
        var strokeModeRadios = {
            max: addOptionRadio(strokeModeRow, "radio.strokeWidthMax", "tooltip.strokeWidthMax"),
            min: addOptionRadio(strokeModeRow, "radio.strokeWidthMin", "tooltip.strokeWidthMin"),
            average: addOptionRadio(strokeModeRow, "radio.strokeWidthAverage", "tooltip.strokeWidthAverage")
        };
        /* 平均は割り切れないことが多いので、合わせる値を項目名に添える / The average is rarely a round number, so show it in the label */
        strokeModeRadios.average.text = getLabel("radio.strokeWidthAverage", { width: formatLength(initialSettings.averageStrokeWidth, strokeUnit) });
        /* ［指定］の右に欄を置くため別のグループに入れる（排他は onClick でそろえる）
           "Specified" sits in its own row beside the field, so exclusivity is handled in onClick */
        var specifiedStrokeRow = strokeModeRow.add("group");
        setupRow(specifiedStrokeRow, "left", 6);
        strokeModeRadios.specified = addOptionRadio(specifiedStrokeRow, "radio.strokeWidthSpecified", "tooltip.strokeWidthSpecified");
        strokeModeRadios[initialSettings.strokeWidthMode].value = true;
        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var strokeWidthInputGroup = specifiedStrokeRow.add("group");
        setupRow(strokeWidthInputGroup, "left", 0);
        var strokeWidthInput;
        var strokeStepper = addStepper(strokeWidthInputGroup, function () { return strokeWidthInput; },
            { step: 1, min: 0, unit: getLengthUnitSuffix(strokeUnit) });
        strokeWidthInput = strokeWidthInputGroup.add("edittext", undefined, formatLength(initialSettings.strokeWidth, strokeUnit));
        strokeWidthInput.characters = 6;
        strokeWidthInput.helpTip = getLabel("tooltip.strokeWidthSpecified");
        strokeWidthInput.lastValidText = strokeWidthInput.text;
        strokeWidthInput.lengthUnit = strokeUnit;
        bindSteppedArrowKeys(strokeWidthInput, strokeStepper);
        /* 線のカラーはパネルの最下部 / Stroke color sits at the bottom of the panel */
        var strokeColorRow = strokePanel.add("group");
        setupRow(strokeColorRow, "left", 8);
        /* 線幅の項目と離す / Set apart from the stroke weight options */
        strokeColorRow.margins = [0, STROKE_COLOR_TOP_GAP, 0, 0];
        var applyStrokeColorCheckbox = addOptionCheckbox(strokeColorRow,
            "checkbox.applyStrokeColor", "tooltip.applyStrokeColor", true, initialSettings.applyStrokeColor);
        var strokeColorSwatch = addColorSwatch(strokeColorRow, "tooltip.strokeColor");
        if (initialSettings.strokeColor) strokeColorSwatch.swatchColor = initialSettings.strokeColor;

        var cellsPanel = rightColumn.add("panel", undefined, getLabel("panel.cells"));
        setupPanel(cellsPanel, 6);

        var createCellShapesCheckbox = addOptionCheckbox(cellsPanel,
            "checkbox.createCellShapes", "tooltip.createCellShapes", !!rules, initialSettings.createCellShapes);
        /* ラジオは同じ親の中だけ排他になるので、2つを1つのグループに入れる / Radios are exclusive only within one parent, so keep both in one group */
        /* 「塗り : ○ 同じ濃さ（K15） ○ ランダムな濃さ」を置き、［図形を作成］に従うので少し字下げする
           "Fill: (o) Same tint (o) Random tints", indented under "Create cell shapes" */
        var fillModeGroup = cellsPanel.add("group");
        setupRow(fillModeGroup, "left", 8);
        fillModeGroup.alignChildren = ["left", "top"];
        fillModeGroup.margins = [SUB_OPTION_INDENT, 0, 0, 0];
        fillModeGroup.add("statictext", undefined, labelText("fieldLabel.fill"));
        var fillRadioGroup = fillModeGroup.add("group");
        fillRadioGroup.orientation = "column";
        fillRadioGroup.alignChildren = ["left", "top"];
        fillRadioGroup.spacing = 6;
        var uniformFillRadio = fillRadioGroup.add("radiobutton", undefined, getLabel("radio.uniformFill", { tint: FILL_UNIFORM_TINT }));
        uniformFillRadio.helpTip = getLabel("tooltip.uniformFill", { tint: FILL_UNIFORM_TINT });
        var randomFillRadio = fillRadioGroup.add("radiobutton", undefined, getLabel("radio.randomFill"));
        randomFillRadio.helpTip = getLabel("tooltip.randomFill", { min: FILL_TINT_MIN, max: FILL_TINT_MAX });
        randomFillRadio.value = initialSettings.fillMode === "random";
        uniformFillRadio.value = !randomFillRadio.value;
        var groupFillsCheckbox = addOptionCheckbox(cellsPanel,
            "checkbox.groupFills", "tooltip.groupFills", true, initialSettings.groupFills);
        /* 塗りの項目と離す（コントロールには margins が無いのでグループで包む）
           Set apart from the fill options (controls have no margins, so wrap it in a group) */
        var areaTextGroup = cellsPanel.add("group");
        areaTextGroup.alignChildren = ["left", "center"];
        areaTextGroup.margins = [0, AREA_TEXT_TOP_GAP, 0, 0];
        var convertToAreaTextCheckbox = addOptionCheckbox(areaTextGroup,
            "checkbox.convertToAreaText", "tooltip.convertToAreaText", hasText && !!rules, initialSettings.convertToAreaText);

        var optionsPanel = rightColumn.add("panel", undefined, getLabel("panel.options"));
        setupPanel(optionsPanel, 6);

        var grayscaleCheckbox = addOptionCheckbox(optionsPanel,
            "checkbox.grayscale", "tooltip.grayscale", true, initialSettings.grayscale);

        var textPanel = leftColumn.add("panel", undefined, getLabel("panel.text"));
        setupPanel(textPanel, 6);
        textPanel.enabled = hasText;

        var centerInCellsCheckbox = addOptionCheckbox(textPanel,
            "checkbox.centerInCells", "tooltip.centerInCells", true, initialSettings.centerInCells);
        var justifyCenterCheckbox = addOptionCheckbox(textPanel,
            "checkbox.justifyCenter", "tooltip.justifyCenter", true, initialSettings.justifyCenter);
        var textColorRow = textPanel.add("group");
        setupRow(textColorRow, "left", 8);
        /* 配置の項目と離す / Set apart from the placement options */
        textColorRow.margins = [0, TEXT_COLOR_TOP_GAP, 0, 0];
        var applyTextColorCheckbox = addOptionCheckbox(textColorRow,
            "checkbox.applyTextColor", "tooltip.applyTextColor", true, initialSettings.applyTextColor);
        var textColorSwatch = addColorSwatch(textColorRow, "tooltip.textColor");
        textColorSwatch.swatchColor = initialSettings.textColor;

        var buttonRow = addButtonRow(mainDialog);
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"));
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"));
        alignRightOnlyButtonRow(buttonRow);

        return {
            mainDialog: mainDialog,
            frameWidthInput: frameWidthInput,
            frameHeightInput: frameHeightInput,
            previewBoundsCheckbox: previewBoundsCheckbox,
            verticalSpacingRadios: verticalSpacingRadios,
            horizontalSpacingRadios: horizontalSpacingRadios,
            convertFrameCheckbox: convertFrameCheckbox,
            convertFrameToLinesCheckbox: convertFrameToLinesCheckbox,
            cornerRow: cornerRow,
            roundCornersCheckbox: cornerRowControls.checkbox,
            cornerRadiusInput: cornerRowControls.input,
            capsuleCheckbox: capsuleCheckbox,
            matchStrokeCheckbox: matchStrokeCheckbox,
            strokeModeRow: strokeModeRow,
            strokeModeRadios: strokeModeRadios,
            strokeWidthInputGroup: strokeWidthInputGroup,
            strokeWidthInput: strokeWidthInput,
            applyStrokeColorCheckbox: applyStrokeColorCheckbox,
            strokeColorSwatch: strokeColorSwatch,
            createCellShapesCheckbox: createCellShapesCheckbox,
            fillModeGroup: fillModeGroup,
            uniformFillRadio: uniformFillRadio,
            randomFillRadio: randomFillRadio,
            groupFillsCheckbox: groupFillsCheckbox,
            convertToAreaTextCheckbox: convertToAreaTextCheckbox,
            centerInCellsCheckbox: centerInCellsCheckbox,
            justifyCenterCheckbox: justifyCenterCheckbox,
            applyTextColorCheckbox: applyTextColorCheckbox,
            textColorSwatch: textColorSwatch,
            grayscaleCheckbox: grayscaleCheckbox,
            btnCancel: btnCancel,
            btnOK: btnOK
        };
    }

    /**
     * ダイアログのカラム（パネルを縦に積むグループ）の共通設定
     * @param {Group} columnGroup - 対象のグループ
     * @returns {void}
     */
    function setupColumn(columnGroup) {
        columnGroup.orientation = "column";
        columnGroup.alignChildren = ["fill", "top"];
        columnGroup.alignment = ["fill", "top"];
        columnGroup.spacing = WINDOW_SPACING;
        columnGroup.margins = 0;
    }

    /**
     * 欄に付ける単位（「20 mm」の「 mm」）を返す
     * @param {{label: string}} lengthUnit - 欄の単位
     * @returns {string} 単位の文字列
     */
    function getLengthUnitSuffix(lengthUnit) {
        return " " + lengthUnit.label;
    }

    /**
     * 長さ（pt）を、定規の単位に換算して単位を付けた欄の文字列にする（小数第2位まで）
     * @param {number} lengthPt - 長さ（pt）
     * @param {{label: string, pointsPerUnit: number}} lengthUnit - 欄の単位
     * @returns {string} 欄に表示する文字列（例 "20 mm"）
     */
    function formatLength(lengthPt, lengthUnit) {
        return formatStepperNumber(ptToUnit(lengthPt, lengthUnit)) + getLengthUnitSuffix(lengthUnit);
    }

    /**
     * 「項目名 : ∧∨[欄]」の長さの欄（幅・高さ）を追加する
     * @param {Panel} parentPanel - 追加先のパネル
     * @param {string} labelPath - 項目名の LABELS パス
     * @param {number} labelWidth - 項目名の幅（右揃え）
     * @param {number} valuePt - 初期値（pt）
     * @param {{label: string, pointsPerUnit: number}} rulerUnit - 定規の単位
     * @returns {EditText} 追加した欄
     */
    function addLengthField(parentPanel, labelPath, labelWidth, valuePt, rulerUnit) {
        var valueInput = addSteppedField(parentPanel, {
            label: labelText(labelPath), labelWidth: labelWidth,
            text: formatLength(valuePt, rulerUnit), characters: 8, step: 1, min: 0.01, unit: getLengthUnitSuffix(rulerUnit)
        });
        valueInput.helpTip = getLabel("tooltip.frameSize");
        valueInput.lengthUnit = rulerUnit;
        return valueInput;
    }

    /**
     * 「□チェックボックス ∧∨[欄]」の行（角丸の半径）を追加する
     * @param {Panel} parentPanel - 追加先のパネル
     * @param {string} checkboxLabelPath - チェックボックスの LABELS パス
     * @param {string} tooltipPath - tooltip の LABELS パス
     * @param {boolean} isChecked - チェックボックスの初期値
     * @param {number} valuePt - 欄の初期値（pt）
     * @param {{label: string, pointsPerUnit: number}} lengthUnit - 欄の単位
     * @returns {{row: Group, checkbox: Checkbox, input: EditText}} 行とチェックボックスと欄
     */
    function addCheckboxLengthRow(parentPanel, checkboxLabelPath, tooltipPath, isChecked, valuePt, lengthUnit) {
        var checkboxRow = parentPanel.add("group");
        setupRow(checkboxRow, "left", 6);
        var rowCheckbox = checkboxRow.add("checkbox", undefined, getLabel(checkboxLabelPath));
        rowCheckbox.helpTip = getLabel(tooltipPath);
        rowCheckbox.value = isChecked === true;
        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var stepperInputGroup = checkboxRow.add("group");
        setupRow(stepperInputGroup, "left", 0);
        var valueInput;
        var rowStepper = addStepper(stepperInputGroup, function () { return valueInput; },
            { step: 1, min: 0, unit: getLengthUnitSuffix(lengthUnit) });
        valueInput = stepperInputGroup.add("edittext", undefined, formatLength(valuePt, lengthUnit));
        valueInput.characters = 6;
        valueInput.helpTip = getLabel(tooltipPath);
        valueInput.lastValidText = valueInput.text;
        valueInput.lengthUnit = lengthUnit;
        bindSteppedArrowKeys(valueInput, rowStepper);
        return { row: checkboxRow, checkbox: rowCheckbox, input: valueInput };
    }

    /**
     * 縦罫・横罫の間隔のパネル（○均等／○テキストに合わせる／○そのまま）を追加する
     * @param {Group} parentColumn - 追加先のカラム
     * @param {string} labelPath - パネル名の LABELS パス
     * @param {boolean} hasRules - その向きの罫線があるなら true（無ければパネルごとディム）
     * @param {boolean} hasText - テキストがあるなら true（無ければ［テキストに合わせる］をディム）
     * @param {string} initialMode - 初期値（"even" / "content" / "keep"）
     * @returns {{even: RadioButton, content: RadioButton, keep: RadioButton}} 並べ方ごとのラジオボタン
     */
    function addSpacingPanel(parentColumn, labelPath, hasRules, hasText, initialMode) {
        var spacingPanel = parentColumn.add("panel", undefined, getLabel(labelPath));
        setupPanel(spacingPanel, 6);
        var spacingRadios = {
            even: addOptionRadio(spacingPanel, "radio.even", "tooltip.even"),
            content: addOptionRadio(spacingPanel, "radio.content", "tooltip.content"),
            keep: addOptionRadio(spacingPanel, "radio.keep", "tooltip.keep")
        };
        spacingRadios[initialMode].value = true;
        /* 合わせるテキストが無ければ［テキストに合わせる］は使えない / Without texts there is nothing to fit */
        spacingRadios.content.enabled = hasText;
        spacingPanel.enabled = hasRules;
        return spacingRadios;
    }

    /**
     * チェックボックスを tooltip 付きで追加する
     * @param {Panel} parentPanel - 追加先のパネル
     * @param {string} labelPath - 表示名の LABELS パス
     * @param {string} tooltipPath - tooltip の LABELS パス
     * @param {boolean} isEnabled - 操作できるかどうか
     * @param {boolean} initialValue - 初期値
     * @returns {Checkbox} 追加したチェックボックス
     */
    function addOptionCheckbox(parentPanel, labelPath, tooltipPath, isEnabled, initialValue) {
        var optionCheckbox = parentPanel.add("checkbox", undefined, getLabel(labelPath));
        optionCheckbox.helpTip = getLabel(tooltipPath);
        optionCheckbox.value = initialValue === true;
        optionCheckbox.enabled = isEnabled;
        return optionCheckbox;
    }

    /**
     * ラジオボタンを tooltip 付きで追加する
     * @param {Group} parentGroup - 追加先のグループ
     * @param {string} labelPath - 表示名の LABELS パス
     * @param {string} tooltipPath - tooltip の LABELS パス
     * @returns {RadioButton} 追加したラジオボタン
     */
    function addOptionRadio(parentGroup, labelPath, tooltipPath) {
        var optionRadio = parentGroup.add("radiobutton", undefined, getLabel(labelPath));
        optionRadio.helpTip = getLabel(tooltipPath);
        return optionRadio;
    }

    /**
     * 色見本を追加する（onDraw で塗る）。クリックで Illustrator 標準のカラーピッカーを開く。
     * 色は .swatchColor に持ち、カラーピッカーで変えたら .isChanged を true にして .onColorChange を呼ぶ
     * @param {Group} parent - 追加先
     * @param {string} tooltipPath - ツールチップのラベルのパス
     * @returns {Group} 色見本
     */
    function addColorSwatch(parent, tooltipPath) {
        var colorSwatch = parent.add("group");
        colorSwatch.preferredSize = COLOR_SWATCH_SIZE;
        colorSwatch.minimumSize = COLOR_SWATCH_SIZE;
        colorSwatch.maximumSize = COLOR_SWATCH_SIZE;
        colorSwatch.helpTip = getLabel(tooltipPath);
        colorSwatch.swatchColor = createBlackColor();
        colorSwatch.isChanged = false;
        colorSwatch.onDraw = function () { drawColorSwatch(colorSwatch); };
        colorSwatch.addEventListener("mousedown", function () {
            if (!colorSwatch.enabled) return;
            /* キャンセルでは渡した色がそのまま返るので、中身を比べて変化を見る / Cancel returns the passed color, so compare */
            var pickedColor = app.showColorPicker(colorSwatch.swatchColor);
            if (!pickedColor || isSameColor(pickedColor, colorSwatch.swatchColor)) return;
            setSwatchColor(colorSwatch, pickedColor);
            colorSwatch.isChanged = true;
            if (typeof colorSwatch.onColorChange === "function") colorSwatch.onColorChange();
        });
        return colorSwatch;
    }

    /**
     * 色見本の色を変えて描き直す
     * @param {Group} colorSwatch - addColorSwatch() で作った色見本
     * @param {Color} swatchColor - 色
     * @returns {void}
     */
    function setSwatchColor(colorSwatch, swatchColor) {
        colorSwatch.swatchColor = swatchColor;
        redrawStepperGroup(colorSwatch);
    }

    /**
     * 色見本を塗る（色が無い・表せないときは白地に赤の斜線）
     * @param {Group} colorSwatch - addColorSwatch() で作った色見本
     * @returns {void}
     */
    function drawColorSwatch(colorSwatch) {
        var swatchGraphics = colorSwatch.graphics;
        var swatchWidth = COLOR_SWATCH_SIZE[0];
        var swatchHeight = COLOR_SWATCH_SIZE[1];
        var displayRgb = getDisplayRgb(colorSwatch.swatchColor);
        /* 操作できないときは薄く描く / Draw faded while disabled */
        var swatchOpacity = colorSwatch.enabled ? 1 : COLOR_SWATCH_DIM_OPACITY;
        swatchGraphics.newPath();
        swatchGraphics.rectPath(0, 0, swatchWidth, swatchHeight);
        swatchGraphics.fillPath(swatchGraphics.newBrush(swatchGraphics.BrushType.SOLID_COLOR, (displayRgb || [1, 1, 1]).concat([swatchOpacity])));
        if (!displayRgb) {
            swatchGraphics.newPath();
            swatchGraphics.moveTo(1, swatchHeight - 1);
            swatchGraphics.lineTo(swatchWidth - 1, 1);
            swatchGraphics.strokePath(swatchGraphics.newPen(swatchGraphics.PenType.SOLID_COLOR, [0.9, 0.1, 0.1, swatchOpacity], 1.5));
        }
        swatchGraphics.newPath();
        swatchGraphics.rectPath(0.5, 0.5, swatchWidth - 1, swatchHeight - 1);
        swatchGraphics.strokePath(swatchGraphics.newPen(swatchGraphics.PenType.SOLID_COLOR, [0.5, 0.5, 0.5, swatchOpacity], 1));
    }

    /**
     * 色見本に塗る RGB（0〜1）を求める。CMYK・グレーは簡易換算、スポットは元の色で、それ以外は null
     * @param {Color} sourceColor - 色
     * @returns {number[]|null} [r, g, b]。色が無い・グラデーション・パターンなら null
     */
    function getDisplayRgb(sourceColor) {
        if (!sourceColor) return null;
        switch (sourceColor.typename) {
            case "RGBColor":
                return [sourceColor.red / 255, sourceColor.green / 255, sourceColor.blue / 255];
            case "CMYKColor":
                var blackRatio = sourceColor.black / 100;
                return [(1 - sourceColor.cyan / 100) * (1 - blackRatio), (1 - sourceColor.magenta / 100) * (1 - blackRatio), (1 - sourceColor.yellow / 100) * (1 - blackRatio)];
            case "GrayColor":
                var grayLevel = 1 - sourceColor.gray / 100;
                return [grayLevel, grayLevel, grayLevel];
            case "SpotColor":
                return getDisplayRgb(sourceColor.spot.color);
            default:
                return null;
        }
    }

    /**
     * 色を比べるための文字列にする（カラーピッカーのキャンセルを見分けるため）
     * @param {Color} sourceColor - 色
     * @returns {string} 型と値をつないだ文字列
     */
    function getColorKey(sourceColor) {
        switch (sourceColor.typename) {
            case "RGBColor": return ["RGB", sourceColor.red, sourceColor.green, sourceColor.blue].join(",");
            case "CMYKColor": return ["CMYK", sourceColor.cyan, sourceColor.magenta, sourceColor.yellow, sourceColor.black].join(",");
            case "GrayColor": return ["Gray", sourceColor.gray].join(",");
            case "SpotColor": return ["Spot", sourceColor.spot.name, sourceColor.tint].join(",");
            default: return sourceColor.typename;
        }
    }

    /**
     * 2つの色が同じかを返す。カラーピッカーは OK でドキュメントのカラーモードの型を返すため、
     * グレー・スポットカラーはドキュメントのカラーモードの値に直して比べる（直せない色は型と値の一致で比べる）
     * @param {Color} firstColor - 色
     * @param {Color} secondColor - 色
     * @returns {boolean} 同じなら true
     */
    function isSameColor(firstColor, secondColor) {
        if (getColorKey(firstColor) === getColorKey(secondColor)) return true;
        var isCmykDocument = (app.activeDocument.documentColorSpace === DocumentColorSpace.CMYK);
        var firstValues = getDocumentColorValues(firstColor, isCmykDocument);
        var secondValues = getDocumentColorValues(secondColor, isCmykDocument);
        if (!firstValues || !secondValues) return false;
        /* 変換の丸めを許す（CMYK は %、RGB は 0〜255）/ allow for rounding in the conversion */
        var tolerance = isCmykDocument ? 0.5 : 1;
        for (var i = 0; i < firstValues.length; i++) {
            if (Math.abs(firstValues[i] - secondValues[i]) > tolerance) return false;
        }
        return true;
    }

    /**
     * 色をドキュメントのカラーモードの値の並びにする（グレー・スポットカラーは換算する）
     * @param {Color} sourceColor - 色
     * @param {boolean} isCmykDocument - CMYK ドキュメントなら true
     * @returns {number[]|null} CMYK なら [C, M, Y, K]、RGB なら [R, G, B]。換算できない色は null
     */
    function getDocumentColorValues(sourceColor, isCmykDocument) {
        switch (sourceColor.typename) {
            case "CMYKColor":
                return isCmykDocument ? [sourceColor.cyan, sourceColor.magenta, sourceColor.yellow, sourceColor.black] : null;
            case "RGBColor":
                return isCmykDocument ? null : [sourceColor.red, sourceColor.green, sourceColor.blue];
            case "GrayColor":
                if (isCmykDocument) return [0, 0, 0, sourceColor.gray];
                var grayLevel = 255 * (1 - sourceColor.gray / 100);
                return [grayLevel, grayLevel, grayLevel];
            case "SpotColor":
                /* 濃度は、CMYK は各版に掛け、RGB は白との間で混ぜる / apply the tint: scale CMYK inks, mix RGB with white */
                var baseValues = getDocumentColorValues(sourceColor.spot.color, isCmykDocument);
                if (!baseValues) return null;
                var tintRatio = sourceColor.tint / 100;
                for (var i = 0; i < baseValues.length; i++) {
                    baseValues[i] = isCmykDocument ? baseValues[i] * tintRatio : 255 - (255 - baseValues[i]) * tintRatio;
                }
                return baseValues;
            default:
                return null;
        }
    }

    /**
     * 黒（グレー100%）を作る。ドキュメントのカラーモードを問わず黒になる
     * @returns {GrayColor} 黒
     */
    function createBlackColor() {
        var blackColor = new GrayColor();
        blackColor.gray = 100;
        return blackColor;
    }

    /* 実行中は［境界線を隠す］でパスの選択表示を隠し、プレビューを見やすくする。終了時（エラーを含む）にもう一度切り替えて戻す
       Toggle Hide Edges while running so the preview is easy to see, and toggle it back on exit (including errors) */
    var togglesEdges = app.documents.length > 0;
    if (togglesEdges) app.executeMenuCommand("edge");
    try {
        main();
    } finally {
        if (togglesEdges) app.executeMenuCommand("edge");
    }

})();
