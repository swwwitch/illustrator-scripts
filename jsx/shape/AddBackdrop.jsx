#target illustrator
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

#targetengine "MyScriptEngine"

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.AddBackdrop
Meta-Default-language=ja
Name=テキストやオブジェクトの背面に図形を敷く
Name[en]=Lay a shape behind text or objects
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=2.2.4
Release-Date=2025-12-23
Tags=shape,シェイプ
X-com.swwwitch-Script-Name=AddBackdrop
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AddBackdrop.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AddBackdrop.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/nc380e26127e8
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/shape/AddBackdrop.jsx
Description-BEGIN
[ja]
選択したテキストやオブジェクトの背面に、正円・スーパー楕円・長方形（角丸・ピル形状・正方形も可）を敷きます。
プリセットで、線・薄い塗り・文字の色の塗りに白い文字などの組み合わせを1クリックで選べます。
[en]
Lays a circle, superellipse or rectangle (optionally rounded, pill-shaped or square) behind the selected text or objects.
Presets pick common looks, such as a stroke, a light fill or white text on a text-color fill, in one click.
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
    "Version": "2.2.4",
    "Name": "テキストやオブジェクトの背面に図形を敷く",
    "X-com.swwwitch-Script-Name": "AddBackdrop",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AddBackdrop.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AddBackdrop.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/nc380e26127e8",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/shape/AddBackdrop.jsx"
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
    var SUPERELLIPSE_EXPONENT     = 2.5;   /* スーパー楕円の指数の初期値（2で円、大きいほど四角に近づく） / Default superellipse exponent */
    var SUPERELLIPSE_EXPONENT_MIN = 2;     /* スライダーの最小（正円） / Slider minimum (a circle) */
    var SUPERELLIPSE_EXPONENT_MAX = 5;     /* スライダーの最大（四角に近い） / Slider maximum (close to a square) */
    var SUPERELLIPSE_POINT_COUNT  = 8;     /* スーパー楕円のアンカー数（既存図形の判定にも使う） / Anchor count, also used for detection */
    var SUPERELLIPSE_HANDLE_RATIO = 0.35;  /* ハンドル長の係数（大きいほど丸い） / Handle length ratio */
    var ONE_CHAR_DIAMETER_RATIO   = 1.5;   /* 1文字モードの直径（文字サイズに対する倍率） / Diameter per font size in single-character mode */
    var DEFAULT_MARGIN_DIVISOR    = 4;     /* マージンの初期値＝短辺÷この値 / Default margin = short side / this */
    var DEFAULT_ROUND_DIVISOR     = 5;     /* 角丸の初期値＝短辺÷この値 / Default corner radius = short side / this */
    var PRESET_TEXT_TINT          = 30;    /* 薄い塗りのプリセットの塗り（文字の色の濃度％） / Fill tint of the light-fill presets, percent of the text color */
    var PRESET_FALLBACK_ROUND_PT  = 4;     /* 角丸のプリセットで、半径が0のときに使う半径（pt） / Radius used by round presets when the field is 0 */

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

    var FIELD_CHARS              = 4;               /* 数値欄の文字数 / Characters of numeric fields */
    var UNIT_FIELD_CHARS         = 5;               /* 単位付きの数値欄（マージン・角丸・線幅）の文字数 / Characters of fields with a length unit */
    var CUSTOM_SWATCH_SIZE       = [36, 18];        /* ［カスタム］の色見本の大きさ / Size of the Custom swatch */
    var SUPERELLIPSE_SLIDER_WIDTH = 100;             /* スーパー楕円のスライダーの幅 / Width of the superellipse slider */
    var CUSTOM_ROW_SPACING       = 6;               /* ［カスタム］と色見本の間隔 / Gap between Custom and its swatch */
    var PRESET_BUTTON_WIDTH      = 48;              /* プリセットのボタンの幅 / Width of a preset button */
    var PRESET_BUTTON_HEIGHT     = 30;              /* プリセットのボタンの高さ / Height of a preset button */
    var UNIFORM_SQUARE_INDENT    = 18;              /* ［大きさを揃える］の字下げ / Indent of Match Sizes under Square */
    var UNIFORM_SQUARE_SPACING   = 2;               /* ［正方形］と［大きさを揃える］の間隔 / Gap between Square and Match Sizes */
    var PRESET_SELECTED_FRAME_COLOR = [0.2, 0.55, 1, 1];   /* 選択中のプリセットの枠（強調色） / Frame of the selected preset (accent) */
    var PRESET_COLUMN_FRAME_COLOR   = isDarkUI() ? [1, 1, 1, 0.45] : [0, 0, 0, 0.4]; /* 形状の列のプリセットの枠 / Frame of presets in the current shape column */
    var PRESET_CIRCLE_ICON_INSET = 4;               /* 正円のプリセットの絵の上下の余白（長方形は7） / Top and bottom inset of circle preset icons (7 for rectangles) */
    var PRESET_BUTTON_SPACING    = 4;               /* プリセットのボタンどうしの間隔 / Spacing between preset buttons */

    /**
     * 縦並びのパネルを追加する
     * @param {Group} parentContainer - 追加先
     * @param {string} panelTitle - パネルの見出し
     * @param {string[]} [childAlignment] - alignChildren（省略時は ["fill", "top"]）
     * @param {number} [spacing] - 要素間隔（省略時は PANEL_SPACING）
     * @returns {Panel} 追加したパネル
     */
    function addPanel(parentContainer, panelTitle, childAlignment, spacing) {
        var createdPanel = parentContainer.add('panel', undefined, panelTitle);
        setupPanel(createdPanel, spacing);
        if (childAlignment) createdPanel.alignChildren = childAlignment;
        return createdPanel;
    }

    /**
     * 縦並びのグループを追加する
     * @param {Group} parentContainer - 追加先
     * @param {string[]} childAlignment - alignChildren
     * @returns {Group} 追加したグループ
     */
    function addColumnGroup(parentContainer, childAlignment) {
        var createdGroup = parentContainer.add('group');
        createdGroup.orientation = 'column';
        createdGroup.alignChildren = childAlignment;
        return createdGroup;
    }

    /**
     * 数値欄を、左に∧∨を付けて追加する。下限・上限は setFieldRange()、増減後の処理は bindNumberField() があとから入れる
     * @param {Group} parentContainer - 追加先
     * @param {string} initialText - 初期値
     * @param {string} tooltipText - ツールチップ
     * @param {Object} [stepOptions] - ∧∨の設定（integer / unit など。省略時は小数あり・単位なし）
     * @returns {EditText} 追加した数値欄（∧∨は .stepperGroup、設定は .stepOptions で参照できる）
     */
    function addNumberField(parentContainer, initialText, tooltipText, stepOptions) {
        var fieldStepOptions = stepOptions || {};
        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var stepperFieldGroup = parentContainer.add('group');
        stepperFieldGroup.orientation = 'row';
        stepperFieldGroup.alignChildren = ['left', 'center'];
        stepperFieldGroup.spacing = 0;
        stepperFieldGroup.margins = 0;
        var field;
        var fieldStepper = addStepper(stepperFieldGroup, function () { return field; }, fieldStepOptions);
        field = stepperFieldGroup.add('edittext', undefined, initialText);
        field.helpTip = tooltipText;
        field.characters = FIELD_CHARS;
        field.stepOptions = fieldStepOptions;
        field.lastValidText = field.text;
        bindSteppedArrowKeys(field, fieldStepper);

        /* 確定時に整数化・範囲・単位をそろえ、数値でなければ直前の値に戻す（計算式は bindSteppedArrowKeys が先に計算済み）
           On commit, normalize the value; revert anything that is not a number */
        field.onChange = function () {
            var value = parseFloat(field.text);
            if (isNaN(value)) {
                field.text = field.lastValidText;
            } else {
                var normalizedValue = clampSteppedValue(fieldStepOptions.integer ? Math.round(value) : value, fieldStepOptions);
                /* 入力どおりの値は桁を丸めずに残す / keep typed precision when nothing needs fixing */
                if (normalizedValue !== value) writeSteppedValue(field, normalizedValue, fieldStepOptions);
                else field.lastValidText = field.text;
            }
            /* 戻した値・計算式の結果がプレビューと違えば反映する / refresh the preview only when the committed text differs from the previewed one */
            if (field.text !== field.previewedText && fieldStepOptions.onStep) fieldStepOptions.onStep(field);
        };
        return field;
    }

    /**
     * 単位付きの数値欄（長さ）を追加する
     * @param {Group} parentContainer - 追加先
     * @param {number} initialValue - 初期値
     * @param {{label: string, pointsPerUnit: number}} fieldUnit - 欄の単位（getUnitInfo() の戻り値）
     * @param {string} tooltipText - ツールチップ
     * @returns {EditText} 追加した数値欄（.fieldUnit で欄の単位を引ける）
     */
    function addLengthField(parentContainer, initialValue, fieldUnit, tooltipText) {
        var lengthField = addNumberField(parentContainer, initialValue + ' ' + fieldUnit.label, tooltipText, { unit: ' ' + fieldUnit.label });
        lengthField.fieldUnit = fieldUnit;
        return lengthField;
    }

    /**
     * 長さの数値欄の値を pt で読む（欄は環境設定の単位で表示している）
     * @param {EditText} lengthField - addLengthField() で作った数値欄
     * @param {number} fallbackValue - 数値にならないときの値（欄の単位）
     * @returns {number} pt の値
     */
    function readLengthPoints(lengthField, fallbackValue) {
        return unitToPt(readFieldNumber(lengthField, fallbackValue), lengthField.fieldUnit);
    }

    /**
     * pt の長さを欄の単位に直して書き込む（小数第1位で丸める）
     * @param {EditText} lengthField - addLengthField() で作った数値欄
     * @param {number} points - pt の値
     * @returns {void}
     */
    function setLengthPoints(lengthField, points) {
        setFieldValue(lengthField, roundToTenth(ptToUnit(points, lengthField.fieldUnit)));
    }

    /**
     * 数値欄に単位付きで値を書き込み、直前の正しい値としても控える
     * @param {EditText} field - addNumberField() で作った数値欄
     * @param {number|string} value - 値
     * @returns {void}
     */
    function setFieldValue(field, value) {
        field.text = String(value) + (field.stepOptions.unit || '');
        field.lastValidText = field.text;
    }

    /**
     * 数値欄の有効／無効を∧∨ごと切り替える（∧∨は自作描画なので描き直してディム表示をそろえる）
     * @param {EditText} field - addNumberField() で作った数値欄
     * @param {boolean} isEnabled - 有効にするなら true
     * @returns {void}
     */
    function setNumberFieldEnabled(field, isEnabled) {
        field.enabled = isEnabled;
        field.stepperGroup.enabled = isEnabled;
        redrawSteppersIn(field.stepperGroup);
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

    // =========================================
    // セッション記憶 / Session memory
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

    /* #targetengine 下の $.global は Illustrator の起動中は残るので、前回の UI 値をここに控える
       $.global survives while Illustrator runs under #targetengine; the last UI values live here */
    var settingsStore = createSettingsStore(SCRIPT_NAME, "session");

    /* 保存する値の既定値。_hasSaved が false の間はダイアログの初期値を使う
       Defaults; while _hasSaved is false the dialog keeps its own initial values */
    var DEFAULT_SETTINGS = {
        _hasSaved: false,
        shape: 'circle',          /* 'circle' | 'superellipse' | 'rect' */
        scale: '90',
        oneChar: false,
        superellipseExponent: '2.5', /* スーパー楕円の指数 / superellipse exponent */
        marginV: '0',
        marginH: '0',
        marginLink: true,
        marginSquare: false,
        uniformSquare: false,
        uniformEllipse: false,
        roundEnable: false,
        roundValue: '2',
        pill: false,
        groupWithText: true,
        exclude: false,
        whiteText: false,
        offsetX: '0',
        offsetY: '0',
        fillOn: true,             /* 塗り / fill */
        strokeOn: false,          /* 線（塗りと両方オンのときは文字の色） / stroke, in the text color when fill is also on */
        strokeWidth: '1',
        colorMode: 'black',       /* 'text' | 'black' | 'white' | 'custom' */
        heightBasis: 'hhh',       /* 'hhh' | 'hyhy' | 'em' */
        multiText: 'each',        /* 'each' | 'group' */
        customColor: '',          /* ［カスタム］の色（"CMYK:0,0,0,50" の形。空ならドキュメントに合わせたグレー） / Custom color, serialized */
        textTint: '100'           /* 文字の色の濃度（％） / tint of the text color, percent */
    };
    /* 前回の値（main で読み込む）/ Previous values, loaded in main */
    var dialogState = null;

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

    /* カテゴリ分けした日英ラベル定義 / Categorized Japanese-English label definitions */
    var LABELS = {
        dialog: {
            title: { ja: "座布団メーカー（背面に図形を敷く）", en: "Backdrop Maker (Add Backdrop)" }
        },
        panel: {
            scale:    { ja: "スケール", en: "Scale" },
            ellipse:  { ja: "楕円", en: "Ellipse" },
            margin:   { ja: "マージン", en: "Margin" },
            round:    { ja: "角丸", en: "Rounded Corners" },
            grouping: { ja: "グループ", en: "Group" },
            heightBasis: { ja: "テキストの天地", en: "Text Height" },
            multiText: { ja: "複数のテキスト", en: "Multiple Texts" },
            preset:    { ja: "プリセット", en: "Presets" },
            offset:   { ja: "位置の調整", en: "Offset" },
            fillStroke: { ja: "塗りと線", en: "Fill & Stroke" },
            color:    { ja: "カラー", en: "Color" }
        },
        fieldLabel: {
            scale:   { ja: "倍率", en: "Scale" },
            marginV: { ja: "上下", en: "Vertical" },
            marginH: { ja: "左右", en: "Horizontal" },
            offsetX: { ja: "X", en: "X" },
            offsetY: { ja: "Y", en: "Y" }
        },
        radio: {
            circle:       { ja: "正円", en: "Circle" },
            superellipse: { ja: "スーパー楕円", en: "Superellipse" },
            textColor:    { ja: "文字の色", en: "Text Color" },
            black:        { ja: "黒", en: "Black" },
            white:        { ja: "白", en: "White" },
            custom:       { ja: "カスタム", en: "Custom" },
            hhh:          { ja: "ディセンダーを除く", en: "Exclude Descenders" },
            hyhy:         { ja: "ディセンダーを含む", en: "Include Descenders" },
            em:           { ja: "仮想ボディ", en: "Em Box" },
            multiEach:    { ja: "それぞれに適用", en: "Apply to Each" },
            multiGroup:   { ja: "グループとして適用", en: "Apply as Group" }
        },
        checkbox: {
            oneChar:       { ja: "1文字", en: "Single Character" },
            fill:          { ja: "塗り", en: "Fill" },
            stroke:        { ja: "線", en: "Stroke" },
            square:        { ja: "正方形", en: "Square" },
            uniformSquare: { ja: "大きさを揃える", en: "Match Sizes" },
            uniformEllipse: { ja: "大きさを揃える", en: "Match Sizes" },
            round:         { ja: "角丸", en: "Round Corners" },
            pill:          { ja: "ピル形状", en: "Pill Shape" },
            groupWithText: { ja: "テキストとグループ化", en: "Group with Text" },
            exclude:       { ja: "中マド処理", en: "Exclude" },
            whiteText:     { ja: "文字を白に", en: "White Text" }
        },
        tooltip: {
            circle:        { ja: "背景を正円にします。", en: "Makes the backdrop a circle." },
            superellipseExponent: {
                ja: "スーパー楕円の丸み（指数）です。2 で正円、大きいほど角の丸い四角に近づきます。",
                en: "Roundness of the superellipse (exponent). 2 is a circle; larger values approach a rounded square."
            },
            superellipse: {
                ja: "背景をスーパー楕円（角の丸い四角に近い形）にします。（S キー）",
                en: "Makes the backdrop a superellipse, between a circle and a rounded square. (S key)"
            },
            scale:         { ja: "対象に対する背景の大きさ（％）です。", en: "Size of the backdrop relative to the selection, in percent." },
            oneChar: {
                ja: "文字サイズを基準に、1文字分の円を作ります。",
                en: "Sizes the circle from the font size to fit a single character."
            },
            marginV:       { ja: "対象の上下に足す余白です。", en: "Space added above and below the selection." },
            marginH:       { ja: "対象の左右に足す余白です。", en: "Space added left and right of the selection." },
            marginLink: {
                ja: "上下と左右の余白を同じ値にそろえます。",
                en: "Uses the same value for the vertical and horizontal margins."
            },
            square:        { ja: "背景を正方形にします。", en: "Makes the backdrop a square." },
            uniformEllipse: {
                ja: "テキストを複数選んで［それぞれに適用］で円を作るとき、いちばん大きい円に大きさを揃えます。",
                en: "When making a circle for each of several texts (Apply to Each), matches every circle to the largest one."
            },
            uniformSquare: {
                ja: "テキストを複数選んで［それぞれに適用］で正方形を作るとき、いちばん大きい正方形に大きさを揃えます。",
                en: "When making a square for each of several texts (Apply to Each), matches every square to the largest one."
            },
            round: {
                ja: "背景の角を丸めます。半径は右の欄で指定します。",
                en: "Rounds the corners of the backdrop. The field on the right sets the radius."
            },
            pill:          { ja: "左右の端を半円にして、丸いピル型にします。", en: "Rounds both ends into a pill shape." },
            hhh: {
                ja: "欧文を「H」に置き換えて測り、ベースラインからキャップハイトまでを天地にします。",
                en: "Measures with Latin letters replaced by \"H\"; the height runs from the baseline to the cap height."
            },
            hyhy: {
                ja: "欧文を「H」と「y」に置き換えて測り、ディセンダーからキャップハイトまでを天地にします。",
                en: "Measures with Latin letters replaced by \"H\" and \"y\"; the height runs from the descender to the cap height."
            },
            em: {
                ja: "文字サイズの枠（仮想ボディ）の上端から下端までを天地にします。和文や記号でも、文字の中身によらず天地がそろいます。",
                en: "The height runs from the top to the bottom of the em box (the font size). Heights match whatever the characters, including Japanese and symbols."
            },
            multiEach: {
                ja: "選択したテキストごとに背景を作ります。",
                en: "Makes a backdrop for each selected text."
            },
            multiGroup: {
                ja: "選択したテキストをまとめて囲む背景を1つ作ります。",
                en: "Makes one backdrop around all the selected texts."
            },
            groupWithText: {
                ja: "背景と対象のテキスト（テキストが無いときは選択の先頭のオブジェクト）を1つのグループにまとめます。",
                en: "Groups the backdrop with the text (or, without text, the frontmost selected object)."
            },
            whiteText: {
                ja: "OK で、対象のテキストの文字の色を白にします。黒や濃い色の背景で使います。",
                en: "On OK, changes the text color of the target text to white. Use it with a black or dark backdrop."
            },
            exclude: {
                ja: "背景と文字を「中マド」にして、文字部分を抜きます。グループ化と［文字の色］がオンになります。\nプレビューには表示されず、OK で適用されます。",
                en: "Knocks the text out of the backdrop using Exclude. Turns on grouping and Text Color.\nNot shown in the preview; applied when you click OK."
            },
            offset:        { ja: "背景の位置を、この値だけずらします。", en: "Nudges the backdrop by this amount." },
            fill:          { ja: "背景に塗りを付けます。", en: "Fills the backdrop." },
            stroke: {
                ja: "背景に線を付けます。太さは右の欄で指定します。塗りと両方オンのときは、線を文字の色にします。",
                en: "Strokes the backdrop. The field on the right sets the weight. With Fill also on, the stroke uses the text color."
            },
            textColor: {
                ja: "文字の色を背景の色に使います。濃度は右の欄で指定します。",
                en: "Uses the text color for the backdrop. The field on the right sets its tint."
            },
            black:         { ja: "背景を黒にします。", en: "Makes the backdrop black." },
            white:         { ja: "背景を白にします。", en: "Makes the backdrop white." },
            custom: {
                ja: "色見本をクリックすると、Illustrator 標準のカラーピッカーで背景の色を選べます。",
                en: "Click the swatch to choose the backdrop color in Illustrator's standard color picker."
            },
            textTint: {
                ja: "［文字の色］を使うときの濃度（％）です。100% で文字と同じ色、小さくするほど薄くなります。",
                en: "Tint of the text color when Text Color is chosen. 100% matches the text; lower values are lighter."
            },
            presetStrokeRect:       { ja: "線・長方形（文字の色）", en: "Stroke, rectangle (text color)" },
            presetStrokeRound:      { ja: "線・角丸（文字の色）", en: "Stroke, rounded corners (text color)" },
            presetStrokePill:       { ja: "線・ピル形状（文字の色）", en: "Stroke, pill shape (text color)" },
            presetStrokeCircle:     { ja: "線・正円（文字の色）", en: "Stroke, circle (text color)" },
            presetTintFillRect:     { ja: "文字の色30%の塗り・長方形", en: "30% text-color fill, rectangle" },
            presetTintFillRound:    { ja: "文字の色30%の塗り・角丸", en: "30% text-color fill, rounded corners" },
            presetTintFillPill:     { ja: "文字の色30%の塗り・ピル形状", en: "30% text-color fill, pill shape" },
            presetTintFillCircle:   { ja: "文字の色30%の塗り・正円", en: "30% text-color fill, circle" },
            presetSolidWhiteRect:   { ja: "文字の色の塗り・長方形（文字を白に）", en: "Text-color fill, rectangle (white text)" },
            presetSolidWhiteRound:  { ja: "文字の色の塗り・角丸（文字を白に）", en: "Text-color fill, rounded corners (white text)" },
            presetSolidWhitePill:   { ja: "文字の色の塗り・ピル形状（文字を白に）", en: "Text-color fill, pill shape (white text)" },
            presetSolidWhiteCircle: { ja: "文字の色の塗り・正円（文字を白に）", en: "Text-color fill, circle (white text)" },
            presetTintRect:         { ja: "文字の色の線と30%の塗り・長方形", en: "Text-color stroke with a 30% fill, rectangle" },
            presetTintRound:        { ja: "文字の色の線と30%の塗り・角丸", en: "Text-color stroke with a 30% fill, rounded corners" },
            presetTintPill:         { ja: "文字の色の線と30%の塗り・ピル形状", en: "Text-color stroke with a 30% fill, pill shape" },
            presetTintCircle:       { ja: "文字の色の線と30%の塗り・正円", en: "Text-color stroke with a 30% fill, circle" },
            transparencyGrid: {
                ja: "透明グリッドの表示／非表示を切り替えます。白い背景の見え方を確かめるときに使います。",
                en: "Toggles the transparency grid, which helps check a white backdrop."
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
            transparencyGrid: { ja: "透明グリッドを表示", en: "Show Transparency Grid" },
            ok:               { ja: "OK", en: "OK" },
            cancel:           { ja: "キャンセル", en: "Cancel" }
        },
        alert: {
            noDocument:    { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            noSelection:   { ja: "オブジェクトを選択してください。", en: "Please select an object." },
            genericError:  { ja: "エラーが発生しました", en: "An error occurred" },
            previewError:  { ja: "プレビュー中にエラーが発生しました", en: "An error occurred during preview" },
            groupFailed:   { ja: "グループ化に失敗しました", en: "Failed to group objects" },
            excludeFailed: { ja: "中マド処理（Exclude）の適用に失敗しました", en: "Failed to apply Pathfinder Exclude" }
        }
    };

    // =========================================
    // 共通処理 / Helpers
    // =========================================

    /**
     * デバッグ用のログを ExtendScript Toolkit のコンソールに出す
     * @param {string} message - ログの内容
     * @returns {void}
     */
    function logDebug(message) {
        $.writeln('[' + SCRIPT_NAME + '] ' + message);
    }

    /**
     * オブジェクトを削除する（失敗してもログを出して続行）
     * @param {PageItem} removableItem - 削除するオブジェクト
     * @param {string} itemLabel - ログに出す名前
     * @returns {void}
     */
    function safeRemove(removableItem, itemLabel) {
        if (!removableItem) return;
        try {
            removableItem.remove();
        } catch (e) {
            logDebug('remove failed (' + itemLabel + '): ' + e);
        }
    }

    /**
     * オブジェクトだけを選択してメニューコマンドを実行し、結果のオブジェクトを返す
     * @param {Document} doc - 対象ドキュメント
     * @param {PageItem} commandTarget - 対象オブジェクト
     * @param {string} menuCommand - executeMenuCommand に渡すコマンド名
     * @returns {PageItem} 実行後に選択されているオブジェクト（取れなければ元のオブジェクト）
     */
    function runMenuCommandOnItem(doc, commandTarget, menuCommand) {
        doc.selection = null;
        commandTarget.selected = true;
        app.executeMenuCommand(menuCommand);
        var resultItem = (doc.selection && doc.selection.length) ? doc.selection[0] : commandTarget;
        doc.selection = null;
        return resultItem;
    }

    /**
     * グループ内のオブジェクトをグループの直前（前面側）へ出す
     * @param {GroupItem} releasedGroup - 解除するグループ
     * @param {PageItem} keepItem - グループに残すオブジェクト
     * @returns {void}
     */
    function releaseGroupChildren(releasedGroup, keepItem) {
        for (var i = releasedGroup.pageItems.length - 1; i >= 0; i--) {
            var childItem = releasedGroup.pageItems[i];
            if (childItem === keepItem) continue;
            childItem.move(releasedGroup, ElementPlacement.PLACEBEFORE);
        }
    }

    /**
     * 小数第1位に丸める
     * @param {number} value - 元の値
     * @returns {number} 丸めた値
     */
    function roundToTenth(value) {
        return Math.round(value * 10) / 10;
    }

    /**
     * グレーのカラーを作る
     * @param {number} grayValue - 濃度（0＝白、100＝黒）
     * @returns {GrayColor} カラー
     */
    function makeGrayColor(grayValue) {
        var grayColor = new GrayColor();
        grayColor.gray = grayValue;
        return grayColor;
    }

    /**
     * 境界 [左, 上, 右, 下] を寸法付きの矩形情報にする
     * @param {number[]} bounds - [左, 上, 右, 下]
     * @returns {{left: number, top: number, right: number, bottom: number, w: number, h: number}} 矩形情報
     */
    function boundsToRect(bounds) {
        return {
            left: bounds[0],
            top: bounds[1],
            right: bounds[2],
            bottom: bounds[3],
            w: bounds[2] - bounds[0],
            h: bounds[1] - bounds[3]
        };
    }

    // =========================================
    // 数値欄 / Numeric fields
    // =========================================

    /**
     * 数値欄に許容範囲を設定する（入力時と∧∨・↑↓キーの両方で使う）
     * @param {EditText} editText - 対象の数値欄
     * @param {number|null} minValue - 最小値（制限しないときは null）
     * @param {number|null} maxValue - 最大値（制限しないときは null）
     * @returns {void}
     */
    function setFieldRange(editText, minValue, maxValue) {
        /* ∧∨の範囲は undefined で「制限なし」 / the stepper treats undefined as unlimited */
        editText.stepOptions.min = (minValue === null) ? undefined : minValue;
        editText.stepOptions.max = (maxValue === null) ? undefined : maxValue;
    }

    /**
     * 数値欄の入力と∧∨・↑↓キーに更新処理をつなぐ（入力中の値も許容範囲に収める）
     * @param {EditText} editText - addNumberField() で作った数値欄
     * @param {Function} onUpdate - 値が変わったときに呼ぶ処理
     * @returns {void}
     */
    function bindNumberField(editText, onUpdate) {
        /**
         * プレビューに使った文字列を控えてから更新処理を呼ぶ（確定時に同じ値で作り直さないため）
         * @returns {void}
         */
        function notifyUpdate() {
            editText.previewedText = editText.text;
            onUpdate();
        }
        editText.onChanging = function () {
            var value = parseFloat(editText.text);
            var clampedValue = clampSteppedValue(value, editText.stepOptions);
            if (!isNaN(value) && clampedValue !== value) setFieldValue(editText, clampedValue);
            notifyUpdate();
        };
        editText.stepOptions.onStep = notifyUpdate;
    }

    // =========================================
    // ラジオボタン / Radio buttons
    // =========================================

    /**
     * ラジオボタンの対応表から、選択中のキーを返す
     * @param {Object} radioMap - キー → RadioButton
     * @param {string} fallbackKey - どれも選ばれていないときのキー
     * @returns {string} 選択中のキー
     */
    function getSelectedRadioKey(radioMap, fallbackKey) {
        for (var key in radioMap) {
            if (radioMap[key].value) return key;
        }
        return fallbackKey;
    }

    /**
     * ラジオボタンの対応表で、指定したキーのボタンだけを選ぶ
     * @param {Object} radioMap - キー → RadioButton
     * @param {string} selectedKey - 選ぶキー
     * @param {string} fallbackKey - selectedKey が対応表に無いときに選ぶキー
     * @returns {void}
     */
    function selectRadioKey(radioMap, selectedKey, fallbackKey) {
        if (!radioMap[selectedKey]) selectedKey = fallbackKey;
        for (var key in radioMap) {
            radioMap[key].value = (key === selectedKey);
        }
    }

    // =========================================
    // 形状 / Shape geometry
    // =========================================

    /**
     * 符号を返す
     * @param {number} value - 対象の値
     * @returns {number} 1 / -1 / 0
     */
    function signOf(value) {
        return ((value > 0) - (value < 0)) || +value;
    }

    /**
     * スーパー楕円のアンカーポイントを、角度で等分して求める
     * @param {number} cx - 中心X
     * @param {number} cy - 中心Y
     * @param {number} width - 幅
     * @param {number} height - 高さ
     * @param {number} exponent - 指数
     * @param {number} pointCount - アンカー数
     * @returns {number[][]} アンカー座標の配列
     */
    function buildSuperellipseAnchorPoints(cx, cy, width, height, exponent, pointCount) {
        var anchors = [];
        for (var i = 0; i < pointCount; i++) {
            var theta = (Math.PI * 2 * i) / pointCount;
            var cosTheta = Math.cos(theta);
            var sinTheta = Math.sin(theta);
            var offsetX = Math.pow(Math.abs(cosTheta), 2 / exponent) * (width / 2) * signOf(cosTheta);
            var offsetY = Math.pow(Math.abs(sinTheta), 2 / exponent) * (height / 2) * signOf(sinTheta);
            anchors.push([cx + offsetX, cy + offsetY]);
        }
        return anchors;
    }

    /**
     * パスをスーパー楕円に置き換え、各アンカーにスムーズなハンドルを付ける
     * @param {PathItem} pathItem - 対象のパス
     * @param {number} cx - 中心X
     * @param {number} cy - 中心Y
     * @param {number} width - 幅
     * @param {number} height - 高さ
     * @param {number} [exponent] - 指数（省略時は SUPERELLIPSE_EXPONENT）
     * @returns {void}
     */
    function morphPathToSuperellipse(pathItem, cx, cy, width, height, exponent) {
        var anchors = buildSuperellipseAnchorPoints(cx, cy, width, height, exponent || SUPERELLIPSE_EXPONENT, SUPERELLIPSE_POINT_COUNT);
        pathItem.setEntirePath(anchors);
        pathItem.closed = true;

        var pathPoints = pathItem.pathPoints;
        var pointCount = anchors.length;
        for (var i = 0; i < pointCount; i++) {
            var prevAnchor = anchors[(i - 1 + pointCount) % pointCount];
            var anchor = anchors[i];
            var nextAnchor = anchors[(i + 1) % pointCount];

            /* 前後のアンカーを結ぶ向きを接線にする / Tangent from the previous to the next anchor */
            var tangentX = nextAnchor[0] - prevAnchor[0];
            var tangentY = nextAnchor[1] - prevAnchor[1];
            var tangentLength = Math.sqrt(tangentX * tangentX + tangentY * tangentY);
            if (tangentLength === 0) continue;
            tangentX /= tangentLength;
            tangentY /= tangentLength;

            /* 短いほうの辺に合わせてハンドル長を決める / Handle length from the shorter neighboring segment */
            var prevLength = Math.sqrt(Math.pow(anchor[0] - prevAnchor[0], 2) + Math.pow(anchor[1] - prevAnchor[1], 2));
            var nextLength = Math.sqrt(Math.pow(nextAnchor[0] - anchor[0], 2) + Math.pow(nextAnchor[1] - anchor[1], 2));
            var handleLength = Math.min(prevLength, nextLength) * SUPERELLIPSE_HANDLE_RATIO;

            pathPoints[i].anchor = anchor;
            pathPoints[i].leftDirection = [anchor[0] - tangentX * handleLength, anchor[1] - tangentY * handleLength];
            pathPoints[i].rightDirection = [anchor[0] + tangentX * handleLength, anchor[1] + tangentY * handleLength];
            pathPoints[i].pointType = PointType.SMOOTH;
        }
    }

    /**
     * ライブ効果「角を丸くする」を適用する
     * @param {PageItem} shapeItem - 対象の図形
     * @param {number} radius - 半径（pt）
     * @returns {void}
     */
    function applyRoundCornersLive(shapeItem, radius) {
        if (!radius || radius <= 0) return;
        try {
            shapeItem.applyEffect('<LiveEffect name="Adobe Round Corners"><Dict data="R radius ' + radius + ' "/></LiveEffect>');
        } catch (e) {
            logDebug('applyRoundCornersLive failed: ' + e);
        }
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
    // 対象の特定 / Target resolution
    // =========================================

    /**
     * 選択から、置き換え対象の既存の背面図形を探す
     * - 単一グループ（テキスト＋図形）を選択しているとき：グループ内のテキスト以外の最初のオブジェクト
     * - 複数選択（テキストまたはグループ＋図形）のとき：最初のパス／複合パス
     * @param {PageItem[]} selectionItems - 選択オブジェクト
     * @param {TextFrame|null} textItem - 対象テキスト
     * @returns {{backdrop: PageItem, enclosingGroup: GroupItem, target: PageItem}} 見つからなければ各値は null
     */
    function findExistingBackdrop(selectionItems, textItem) {
        var backdropMatch = { backdrop: null, enclosingGroup: null, target: null };
        var isTextMode = !!textItem;

        if (selectionItems.length === 1 && selectionItems[0].typename === 'GroupItem' && isTextMode) {
            var outerGroup = selectionItems[0];
            for (var i = 0; i < outerGroup.pageItems.length; i++) {
                var groupChild = outerGroup.pageItems[i];
                if (groupChild === textItem || groupChild.typename === 'TextFrame') continue;
                backdropMatch.backdrop = groupChild;
                backdropMatch.enclosingGroup = outerGroup;
                return backdropMatch;
            }
        }

        if (selectionItems.length >= 2) {
            var otherTargets = [];
            var shapeCandidates = [];
            for (var j = 0; j < selectionItems.length; j++) {
                var selectedItem = selectionItems[j];
                if (selectedItem === textItem) continue;
                if (selectedItem.typename === 'TextFrame' || selectedItem.typename === 'GroupItem') {
                    otherTargets.push(selectedItem);
                } else if (selectedItem.typename === 'PathItem' || selectedItem.typename === 'CompoundPathItem') {
                    shapeCandidates.push(selectedItem);
                }
            }
            if (shapeCandidates.length > 0 && (isTextMode || otherTargets.length > 0)) {
                backdropMatch.backdrop = shapeCandidates[0];
                if (!isTextMode) backdropMatch.target = otherTargets[0];
            }
        }
        return backdropMatch;
    }

    /**
     * 選んだグループのうち、テキストと背面図形をまとめたグループ（前回の結果）から、置き換える背面図形を集める
     * - グループの直下にテキストが1つ以上あり、テキスト以外のオブジェクトがあるもの。テキスト以外の最初のオブジェクトを背面図形とみなす
     * @param {PageItem[]} selectionItems - 選択オブジェクト
     * @returns {Object[]} {backdrop: 背面図形, enclosingGroup: グループ} の配列
     */
    function findGroupedBackdrops(selectionItems) {
        var matches = [];
        for (var i = 0; i < selectionItems.length; i++) {
            var groupItem = selectionItems[i];
            if (groupItem.typename !== 'GroupItem') continue;
            var hasText = false;
            var backdropItem = null;
            for (var j = 0; j < groupItem.pageItems.length; j++) {
                var childItem = groupItem.pageItems[j];
                if (childItem.typename === 'TextFrame') hasText = true;
                else if (!backdropItem) backdropItem = childItem;
            }
            if (hasText && backdropItem) matches.push({ backdrop: backdropItem, enclosingGroup: groupItem });
        }
        return matches;
    }

    /**
     * グループ内から形状判定に使う最初のパスを探す
     * @param {GroupItem} searchedGroup - 対象グループ
     * @returns {PathItem|null} 見つかったパス
     */
    function findFirstPathInGroup(searchedGroup) {
        for (var i = 0; i < searchedGroup.pageItems.length; i++) {
            var childItem = searchedGroup.pageItems[i];
            if (childItem.typename === 'PathItem') return childItem;
            if (childItem.typename === 'CompoundPathItem' && childItem.pathItems.length > 0) return childItem.pathItems[0];
        }
        return null;
    }

    /**
     * 既存の図形から形状の種類を判定する
     * @param {PageItem} backdropItem - 既存の背面図形
     * @returns {string} 'circle' | 'superellipse' | 'rect'
     */
    function detectShapeType(backdropItem) {
        /* プラグインアイテムの中など、パスの情報を読めないものは長方形とみなす / Treat unreadable items (inside plug-in items, etc.) as rectangles */
        try {
            var measuredPath = backdropItem;
            if (backdropItem.typename === 'CompoundPathItem') measuredPath = backdropItem.pathItems[0];
            if (backdropItem.typename === 'GroupItem') {
                measuredPath = findFirstPathInGroup(backdropItem);
                if (!measuredPath) {
                    /* パスが無ければ縦横比で判定 / Without a path, judge by the aspect ratio */
                    var groupRect = boundsToRect(backdropItem.geometricBounds);
                    return (Math.abs(groupRect.w - groupRect.h) < Math.max(groupRect.w, groupRect.h) * 0.05) ? 'circle' : 'rect';
                }
            }
            if (!measuredPath || measuredPath.typename !== 'PathItem') return 'rect';

            var pathPoints = measuredPath.pathPoints;
            if (pathPoints.length === SUPERELLIPSE_POINT_COUNT) return 'superellipse';
            if (pathPoints.length !== 4) return 'rect';

            /* 4点でハンドルがあれば楕円系（正円扱い）、無ければ長方形 / 4 points with handles = ellipse, else rectangle */
            for (var i = 0; i < 4; i++) {
                var anchor = pathPoints[i].anchor;
                var leftHandle = pathPoints[i].leftDirection;
                var rightHandle = pathPoints[i].rightDirection;
                var leftDistance = Math.abs(anchor[0] - leftHandle[0]) + Math.abs(anchor[1] - leftHandle[1]);
                var rightDistance = Math.abs(anchor[0] - rightHandle[0]) + Math.abs(anchor[1] - rightHandle[1]);
                if (leftDistance > 0.5 || rightDistance > 0.5) return 'circle';
            }
            return 'rect';
        } catch (e) {
            return 'rect';
        }
    }

    // =========================================
    // プレビュー / Preview
    // =========================================

    /**
     * プレビューの管理役。作った図形を控えて削除し、隠したオブジェクトを表示に戻して巻き戻す。
     * app.undo() は段数がずれると、ダイアログを開く前の操作（文字の入力など）まで取り消してしまうので使わない
     * Tracks what the preview creates and hides; app.undo() is avoided because a miscounted undo
     * reverts the user's own edits made before the dialog opened
     * @constructor
     */
    function PreviewManager() {
        this.createdItems = [];
        this.hiddenItems = [];

        /**
         * プレビューを1回分実行する
         * @param {Function} previewAction - プレビューの処理（作った図形は track()、隠すものは hideItem() に渡す）
         * @returns {void}
         */
        this.addStep = function (previewAction) {
            try {
                previewAction();
            } catch (e) {
                alert(labelValueText("alert.previewError", e));
            }
            app.redraw();
        };

        /**
         * プレビューで作った図形を控える（巻き戻しで削除する）
         * @param {PageItem} createdItem - 作った図形
         * @returns {PageItem} 渡した図形
         */
        this.track = function (createdItem) {
            this.createdItems.push(createdItem);
            return createdItem;
        };

        /**
         * オブジェクトを一時的に隠す（巻き戻しで表示に戻す。もともと隠れていたものは触らない）
         * @param {PageItem} hiddenItem - 隠すオブジェクト
         * @returns {void}
         */
        this.hideItem = function (hiddenItem) {
            if (hiddenItem.hidden) return;
            hiddenItem.hidden = true;
            this.hiddenItems.push(hiddenItem);
        };

        /**
         * これまでのプレビューをすべて巻き戻す
         * @returns {void}
         */
        this.rollback = function () {
            for (var i = 0; i < this.createdItems.length; i++) safeRemove(this.createdItems[i], 'previewItem');
            for (var j = 0; j < this.hiddenItems.length; j++) {
                try {
                    this.hiddenItems[j].hidden = false;
                } catch (e) {
                    logDebug('preview unhide failed: ' + e);
                }
            }
            this.createdItems = [];
            this.hiddenItems = [];
            app.redraw();
        };

        /**
         * プレビューを巻き戻してから確定処理を実行する
         * @param {Function} finalAction - 確定処理
         * @returns {void}
         */
        this.confirm = function (finalAction) {
            this.rollback();
            finalAction();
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

    // =========================================
    // プリセット / Presets
    // =========================================

    /* プリセットの定義。kind：fill（塗り）・stroke（線）・both（線は文字の色、塗りはカラーの設定）、
       color：text（文字の色）・tint（文字の色の濃度 PRESET_TEXT_TINT％）・black（今は使っていない）、
       corner：square（角なし）・round（角丸）・pill（ピル形状）・circle（正円）、whiteText：文字の色を白にする
       Preset definitions: fill or stroke, color, corner style, and whether to turn the text white */
    var BACKDROP_PRESETS = [
        { key: "presetStrokeRect",       kind: "stroke", color: "text",  corner: "square" },
        { key: "presetStrokeRound",      kind: "stroke", color: "text",  corner: "round" },
        { key: "presetStrokePill",       kind: "stroke", color: "text",  corner: "pill" },
        { key: "presetStrokeCircle",     kind: "stroke", color: "text",  corner: "circle" },
        { key: "presetTintFillRect",     kind: "fill",   color: "tint",  corner: "square" },
        { key: "presetTintFillRound",    kind: "fill",   color: "tint",  corner: "round" },
        { key: "presetTintFillPill",     kind: "fill",   color: "tint",  corner: "pill" },
        { key: "presetTintFillCircle",   kind: "fill",   color: "tint",  corner: "circle" },
        { key: "presetSolidWhiteRect",   kind: "fill",   color: "text",  corner: "square", whiteText: true },
        { key: "presetSolidWhiteRound",  kind: "fill",   color: "text",  corner: "round",  whiteText: true },
        { key: "presetSolidWhitePill",   kind: "fill",   color: "text",  corner: "pill",   whiteText: true },
        { key: "presetSolidWhiteCircle", kind: "fill",   color: "text",  corner: "circle", whiteText: true },
        { key: "presetTintRect",         kind: "both",   color: "tint",  corner: "square" },
        { key: "presetTintRound",        kind: "both",   color: "tint",  corner: "round" },
        { key: "presetTintPill",         kind: "both",   color: "tint",  corner: "pill" },
        { key: "presetTintCircle",       kind: "both",   color: "tint",  corner: "circle" }
    ];
    var PRESET_COLUMN_COUNT = 4; /* プリセットを何列に並べるか（行は線・薄い塗り・文字の色の塗り・線と薄い塗り、列は長方形・角丸・ピル形状・正円） / Columns of the preset grid */

    /**
     * プリセットをダイアログの値に反映する（マージン・線幅・位置などはそのまま）
     * @param {Object} dialogControls - コントロール
     * @param {Object} preset - BACKDROP_PRESETS の要素
     * @returns {void}
     */
    function applyPreset(dialogControls, preset) {
        dialogControls.cbFill.value = (preset.kind !== 'stroke');
        dialogControls.cbStroke.value = (preset.kind !== 'fill');
        /* 濃度を使うプリセット以外は、文字の色を100%に戻す / Other presets reset the tint to 100% */
        setFieldValue(dialogControls.textTintInput, (preset.color === 'tint') ? PRESET_TEXT_TINT : 100);

        /* 文字の色を使うプリセットでも、テキストが無いときは［文字の色］が無効なのでブラック / Black when Text Color is unavailable */
        var useTextColor = (preset.color !== 'black') && dialogControls.rbTextColor.enabled;
        selectRadioKey(dialogControls.colorRadios, useTextColor ? 'text' : 'black', 'black');

        /* 正円のプリセット以外は長方形 / Every preset but the circle ones is a rectangle */
        selectShapeKey(dialogControls, (preset.corner === 'circle') ? 'circle' : 'rect');
        dialogControls.cbSquare.value = false;
        dialogControls.cbPill.value = (preset.corner === 'pill');
        dialogControls.cbRoundEnable.value = (preset.corner === 'round');

        dialogControls.cbExclude.value = false;
        /* テキストが無いときは［文字を白に］が無効なので変えない / Leave White Text alone when it is unavailable */
        if (dialogControls.cbWhiteText.enabled) dialogControls.cbWhiteText.value = !!preset.whiteText;

        syncAllPanels(dialogControls);

        /* 角丸なのに半径が0だと丸く見えないので、既定の半径を入れる / Give a visible radius when it is 0 */
        if (preset.corner === 'round' && readLengthPoints(dialogControls.roundInput, 0) <= 0) {
            setLengthPoints(dialogControls.roundInput, PRESET_FALLBACK_ROUND_PT);
            dialogControls.lastRoundRadius = readFieldNumber(dialogControls.roundInput, 0);
        }
        redrawSteppersIn(dialogControls.dialog);
    }

    /**
     * 今の形状が、プリセットのどの列にあたるか
     * @param {Object} dialogControls - コントロール
     * @returns {string} 'square' | 'round' | 'pill' | 'circle'
     */
    function getPresetColumnKey(dialogControls) {
        if (!dialogControls.isRectangle) return 'circle';
        if (dialogControls.cbPill.value) return 'pill';
        if (dialogControls.cbRoundEnable.value) return 'round';
        return 'square';
    }

    /**
     * ダイアログの今の値が、プリセットとそっくり同じか（プリセットを押したあとに何か変えたら false になる）
     * @param {Object} dialogControls - コントロール
     * @param {Object} preset - BACKDROP_PRESETS の要素
     * @returns {boolean} 同じなら true
     */
    function isPresetCurrent(dialogControls, preset) {
        if (preset.corner !== getPresetColumnKey(dialogControls)) return false;
        if (preset.corner === 'circle' && dialogControls.rbSuperellipse.value) return false;
        if (preset.corner !== 'circle' && dialogControls.cbSquare.value) return false;
        if (dialogControls.cbFill.value !== (preset.kind !== 'stroke')) return false;
        if (dialogControls.cbStroke.value !== (preset.kind !== 'fill')) return false;
        if (dialogControls.cbExclude.value) return false;
        var useTextColor = (preset.color !== 'black') && dialogControls.rbTextColor.enabled;
        if (getSelectedRadioKey(dialogControls.colorRadios, 'black') !== (useTextColor ? 'text' : 'black')) return false;
        if (useTextColor && Math.round(readPercentField(dialogControls.textTintInput, 100)) !== ((preset.color === 'tint') ? PRESET_TEXT_TINT : 100)) return false;
        if (dialogControls.cbWhiteText.enabled && dialogControls.cbWhiteText.value !== !!preset.whiteText) return false;
        return true;
    }

    /**
     * プリセットのボタンの強調の種類（値がそっくり同じなら selected、形状の列が同じなら column）
     * @param {Object} dialogControls - コントロール
     * @param {Object} preset - BACKDROP_PRESETS の要素
     * @returns {string} 'selected' | 'column' | ''
     */
    function getPresetHighlight(dialogControls, preset) {
        if (isPresetCurrent(dialogControls, preset)) return 'selected';
        return (preset.corner === getPresetColumnKey(dialogControls)) ? 'column' : '';
    }

    /**
     * プリセットのボタンをすべて描き直す（強調を今の値に合わせる）
     * @param {Object} dialogControls - コントロール
     * @returns {void}
     */
    function refreshPresetButtons(dialogControls) {
        if (!dialogControls.presetButtons) return;
        for (var i = 0; i < dialogControls.presetButtons.length; i++) redrawStepperGroup(dialogControls.presetButtons[i]);
    }

    /**
     * 角丸長方形のパスを作る（半径0なら長方形。円弧は折れ線で近似）
     * @param {ScriptUIGraphics} iconGraphics - 描画先
     * @param {number} left - 左端
     * @param {number} top - 上端
     * @param {number} width - 幅
     * @param {number} height - 高さ
     * @param {number} radius - 角の半径
     * @returns {void}
     */
    function addRoundedRectPath(iconGraphics, left, top, width, height, radius) {
        iconGraphics.newPath();
        if (radius <= 0) {
            iconGraphics.rectPath(left, top, width, height);
            return;
        }
        var arcSteps = 6; /* 角1つを何本の線分で近似するか / segments per corner */
        /* 角の中心と、その角の円弧の開始角度（度。右が0度、下が90度） / Corner centers and start angles */
        var corners = [
            [left + width - radius, top + height - radius, 0],
            [left + radius, top + height - radius, 90],
            [left + radius, top + radius, 180],
            [left + width - radius, top + radius, 270]
        ];
        for (var i = 0; i < corners.length; i++) {
            for (var k = 0; k <= arcSteps; k++) {
                var angle = (corners[i][2] + 90 * k / arcSteps) * Math.PI / 180;
                var pointX = corners[i][0] + radius * Math.cos(angle);
                var pointY = corners[i][1] + radius * Math.sin(angle);
                if (i === 0 && k === 0) iconGraphics.moveTo(pointX, pointY);
                else iconGraphics.lineTo(pointX, pointY);
            }
        }
        iconGraphics.closePath();
    }

    /**
     * プリセットのボタンの絵を描く（背面図形の形と色に、文字を表す横棒を重ねる）
     * @param {ScriptUIGraphics} iconGraphics - 描画先
     * @param {Object} preset - BACKDROP_PRESETS の要素
     * @param {boolean} isDimmed - 無効なら true
     * @returns {void}
     */
    function drawPresetIcon(iconGraphics, preset, isDimmed) {
        var shapeLeft = 7;
        var shapeTop = 7;
        var shapeWidth = PRESET_BUTTON_WIDTH - 14;
        var shapeHeight = PRESET_BUTTON_HEIGHT - 14;
        if (preset.corner === 'circle') {
            /* 正円は長方形より少し大きく描き、上下左右の中央に置く / Circles are drawn a little larger, centered */
            shapeHeight = PRESET_BUTTON_HEIGHT - PRESET_CIRCLE_ICON_INSET * 2;
            shapeTop = PRESET_CIRCLE_ICON_INSET;
            shapeLeft = (PRESET_BUTTON_WIDTH - shapeHeight) / 2;
            shapeWidth = shapeHeight;
        }
        var cornerRadius = (preset.corner === 'pill' || preset.corner === 'circle') ? shapeHeight / 2 : ((preset.corner === 'round') ? 4 : 0);
        var inkColor = isDimmed ? STEPPER_DIM_CHEVRON_COLOR : STEPPER_CHEVRON_COLOR;
        var textColor = inkColor;

        addRoundedRectPath(iconGraphics, shapeLeft, shapeTop, shapeWidth, shapeHeight, cornerRadius);
        if (preset.kind === 'stroke') {
            iconGraphics.strokePath(iconGraphics.newPen(iconGraphics.PenType.SOLID_COLOR, inkColor, 1.5));
        } else if (preset.kind === 'both') {
            /* 薄い塗りに、文字の色の線 / A light fill with a stroke in the text color */
            iconGraphics.fillPath(iconGraphics.newBrush(iconGraphics.BrushType.SOLID_COLOR, [inkColor[0], inkColor[1], inkColor[2], inkColor[3] * 0.25]));
            addRoundedRectPath(iconGraphics, shapeLeft, shapeTop, shapeWidth, shapeHeight, cornerRadius);
            iconGraphics.strokePath(iconGraphics.newPen(iconGraphics.PenType.SOLID_COLOR, inkColor, 1.5));
        } else {
            /* 文字の色の薄い塗りは、線と同じ色を薄く / A tinted fill is the ink color, lightened */
            var fillColor = (preset.color === 'tint') ? [inkColor[0], inkColor[1], inkColor[2], inkColor[3] * 0.25] : [0, 0, 0, isDimmed ? 0.35 : 1];
            iconGraphics.fillPath(iconGraphics.newBrush(iconGraphics.BrushType.SOLID_COLOR, fillColor));
            /* 文字を白にするプリセットは、文字を白で描く / White-text presets draw the text in white */
            if (preset.whiteText) textColor = [1, 1, 1, isDimmed ? 0.5 : 1];
            else if (preset.color !== 'tint') textColor = [0, 0, 0, isDimmed ? 0.35 : 0.85];
        }

        /* 文字を表す横棒 / A bar standing for the text */
        var barY = shapeTop + shapeHeight / 2;
        iconGraphics.newPath();
        var barInset = (preset.corner === 'circle') ? 6 : 7;
        iconGraphics.moveTo(shapeLeft + barInset, barY);
        iconGraphics.lineTo(shapeLeft + shapeWidth - barInset, barY);
        iconGraphics.strokePath(iconGraphics.newPen(iconGraphics.PenType.SOLID_COLOR, textColor, 2));
    }

    /**
     * プリセットのボタンの地・枠・絵を描く（選択中は強調色の太い枠、形状の列は少し濃い枠）
     * @param {ScriptUIGraphics} buttonGraphics - 描画先
     * @param {Object} preset - BACKDROP_PRESETS の要素
     * @param {boolean} isDimmed - 無効なら true
     * @param {boolean} isPressed - 押下中なら true
     * @param {string} highlight - 'selected' | 'column' | ''
     * @returns {void}
     */
    function drawPresetButton(buttonGraphics, preset, isDimmed, isPressed, highlight) {
        var backColor = isDimmed ? STEPPER_DIM_FILL_COLOR : (isPressed ? STEPPER_PRESSED_COLOR : STEPPER_FILL_COLOR);
        addRoundedRectPath(buttonGraphics, 0.5, 0.5, PRESET_BUTTON_WIDTH - 1, PRESET_BUTTON_HEIGHT - 1, 3);
        buttonGraphics.fillPath(buttonGraphics.newBrush(buttonGraphics.BrushType.SOLID_COLOR, backColor));

        var frameColor = isDimmed ? STEPPER_DIM_FRAME_COLOR : STEPPER_FRAME_COLOR;
        var frameWidth = 1;
        var frameInset = 0.5;
        if (highlight === 'selected') {
            frameColor = PRESET_SELECTED_FRAME_COLOR;
            frameWidth = 2;
            frameInset = 1;
        } else if (highlight === 'column') {
            frameColor = PRESET_COLUMN_FRAME_COLOR;
        }
        addRoundedRectPath(buttonGraphics, frameInset, frameInset, PRESET_BUTTON_WIDTH - frameInset * 2, PRESET_BUTTON_HEIGHT - frameInset * 2, 3);
        buttonGraphics.strokePath(buttonGraphics.newPen(buttonGraphics.PenType.SOLID_COLOR, frameColor, frameWidth));
        drawPresetIcon(buttonGraphics, preset, isDimmed);
    }

    /**
     * プリセットのボタンを1つ追加する（自作描画。押して離したときに onPick を呼ぶ）
     * @param {Group} parentRow - 追加先の行
     * @param {Object} preset - BACKDROP_PRESETS の要素
     * @param {Function} onPick - 選んだときの処理（preset を渡す）
     * @param {Function} getHighlight - 強調の種類を返す処理（preset を渡す。'selected' | 'column' | ''）
     * @returns {Group} 追加したボタン
     */
    function addPresetButton(parentRow, preset, onPick, getHighlight) {
        var presetButton = parentRow.add('group');
        presetButton.margins = 0;
        presetButton.preferredSize = [PRESET_BUTTON_WIDTH, PRESET_BUTTON_HEIGHT];
        presetButton.minimumSize = [PRESET_BUTTON_WIDTH, PRESET_BUTTON_HEIGHT];
        presetButton.maximumSize = [PRESET_BUTTON_WIDTH, PRESET_BUTTON_HEIGHT];
        presetButton.helpTip = getLabel("tooltip." + preset.key);
        presetButton.isPressed = false;

        presetButton.onDraw = function () {
            /* 自作描画は自動でディムにならない。親の無効化も見る / Custom drawing is not dimmed automatically */
            var isDimmed = !isStepperEnabledInTree(presetButton);
            drawPresetButton(presetButton.graphics, preset, isDimmed, presetButton.isPressed, isDimmed ? '' : getHighlight(preset));
        };

        /**
         * 押下状態を変えて描き直す
         * @param {boolean} isPressed - 押下中なら true
         * @returns {void}
         */
        function repaint(isPressed) {
            if (presetButton.isPressed === isPressed) return;
            presetButton.isPressed = isPressed;
            redrawStepperGroup(presetButton);
        }
        presetButton.addEventListener("mousedown", function () {
            if (isStepperEnabledInTree(presetButton)) repaint(true);
        });
        presetButton.addEventListener("mouseup", function () {
            if (!presetButton.isPressed) return;
            repaint(false);
            onPick(preset);
        });
        /* 押したまま外へ出たら選ばない / Leaving while pressed cancels the pick */
        presetButton.addEventListener("mouseout", function () { repaint(false); });
        return presetButton;
    }

    /**
     * プリセットのパネルを追加する（右の列の上、ボタンを PRESET_COLUMN_COUNT 列の格子に並べる）
     * @param {Group} parentColumn - 追加先の列
     * @param {Object} dialogControls - コントロールの格納先（presetButtons と、選んだときの onPresetPick を使う）
     * @returns {void}
     */
    function addPresetPanel(parentColumn, dialogControls) {
        var presetPanel = addPanel(parentColumn, getLabel("panel.preset"), ['center', 'top']);
        var presetGrid = presetPanel.add('group');
        presetGrid.orientation = 'column';
        presetGrid.alignChildren = ['left', 'top'];
        presetGrid.spacing = PRESET_BUTTON_SPACING;
        var presetRow = null;
        dialogControls.presetButtons = [];
        for (var i = 0; i < BACKDROP_PRESETS.length; i++) {
            if (i % PRESET_COLUMN_COUNT === 0) {
                presetRow = presetGrid.add('group');
                presetRow.orientation = 'row';
                presetRow.alignChildren = ['left', 'center'];
                presetRow.spacing = PRESET_BUTTON_SPACING;
            }
            dialogControls.presetButtons.push(addPresetButton(presetRow, BACKDROP_PRESETS[i], function (preset) {
                /* 切り替えたあとの処理は bindDialogEvents() で onPresetPick に入れる / The handler is set in the event wiring */
                if (dialogControls.onPresetPick) dialogControls.onPresetPick(preset);
            }, function (preset) {
                return getPresetHighlight(dialogControls, preset);
            }));
        }
    }

    // =========================================
    // ダイアログ / Dialog
    // =========================================


    /**
     * 楕円パネル（正円／スーパー楕円）を追加する（スケールの下。楕円のときだけ置く）
     * @param {Group} parentColumn - 追加先の列
     * @param {Object} dialogControls - コントロールの格納先
     * @returns {void}
     */
    function addEllipsePanel(parentColumn, dialogControls) {
        dialogControls.ellipsePanel = addPanel(parentColumn, getLabel("panel.ellipse"), null, 6);
        dialogControls.rbCircle = dialogControls.ellipsePanel.add('radiobutton', undefined, getLabel("radio.circle"));
        dialogControls.rbCircle.helpTip = getLabel("tooltip.circle");
        dialogControls.rbSuperellipse = dialogControls.ellipsePanel.add('radiobutton', undefined, getLabel("radio.superellipse"));
        dialogControls.rbSuperellipse.helpTip = getLabel("tooltip.superellipse");
        dialogControls.rbCircle.value = true;
        dialogControls.ellipseRadios = { circle: dialogControls.rbCircle, superellipse: dialogControls.rbSuperellipse };

        /* ［スーパー楕円］の下に字下げして、丸みのスライダーと値を置く / Roundness slider and value, indented under Superellipse */
        var exponentRow = dialogControls.ellipsePanel.add('group');
        exponentRow.orientation = 'row';
        exponentRow.alignChildren = ['left', 'center'];
        exponentRow.margins = [UNIFORM_SQUARE_INDENT, 0, 0, 0];
        dialogControls.superellipseSlider = exponentRow.add('slider', undefined, SUPERELLIPSE_EXPONENT, SUPERELLIPSE_EXPONENT_MIN, SUPERELLIPSE_EXPONENT_MAX);
        dialogControls.superellipseSlider.preferredSize.width = SUPERELLIPSE_SLIDER_WIDTH;
        dialogControls.superellipseSlider.helpTip = getLabel("tooltip.superellipseExponent");
        dialogControls.superellipseValueText = exponentRow.add('statictext', undefined, formatSuperellipseExponent(SUPERELLIPSE_EXPONENT));
        dialogControls.superellipseValueText.characters = 3;
        dialogControls.superellipseValueText.helpTip = getLabel("tooltip.superellipseExponent");

        dialogControls.cbUniformEllipse = dialogControls.ellipsePanel.add('checkbox', undefined, getLabel("checkbox.uniformEllipse"));
        dialogControls.cbUniformEllipse.helpTip = getLabel("tooltip.uniformEllipse");
    }

    /**
     * スーパー楕円の指数をスライダーから読む（0.1 刻みに丸める）
     * @param {Object} dialogControls - コントロール
     * @returns {number} 指数
     */
    function readSuperellipseExponent(dialogControls) {
        var exponentValue = Math.round(dialogControls.superellipseSlider.value * 10) / 10;
        return Math.max(SUPERELLIPSE_EXPONENT_MIN, Math.min(SUPERELLIPSE_EXPONENT_MAX, exponentValue));
    }

    /**
     * スーパー楕円の指数をスライダーと値の表示に入れる（範囲に収め、0.1 刻みに丸める）
     * @param {Object} dialogControls - コントロール
     * @param {number} exponentValue - 指数
     * @returns {void}
     */
    function setSuperellipseExponent(dialogControls, exponentValue) {
        dialogControls.superellipseSlider.value = exponentValue;
        var roundedExponent = readSuperellipseExponent(dialogControls);
        dialogControls.superellipseSlider.value = roundedExponent;
        dialogControls.superellipseValueText.text = formatSuperellipseExponent(roundedExponent);
    }

    /**
     * スーパー楕円の指数を表示用の文字列にする（小数第1位まで）
     * @param {number} exponentValue - 指数
     * @returns {string} 表示（"2.5" など）
     */
    function formatSuperellipseExponent(exponentValue) {
        return (Math.round(exponentValue * 10) / 10).toFixed(1);
    }

    /**
     * スーパー楕円の丸みのスライダーは、［スーパー楕円］のときだけ有効にする
     * @param {Object} dialogControls - コントロール
     * @returns {void}
     */
    function syncSuperellipseSlider(dialogControls) {
        var isSuperellipse = dialogControls.rbSuperellipse.value;
        dialogControls.superellipseSlider.enabled = isSuperellipse;
        dialogControls.superellipseValueText.enabled = isSuperellipse;
    }

    /**
     * 今の形状を返す（長方形か楕円かと、楕円パネルの［正円］［スーパー楕円］から）
     * @param {Object} dialogControls - コントロール
     * @returns {string} 'circle' | 'superellipse' | 'rect'
     */
    function getShapeKey(dialogControls) {
        if (dialogControls.isRectangle) return 'rect';
        return dialogControls.rbSuperellipse.value ? 'superellipse' : 'circle';
    }

    /**
     * 形状を選ぶ（'circle' / 'superellipse' は楕円パネルのラジオも切り替える）
     * @param {Object} dialogControls - コントロール
     * @param {string} shapeKey - 'circle' | 'superellipse' | 'rect'
     * @returns {void}
     */
    function selectShapeKey(dialogControls, shapeKey) {
        dialogControls.isRectangle = (shapeKey === 'rect');
        if (!dialogControls.isRectangle) selectRadioKey(dialogControls.ellipseRadios, shapeKey, 'circle');
    }

    /**
     * スケールパネルを追加する
     * @param {Group} parentColumn - 追加先の列
     * @param {Object} dialogControls - コントロールの格納先
     * @returns {void}
     */
    function addScalePanel(parentColumn, dialogControls) {
        dialogControls.scalePanel = addPanel(parentColumn, getLabel("panel.scale"));

        var scaleRow = dialogControls.scalePanel.add('group');
        scaleRow.add('statictext', undefined, labelText("fieldLabel.scale"));
        dialogControls.scaleInput = addNumberField(scaleRow, '90%', getLabel("tooltip.scale"), { unit: '%' });
        dialogControls.scaleInput.characters = FIELD_CHARS;

        var oneCharRow = dialogControls.scalePanel.add('group');
        oneCharRow.orientation = 'row';
        oneCharRow.alignChildren = ['left', 'center'];
        dialogControls.cbOneChar = oneCharRow.add('checkbox', undefined, getLabel("checkbox.oneChar"));
        dialogControls.cbOneChar.helpTip = getLabel("tooltip.oneChar");
    }

    /**
     * マージンの1行（ラベル・単位付きの数値欄）を追加する
     * @param {Group} parentContainer - 追加先
     * @param {string} labelKey - fieldLabel / tooltip のキー
     * @param {{label: string, pointsPerUnit: number}} rulerUnit - 定規の単位
     * @returns {EditText} 追加した数値欄
     */
    function addMarginRow(parentContainer, labelKey, rulerUnit) {
        var marginRow = parentContainer.add('group');
        marginRow.orientation = 'row';
        marginRow.alignChildren = ['left', 'center'];
        marginRow.spacing = 10;
        marginRow.margins = 0;
        marginRow.add('statictext', undefined, labelText("fieldLabel." + labelKey));
        var marginInput = addLengthField(marginRow, 0, rulerUnit, getLabel("tooltip." + labelKey));
        marginInput.characters = UNIT_FIELD_CHARS;
        return marginInput;
    }

    /**
     * マージンパネルを追加する
     * @param {Group} parentColumn - 追加先の列
     * @param {Object} dialogControls - コントロールの格納先
     * @param {{label: string, pointsPerUnit: number}} rulerUnit - 定規の単位
     * @returns {void}
     */
    function addMarginPanel(parentColumn, dialogControls, rulerUnit) {
        dialogControls.marginPanel = addPanel(parentColumn, getLabel("panel.margin"));

        /* 上下・左右の2行の右に連動アイコンを置く / Put the link icon to the right of the two margin rows */
        var marginBodyRow = dialogControls.marginPanel.add('group');
        marginBodyRow.orientation = 'row';
        marginBodyRow.alignChildren = ['left', 'center'];
        marginBodyRow.spacing = 10;
        marginBodyRow.margins = 0;

        var marginFieldsColumn = addColumnGroup(marginBodyRow, ['left', 'center']);
        marginFieldsColumn.spacing = 10;
        marginFieldsColumn.margins = 0;
        dialogControls.marginVInput = addMarginRow(marginFieldsColumn, 'marginV', rulerUnit);
        dialogControls.marginHInput = addMarginRow(marginFieldsColumn, 'marginH', rulerUnit);

        /* 切り替えたあとの処理は bindDialogEvents() で onToggle に入れる / The toggle handler is set in the event wiring */
        dialogControls.marginLinkToggle = addLinkToggle(marginBodyRow, true, function () {
            if (dialogControls.onMarginLinkToggle) dialogControls.onMarginLinkToggle();
        });
        dialogControls.marginLinkToggle.helpTip = getLabel("tooltip.marginLink");

        /* ［正方形］と［大きさを揃える］は、パネルの間隔より詰めて並べる / Keep Square and Match Sizes closer than the panel spacing */
        var squareGroup = dialogControls.marginPanel.add('group');
        squareGroup.orientation = 'column';
        squareGroup.alignChildren = ['left', 'top'];
        squareGroup.spacing = UNIFORM_SQUARE_SPACING;
        squareGroup.margins = 0;
        dialogControls.cbSquare = squareGroup.add('checkbox', undefined, getLabel("checkbox.square"));
        dialogControls.cbSquare.helpTip = getLabel("tooltip.square");

        /* ［正方形］の下に字下げして置く / Indented under Square */
        var uniformSquareRow = squareGroup.add('group');
        uniformSquareRow.margins = [UNIFORM_SQUARE_INDENT, 0, 0, 0];
        dialogControls.cbUniformSquare = uniformSquareRow.add('checkbox', undefined, getLabel("checkbox.uniformSquare"));
        dialogControls.cbUniformSquare.helpTip = getLabel("tooltip.uniformSquare");
    }

    /**
     * 角丸パネルを追加する
     * @param {Group} parentColumn - 追加先の列
     * @param {Object} dialogControls - コントロールの格納先
     * @param {{label: string, pointsPerUnit: number}} rulerUnit - 定規の単位
     * @returns {void}
     */
    function addRoundPanel(parentColumn, dialogControls, rulerUnit) {
        dialogControls.roundPanel = addPanel(parentColumn, getLabel("panel.round"), ['left', 'top'], 6);

        var roundRow = dialogControls.roundPanel.add('group');
        roundRow.orientation = 'row';
        roundRow.alignChildren = ['left', 'center'];
        dialogControls.cbRoundEnable = roundRow.add('checkbox', undefined, getLabel("checkbox.round"));
        dialogControls.cbRoundEnable.helpTip = getLabel("tooltip.round");
        dialogControls.roundInput = addLengthField(roundRow, 2, rulerUnit, getLabel("tooltip.round"));
        dialogControls.roundInput.characters = UNIT_FIELD_CHARS;
        setFieldRange(dialogControls.roundInput, 0, null); /* 角丸の半径に負の値は使わない / No negative corner radius */
        /* OFF→ON で戻す半径 / Radius restored when rounding is turned back on */
        dialogControls.lastRoundRadius = readFieldNumber(dialogControls.roundInput, 0);

        var pillRow = dialogControls.roundPanel.add('group');
        pillRow.orientation = 'row';
        pillRow.alignChildren = ['left', 'center'];
        dialogControls.cbPill = pillRow.add('checkbox', undefined, getLabel("checkbox.pill"));
        dialogControls.cbPill.helpTip = getLabel("tooltip.pill");
    }

    /**
     * テキストの天地パネル（ディセンダーを除く／含む／仮想ボディ）を追加する
     * @param {Group} parentColumn - 追加先の列
     * @param {Object} dialogControls - コントロールの格納先
     * @returns {void}
     */
    function addHeightBasisPanel(parentColumn, dialogControls) {
        dialogControls.heightBasisPanel = addPanel(parentColumn, getLabel("panel.heightBasis"), null, 6);
        dialogControls.rbHeightHHH = dialogControls.heightBasisPanel.add('radiobutton', undefined, getLabel("radio.hhh"));
        dialogControls.rbHeightHHH.helpTip = getLabel("tooltip.hhh");
        dialogControls.rbHeightHyHy = dialogControls.heightBasisPanel.add('radiobutton', undefined, getLabel("radio.hyhy"));
        dialogControls.rbHeightHyHy.helpTip = getLabel("tooltip.hyhy");
        dialogControls.rbHeightEm = dialogControls.heightBasisPanel.add('radiobutton', undefined, getLabel("radio.em"));
        dialogControls.rbHeightEm.helpTip = getLabel("tooltip.em");
        dialogControls.rbHeightHHH.value = true;
        dialogControls.heightBasisRadios = { hhh: dialogControls.rbHeightHHH, hyhy: dialogControls.rbHeightHyHy, em: dialogControls.rbHeightEm };
    }

    /**
     * 複数のテキストパネル（それぞれに適用／グループとして適用）を追加する（テキストを2つ以上選んだときだけ有効）
     * @param {Group} parentColumn - 追加先の列
     * @param {Object} dialogControls - コントロールの格納先
     * @returns {void}
     */
    function addMultiTextPanel(parentColumn, dialogControls) {
        dialogControls.multiTextPanel = addPanel(parentColumn, getLabel("panel.multiText"), null, 6);
        dialogControls.rbMultiEach = dialogControls.multiTextPanel.add('radiobutton', undefined, getLabel("radio.multiEach"));
        dialogControls.rbMultiEach.helpTip = getLabel("tooltip.multiEach");
        dialogControls.rbMultiGroup = dialogControls.multiTextPanel.add('radiobutton', undefined, getLabel("radio.multiGroup"));
        dialogControls.rbMultiGroup.helpTip = getLabel("tooltip.multiGroup");
        dialogControls.rbMultiEach.value = true;
        dialogControls.multiTextRadios = { each: dialogControls.rbMultiEach, group: dialogControls.rbMultiGroup };
    }

    /**
     * グループパネルを追加する
     * @param {Group} parentColumn - 追加先の列
     * @param {Object} dialogControls - コントロールの格納先
     * @returns {void}
     */
    function addGroupingPanel(parentColumn, dialogControls) {
        var groupingPanel = addPanel(parentColumn, getLabel("panel.grouping"), null, 6);
        dialogControls.cbGroupWithText = groupingPanel.add('checkbox', undefined, getLabel("checkbox.groupWithText"));
        dialogControls.cbGroupWithText.helpTip = getLabel("tooltip.groupWithText");
        dialogControls.cbGroupWithText.value = true;

        dialogControls.cbExclude = groupingPanel.add('checkbox', undefined, getLabel("checkbox.exclude"));
        dialogControls.cbExclude.helpTip = getLabel("tooltip.exclude");
    }

    /**
     * 座標パネル（X / Y のずらし量）を追加する
     * @param {Group} parentColumn - 追加先の列
     * @param {Object} dialogControls - コントロールの格納先
     * @param {{label: string, pointsPerUnit: number}} rulerUnit - 定規の単位
     * @returns {void}
     */
    function addOffsetPanel(parentColumn, dialogControls, rulerUnit) {
        var offsetPanel = addPanel(parentColumn, getLabel("panel.offset"), ['left', 'top']);

        /* X と Y を縦に並べる / Stack X above Y */
        var offsetXRow = offsetPanel.add('group');
        offsetXRow.orientation = 'row';
        offsetXRow.alignChildren = ['left', 'center'];
        offsetXRow.add('statictext', undefined, labelText("fieldLabel.offsetX"));
        dialogControls.offsetXInput = addLengthField(offsetXRow, 0, rulerUnit, getLabel("tooltip.offset"));

        var offsetYRow = offsetPanel.add('group');
        offsetYRow.orientation = 'row';
        offsetYRow.alignChildren = ['left', 'center'];
        offsetYRow.add('statictext', undefined, labelText("fieldLabel.offsetY"));
        dialogControls.offsetYInput = addLengthField(offsetYRow, 0, rulerUnit, getLabel("tooltip.offset"));
    }

    /**
     * 種別パネル（塗り / 線 / 線幅）を追加する
     * @param {Group} parentColumn - 追加先の列
     * @param {Object} dialogControls - コントロールの格納先
     * @param {{label: string, pointsPerUnit: number}} strokeUnit - 線幅の単位
     * @returns {void}
     */
    function addFillStrokePanel(parentColumn, dialogControls, strokeUnit) {
        var fillStrokePanel = addPanel(parentColumn, getLabel("panel.fillStroke"));

        var fillStrokeRow = fillStrokePanel.add('group');
        fillStrokeRow.orientation = 'row';
        fillStrokeRow.alignChildren = ['left', 'center'];
        fillStrokeRow.spacing = 10;

        dialogControls.cbFill = fillStrokeRow.add('checkbox', undefined, getLabel("checkbox.fill"));
        dialogControls.cbFill.helpTip = getLabel("tooltip.fill");
        dialogControls.cbStroke = fillStrokeRow.add('checkbox', undefined, getLabel("checkbox.stroke"));
        dialogControls.cbStroke.helpTip = getLabel("tooltip.stroke");
        dialogControls.cbFill.value = true;

        dialogControls.strokeWidthInput = addLengthField(fillStrokeRow, 1, strokeUnit, getLabel("tooltip.stroke"));
        dialogControls.strokeWidthInput.characters = UNIT_FIELD_CHARS;
        setFieldRange(dialogControls.strokeWidthInput, 0, null);
    }

    /**
     * ［カスタム］の色見本を追加する（クリックで標準のカラーピッカーを開く。選んだ色は dialogControls.customColor）
     * @param {Group} parentRow - 追加先の行
     * @param {Object} dialogControls - コントロールの格納先（customColor を使う。選んだあとは onCustomColorPicked を呼ぶ）
     * @returns {Group} 色見本
     */
    function addCustomSwatch(parentRow, dialogControls) {
        var customSwatch = parentRow.add('group');
        customSwatch.preferredSize = CUSTOM_SWATCH_SIZE;
        customSwatch.minimumSize = CUSTOM_SWATCH_SIZE;
        customSwatch.maximumSize = CUSTOM_SWATCH_SIZE;
        customSwatch.helpTip = getLabel("tooltip.custom");
        customSwatch.onDraw = function () {
            var swatchGraphics = customSwatch.graphics;
            var swatchWidth = customSwatch.size[0];
            var swatchHeight = customSwatch.size[1];
            var isDimmed = !isStepperEnabledInTree(customSwatch);
            var swatchRgb = colorToScreenRgb(dialogControls.customColor);
            swatchGraphics.newPath();
            swatchGraphics.rectPath(0, 0, swatchWidth, swatchHeight);
            swatchGraphics.fillPath(swatchGraphics.newBrush(swatchGraphics.BrushType.SOLID_COLOR, [swatchRgb[0], swatchRgb[1], swatchRgb[2], isDimmed ? 0.4 : 1]));
            swatchGraphics.newPath();
            swatchGraphics.rectPath(0.5, 0.5, swatchWidth - 1, swatchHeight - 1);
            swatchGraphics.strokePath(swatchGraphics.newPen(swatchGraphics.PenType.SOLID_COLOR, [0.5, 0.5, 0.5, 1], 1));
        };
        /* OK なら選んだ色（ドキュメントのカラーモードの型）、キャンセルなら渡した色がそのまま返る
           OK returns the picked color in the document's color mode; Cancel returns the color passed in */
        customSwatch.addEventListener('click', function () {
            if (!isStepperEnabledInTree(customSwatch)) return;
            dialogControls.customColor = app.showColorPicker(dialogControls.customColor);
            redrawStepperGroup(customSwatch);
            if (dialogControls.onCustomColorPicked) dialogControls.onCustomColorPicked();
        });
        return customSwatch;
    }

    /**
     * 色を色見本に描くための RGB（0〜1）にする（CMYK は簡易換算）
     * @param {Color} sourceColor - 色
     * @returns {number[]} [r, g, b]（0〜1）
     */
    function colorToScreenRgb(sourceColor) {
        if (!sourceColor) return [0.5, 0.5, 0.5];
        if (sourceColor.typename === 'RGBColor') return [sourceColor.red / 255, sourceColor.green / 255, sourceColor.blue / 255];
        if (sourceColor.typename === 'GrayColor') return [1 - sourceColor.gray / 100, 1 - sourceColor.gray / 100, 1 - sourceColor.gray / 100];
        if (sourceColor.typename === 'CMYKColor') {
            var keyRemain = 1 - sourceColor.black / 100;
            return [(1 - sourceColor.cyan / 100) * keyRemain, (1 - sourceColor.magenta / 100) * keyRemain, (1 - sourceColor.yellow / 100) * keyRemain];
        }
        return [0.5, 0.5, 0.5];
    }

    /**
     * ［カスタム］の初期色（ドキュメントのカラーモードに合わせた中間のグレー）
     * @returns {RGBColor|CMYKColor} 色
     */
    function createDefaultCustomColor() {
        if (app.activeDocument.documentColorSpace == DocumentColorSpace.RGB) return makeColorFromValues('RGB', [128, 128, 128]);
        return makeColorFromValues('CMYK', [0, 0, 0, 50]);
    }

    /**
     * 色の種類と値から色を作る
     * @param {string} colorSpace - "CMYK" / "RGB" / "Gray"
     * @param {number[]} colorValues - 値
     * @returns {Color|null} 色（作れないときは null）
     */
    function makeColorFromValues(colorSpace, colorValues) {
        var madeColor;
        if (colorSpace === 'CMYK' && colorValues.length === 4) {
            madeColor = new CMYKColor();
            madeColor.cyan = colorValues[0];
            madeColor.magenta = colorValues[1];
            madeColor.yellow = colorValues[2];
            madeColor.black = colorValues[3];
            return madeColor;
        }
        if (colorSpace === 'RGB' && colorValues.length === 3) {
            madeColor = new RGBColor();
            madeColor.red = colorValues[0];
            madeColor.green = colorValues[1];
            madeColor.blue = colorValues[2];
            return madeColor;
        }
        if (colorSpace === 'Gray' && colorValues.length === 1) return makeGrayColor(colorValues[0]);
        return null;
    }

    /**
     * 色をセッション記憶用の文字列にする（"CMYK:0,0,0,50" など。対象外の色は空）
     * @param {Color} sourceColor - 色
     * @returns {string} 文字列
     */
    function serializeColor(sourceColor) {
        if (!sourceColor) return '';
        if (sourceColor.typename === 'CMYKColor') return 'CMYK:' + [sourceColor.cyan, sourceColor.magenta, sourceColor.yellow, sourceColor.black].join(',');
        if (sourceColor.typename === 'RGBColor') return 'RGB:' + [sourceColor.red, sourceColor.green, sourceColor.blue].join(',');
        if (sourceColor.typename === 'GrayColor') return 'Gray:' + sourceColor.gray;
        return '';
    }

    /**
     * serializeColor() の文字列から色を戻す
     * @param {string} colorText - 文字列
     * @returns {Color|null} 色（戻せないときは null）
     */
    function deserializeColor(colorText) {
        var colorMatch = /^(CMYK|RGB|Gray):([\d.,\-]+)$/.exec(String(colorText || ''));
        if (!colorMatch) return null;
        var colorValues = colorMatch[2].split(',');
        for (var i = 0; i < colorValues.length; i++) {
            colorValues[i] = parseFloat(colorValues[i]);
            if (isNaN(colorValues[i])) return null;
        }
        return makeColorFromValues(colorMatch[1], colorValues);
    }

    /**
     * カラーパネルを追加する
     * @param {Group} parentColumn - 追加先の列
     * @param {Object} dialogControls - コントロールの格納先
     * @returns {void}
     */
    function addColorPanel(parentColumn, dialogControls) {
        var colorPanel = addPanel(parentColumn, getLabel("panel.color"));
        dialogControls.customColor = createDefaultCustomColor();

        var colorModeColumn = addColumnGroup(colorPanel, ['left', 'top']);
        /* ［文字の色］と濃度の欄を1行に置く（ラジオの排他は selectRadioKey() で取る）
           Text Color and its tint share one row (radio exclusivity goes through selectRadioKey()) */
        var textColorRow = colorModeColumn.add('group');
        textColorRow.orientation = 'row';
        textColorRow.alignChildren = ['left', 'center'];
        textColorRow.spacing = CUSTOM_ROW_SPACING;
        textColorRow.margins = 0;
        dialogControls.rbTextColor = textColorRow.add('radiobutton', undefined, getLabel("radio.textColor"));
        dialogControls.rbTextColor.helpTip = getLabel("tooltip.textColor");
        dialogControls.textTintInput = addNumberField(textColorRow, '100%', getLabel("tooltip.textTint"), { unit: '%', integer: true });
        dialogControls.textTintInput.characters = FIELD_CHARS;
        setFieldRange(dialogControls.textTintInput, 0, 100);

        dialogControls.rbBlack = colorModeColumn.add('radiobutton', undefined, getLabel("radio.black"));
        dialogControls.rbBlack.helpTip = getLabel("tooltip.black");
        dialogControls.rbWhite = colorModeColumn.add('radiobutton', undefined, getLabel("radio.white"));
        dialogControls.rbWhite.helpTip = getLabel("tooltip.white");

        /* ［カスタム］はラジオと色見本を同じ行に置く。別のグループのラジオは排他にならないので、
           選択は selectRadioKey() でまとめて切り替える（bindColorEvents()）
           Custom shares a row with its swatch; radios in another group are not exclusive, so selection goes through selectRadioKey() */
        var customRow = colorModeColumn.add('group');
        customRow.orientation = 'row';
        customRow.alignChildren = ['left', 'center'];
        customRow.spacing = CUSTOM_ROW_SPACING;
        customRow.margins = 0;
        dialogControls.rbCustom = customRow.add('radiobutton', undefined, getLabel("radio.custom"));
        dialogControls.rbCustom.helpTip = getLabel("tooltip.custom");
        dialogControls.customSwatch = addCustomSwatch(customRow, dialogControls);
        dialogControls.rbBlack.value = true;
        dialogControls.colorRadios = { text: dialogControls.rbTextColor, black: dialogControls.rbBlack, white: dialogControls.rbWhite, custom: dialogControls.rbCustom };

        dialogControls.cbWhiteText = colorPanel.add('checkbox', undefined, getLabel("checkbox.whiteText"));
        dialogControls.cbWhiteText.helpTip = getLabel("tooltip.whiteText");
    }

    /**
     * ダイアログとコントロールを組み立てる（イベントはつながない）
     * @returns {Object} ダイアログ（dialog）と各コントロール
     */
    function buildDialog() {
        var dialogControls = {};
        var rulerUnit = getUnitInfo('rulerType');
        var strokeUnit = getUnitInfo('strokeUnits');

        var dialog = new Window('dialog', getLabel("dialog.title"));
        setupWindow(dialog);
        dialogControls.dialog = dialog;

        /* 形状は上部のラジオを置かず、プリセット・E／R／S キー・既存の図形から決める（初期値は楕円）
           No shape radios; presets, the E/R/S keys or an existing backdrop set the shape (ellipse by default) */
        dialogControls.isRectangle = false;

        var columnsRow = dialog.add('group');
        columnsRow.orientation = 'row';
        columnsRow.alignChildren = ['fill', 'top'];
        var leftColumn = addColumnGroup(columnsRow, ['fill', 'top']);
        var rightColumn = addColumnGroup(columnsRow, ['fill', 'top']);

        addMultiTextPanel(leftColumn, dialogControls);
        addHeightBasisPanel(leftColumn, dialogControls);
        addOffsetPanel(leftColumn, dialogControls, rulerUnit);
        addMarginPanel(leftColumn, dialogControls, rulerUnit);
        addRoundPanel(leftColumn, dialogControls, rulerUnit);
        addScalePanel(leftColumn, dialogControls);
        addEllipsePanel(leftColumn, dialogControls);

        addPresetPanel(rightColumn, dialogControls);
        addFillStrokePanel(rightColumn, dialogControls, strokeUnit);
        addColorPanel(rightColumn, dialogControls);
        addGroupingPanel(rightColumn, dialogControls);

        /* ボタンエリア（左・スペーサー・右） / Button row (left, spacer, right) */
        var buttonRow = addButtonRow(dialog);
        dialogControls.btnTransparencyGrid = buttonRow.leftGroup.add('button', undefined, getLabel("button.transparencyGrid"));
        dialogControls.btnTransparencyGrid.helpTip = getLabel("tooltip.transparencyGrid");
        dialogControls.btnCancel = buttonRow.rightGroup.add('button', undefined, getLabel("button.cancel"), { name: 'cancel' });
        dialogControls.btnOK = buttonRow.rightGroup.add('button', undefined, getLabel("button.ok"), { name: 'ok' });
        alignRightOnlyButtonRow(buttonRow);

        return dialogControls;
    }

    // =========================================
    // ダイアログの連動 / Dialog state sync
    // =========================================

    /**
     * マージンの「連動」を反映する（ONなら左右を上下にそろえて無効化）
     * @param {Object} dialogControls - コントロール
     * @returns {void}
     */
    function syncMarginLink(dialogControls) {
        if (dialogControls.marginLinkToggle.value) dialogControls.marginHInput.text = String(dialogControls.marginVInput.text);
        setNumberFieldEnabled(dialogControls.marginHInput, !dialogControls.marginLinkToggle.value);
    }

    /**
     * 角丸のチェックボックスと数値欄の有効／無効を切り替える（ピル形状は半径が自動なので両方とも無効）
     * @param {Object} dialogControls - コントロール
     * @returns {void}
     */
    function syncRoundInput(dialogControls) {
        /* ピル形状は半径が自動なので、［角丸］のチェックボックスごと無効にする / The pill sets its own radius, so dim the whole Round Corners row */
        dialogControls.cbRoundEnable.enabled = !dialogControls.cbPill.value;
        if (dialogControls.cbPill.value) {
            setNumberFieldEnabled(dialogControls.roundInput, false);
            return;
        }
        if (dialogControls.cbRoundEnable.value) {
            /* OFF→ON で控えた値を戻す / Restore the saved value when turned on */
            if (!dialogControls.roundInput.enabled) setFieldValue(dialogControls.roundInput, dialogControls.lastRoundRadius);
            setNumberFieldEnabled(dialogControls.roundInput, true);
        } else {
            /* ON→OFF で値を控えて無効化 / Save the value and disable when turned off */
            dialogControls.lastRoundRadius = readFieldNumber(dialogControls.roundInput, 0);
            setNumberFieldEnabled(dialogControls.roundInput, false);
        }
    }

    /**
     * 塗りと線に合わせて線幅と中マド処理を切り替える（塗りが無いときは中マド処理を使えない）
     * @param {Object} dialogControls - コントロール
     * @returns {void}
     */
    function syncFillStroke(dialogControls) {
        /* どちらもオフにはしない（オフになっていたら塗りに戻す） / Never both off; fall back to fill */
        if (!dialogControls.cbFill.value && !dialogControls.cbStroke.value) dialogControls.cbFill.value = true;
        setNumberFieldEnabled(dialogControls.strokeWidthInput, dialogControls.cbStroke.value);
        /* 中マド処理は塗りのときだけ / Exclude needs a fill */
        if (!dialogControls.cbFill.value) dialogControls.cbExclude.value = false;
        dialogControls.cbExclude.enabled = dialogControls.cbFill.value;
    }

    /**
     * CMYK 欄は CMYK を選んだときだけ有効にする
     * @param {Object} dialogControls - コントロール
     * @returns {void}
     */
    function syncColor(dialogControls) {
        setNumberFieldEnabled(dialogControls.textTintInput, dialogControls.rbTextColor.value);
    }

    /**
     * スケールパネルと楕円パネルは、楕円のときだけ置く（長方形のときはパネルごと消す。長方形は倍率100%・1文字なし）
     * @param {Object} dialogControls - コントロール
     * @returns {boolean} 置く・消すを切り替えたら true
     */
    function syncScalePanel(dialogControls) {
        var isChanged = setPanelPresent(dialogControls.scalePanel, !dialogControls.isRectangle);
        /* 楕円パネルも、スケールと同じく楕円のときだけ / The Ellipse panel follows the Scale panel */
        if (setPanelPresent(dialogControls.ellipsePanel, !dialogControls.isRectangle)) isChanged = true;
        redrawSteppersIn(dialogControls.scalePanel);
        return isChanged;
    }

    /**
     * マージンパネルは、長方形のときだけ置く（正円・スーパー楕円のときはパネルごと消す）
     * @param {Object} dialogControls - コントロール
     * @returns {boolean} 置く・消すを切り替えたら true
     */
    function syncMarginPanel(dialogControls) {
        var isChanged = setPanelPresent(dialogControls.marginPanel, dialogControls.isRectangle);
        redrawSteppersIn(dialogControls.marginPanel);
        /* 自作描画のリンクアイコンも描き直す / Redraw the custom-drawn link icon too */
        redrawLinkToggle(dialogControls.marginLinkToggle);
        return isChanged;
    }

    /**
     * 角丸パネルは、長方形のときだけ置く（正円・スーパー楕円のときはパネルごと消す）
     * @param {Object} dialogControls - コントロール
     * @returns {boolean} 置く・消すを切り替えたら true
     */
    function syncRoundPanel(dialogControls) {
        var isChanged = setPanelPresent(dialogControls.roundPanel, dialogControls.isRectangle);
        syncRoundInput(dialogControls);
        redrawSteppersIn(dialogControls.roundPanel);
        return isChanged;
    }

    /**
     * パネルを置く・消す（隠すだけでなく、大きさを0にして場所も詰める。配置のし直しは呼び出し側でまとめて行う）
     * 表示後に layout(true) すると、ウィンドウの大きさも合わせて変わる（2026-11-30 実測）
     * @param {Panel} targetPanel - 対象のパネル
     * @param {boolean} isPresent - 置くなら true
     * @returns {boolean} 切り替えたら true
     */
    function setPanelPresent(targetPanel, isPresent) {
        if (targetPanel.isPresent === isPresent) return false;
        targetPanel.isPresent = isPresent;
        targetPanel.visible = isPresent;
        targetPanel.minimumSize = [0, 0];
        targetPanel.maximumSize = isPresent ? [10000, 10000] : [0, 0];
        return true;
    }

    /**
     * 形状に連動するパネルをまとめて切り替える
     * @param {Object} dialogControls - コントロール
     * @returns {void}
     */
    function syncShapeDependentPanels(dialogControls) {
        var isRoundChanged = syncRoundPanel(dialogControls);
        var isMarginChanged = syncMarginPanel(dialogControls);
        var isScaleChanged = syncScalePanel(dialogControls);
        if (dialogControls.cbUniformSquare) syncUniformSize(dialogControls);
        syncSuperellipseSlider(dialogControls);
        /* パネルを置く・消すを切り替えたら、表示後は1回だけ配置し直す / Re-lay out once after toggling panels */
        /* モーダルのダイアログは表示中も visible が false なので、onShow で立てた印で判定する（2026-11-30 実測）
           A modal dialog reports visible=false even while shown, so use the flag set in onShow */
        if ((isRoundChanged || isMarginChanged || isScaleChanged) && dialogControls.isDialogShown) dialogControls.dialog.layout.layout(true);
    }
    /**
     * すべての連動をまとめて反映する
     * @param {Object} dialogControls - コントロール
     * @returns {void}
     */
    function syncAllPanels(dialogControls) {
        syncColor(dialogControls);
        syncFillStroke(dialogControls);
        syncMarginLink(dialogControls);
        syncShapeDependentPanels(dialogControls);
        syncUniformSize(dialogControls);
    }

    /**
     * ［大きさを揃える］は、テキストが2つ以上・［それぞれに適用］のときだけ有効にする
     * （長方形は［正方形］がオンのとき、楕円はいつでも）
     * @param {Object} dialogControls - コントロール（hasMultipleTexts は adjustDialogForTarget() が入れる）
     * @returns {void}
     */
    function syncUniformSize(dialogControls) {
        var isEachTarget = !!dialogControls.hasMultipleTexts && dialogControls.rbMultiEach.value;
        dialogControls.cbUniformSquare.enabled = isEachTarget && dialogControls.isRectangle && dialogControls.cbSquare.value;
        dialogControls.cbUniformEllipse.enabled = isEachTarget && !dialogControls.isRectangle;
    }


    // =========================================
    // ダイアログの記憶 / Dialog memory
    // =========================================

    /**
     * 数値欄とセッション記憶の項目の対応表を返す
     * @param {Object} dialogControls - コントロール
     * @returns {Object} 項目名 → EditText
     */
    function getTextFieldMap(dialogControls) {
        var fieldMap = {
            scale: dialogControls.scaleInput,
            marginV: dialogControls.marginVInput,
            marginH: dialogControls.marginHInput,
            roundValue: dialogControls.roundInput,
            offsetX: dialogControls.offsetXInput,
            offsetY: dialogControls.offsetYInput,
            strokeWidth: dialogControls.strokeWidthInput
        };
        fieldMap.textTint = dialogControls.textTintInput;
        return fieldMap;
    }

    /**
     * チェックボックスとセッション記憶の項目の対応表を返す
     * @param {Object} dialogControls - コントロール
     * @returns {Object} 項目名 → Checkbox
     */
    function getCheckboxMap(dialogControls) {
        return {
            oneChar: dialogControls.cbOneChar,
            fillOn: dialogControls.cbFill,
            strokeOn: dialogControls.cbStroke,
            marginSquare: dialogControls.cbSquare,
            uniformSquare: dialogControls.cbUniformSquare,
            uniformEllipse: dialogControls.cbUniformEllipse,
            roundEnable: dialogControls.cbRoundEnable,
            pill: dialogControls.cbPill,
            groupWithText: dialogControls.cbGroupWithText,
            exclude: dialogControls.cbExclude,
            whiteText: dialogControls.cbWhiteText
        };
    }

    /**
     * ダイアログの値をセッション記憶に控える
     * @param {Object} dialogControls - コントロール
     * @returns {void}
     */
    function saveDialogState(dialogControls) {
        var fieldMap = getTextFieldMap(dialogControls);
        var checkboxMap = getCheckboxMap(dialogControls);
        var fieldKey;
        var checkboxKey;
        /* 単位は付けず数値だけを控える（復元時に欄の単位を付け直す）/ Save the number only; the unit is added back on restore */
        for (fieldKey in fieldMap) {
            var fieldValue = parseFloat(fieldMap[fieldKey].text);
            dialogState[fieldKey] = isNaN(fieldValue) ? DEFAULT_SETTINGS[fieldKey] : String(fieldValue);
        }
        for (checkboxKey in checkboxMap) dialogState[checkboxKey] = !!checkboxMap[checkboxKey].value;
        dialogState.marginLink = !!dialogControls.marginLinkToggle.value;
        dialogState.shape = getShapeKey(dialogControls);
        dialogState.superellipseExponent = String(readSuperellipseExponent(dialogControls));
        dialogState.colorMode = getSelectedRadioKey(dialogControls.colorRadios, 'black');
        dialogState.customColor = serializeColor(dialogControls.customColor);
        dialogState.heightBasis = getSelectedRadioKey(dialogControls.heightBasisRadios, 'hhh');
        dialogState.multiText = getSelectedRadioKey(dialogControls.multiTextRadios, 'each');
        dialogState._hasSaved = true;
        settingsStore.save(dialogState);
    }

    /**
     * セッション記憶の値をダイアログに戻す
     * @param {Object} dialogControls - コントロール
     * @returns {void}
     */
    function restoreDialogState(dialogControls) {
        if (!dialogState._hasSaved) return;
        var fieldMap = getTextFieldMap(dialogControls);
        var checkboxMap = getCheckboxMap(dialogControls);
        var fieldKey;
        var checkboxKey;
        for (fieldKey in fieldMap) {
            var savedValue = parseFloat(dialogState[fieldKey]);
            if (isNaN(savedValue)) savedValue = parseFloat(DEFAULT_SETTINGS[fieldKey]);
            /* 前回の値も欄の範囲に収める（以前に保存した負の半径など） / Keep saved values within the field range */
            setFieldValue(fieldMap[fieldKey], clampSteppedValue(savedValue, fieldMap[fieldKey].stepOptions));
        }
        for (checkboxKey in checkboxMap) checkboxMap[checkboxKey].value = !!dialogState[checkboxKey];
        setLinkToggleValue(dialogControls.marginLinkToggle, !!dialogState.marginLink);
        selectShapeKey(dialogControls, dialogState.shape);
        var savedExponent = parseFloat(dialogState.superellipseExponent);
        if (!isNaN(savedExponent)) setSuperellipseExponent(dialogControls, savedExponent);
        selectRadioKey(dialogControls.colorRadios, dialogState.colorMode, 'black');
        dialogControls.customColor = deserializeColor(dialogState.customColor) || dialogControls.customColor;
        selectRadioKey(dialogControls.heightBasisRadios, dialogState.heightBasis, 'hhh');
        selectRadioKey(dialogControls.multiTextRadios, dialogState.multiText, 'each');
        dialogControls.lastRoundRadius = readFieldNumber(dialogControls.roundInput, 0);
    }

    // =========================================
    // 計測 / Measurement
    // =========================================

    /**
     * テキストの見た目の境界を測る（結果は天地の基準ごとに控えて使い回す）
     * - 左右：字形の外形
     * - 天地：欧文を置き換えて測った範囲（"hhh" はベースライン〜キャップハイト、"hyhy" はディセンダー〜キャップハイト）か、
     *   仮想ボディの範囲（"em"）。文字の中身（小文字・g や y の有無）によらず天地がそろう。
     *   縦組み・欧文の無いテキスト（"em" はパス上文字）・置き換えで折り返しが変わるときは字形の外形
     * @param {Object} targetContext - 対象の情報
     * @param {string} heightBasis - 天地の基準（"hhh" / "hyhy" / "em"）
     * @returns {{left: number, top: number, right: number, bottom: number, w: number, h: number}} 矩形情報
     */
    function measureTextVisualBounds(targetContext, heightBasis) {
        var cachedRect = targetContext.textVisualRects[heightBasis];
        if (cachedRect) return cachedRect;
        if (targetContext.groupedTextContexts) return measureGroupedTextBounds(targetContext, heightBasis);
        var textItem = targetContext.textItem;
        var glyphBounds = getGlyphBounds(textItem);
        var visualRect;
        if (!glyphBounds) {
            /* 字形が無いときはフレームの境界 / Fall back to the frame bounds */
            visualRect = boundsToRect(textItem.geometricBounds);
        } else {
            var verticalBounds = measureHeightBasisBounds(textItem, heightBasis);
            if (verticalBounds) glyphBounds = [glyphBounds[0], verticalBounds.top, glyphBounds[2], verticalBounds.bottom];
            visualRect = boundsToRect(glyphBounds);
        }
        targetContext.textVisualRects[heightBasis] = visualRect;
        return visualRect;
    }

    /**
     * グループとして適用するとき：テキストごとの見た目の境界をまとめた範囲を返す（結果は天地の基準ごとに控える）
     * @param {Object} targetContext - buildTargetContexts() が作ったグループの対象（groupedTextContexts を持つ）
     * @param {string} heightBasis - 天地の基準（"hhh" / "hyhy" / "em"）
     * @returns {{left: number, top: number, right: number, bottom: number, w: number, h: number}} 矩形情報
     */
    function measureGroupedTextBounds(targetContext, heightBasis) {
        var unionBounds = null;
        for (var i = 0; i < targetContext.groupedTextContexts.length; i++) {
            var textRect = measureTextVisualBounds(targetContext.groupedTextContexts[i], heightBasis);
            if (!unionBounds) {
                unionBounds = [textRect.left, textRect.top, textRect.right, textRect.bottom];
                continue;
            }
            unionBounds[0] = Math.min(unionBounds[0], textRect.left);
            unionBounds[1] = Math.max(unionBounds[1], textRect.top);
            unionBounds[2] = Math.max(unionBounds[2], textRect.right);
            unionBounds[3] = Math.min(unionBounds[3], textRect.bottom);
        }
        targetContext.textVisualRects[heightBasis] = boundsToRect(unionBounds);
        return targetContext.textVisualRects[heightBasis];
    }

    /**
     * 天地の基準で測った上端・下端を返す（縦組みは測らない）
     * @param {TextFrame} textFrame - 対象のテキスト
     * @param {string} heightBasis - 天地の基準（"hhh" / "hyhy" / "em"）
     * @returns {{top: number, bottom: number}|null} 上端と下端。測れないときは null
     */
    function measureHeightBasisBounds(textFrame, heightBasis) {
        if (isVerticalText(textFrame)) return null;
        if (heightBasis === "em") return getEmBoxHeightBounds(textFrame);
        var replacedBounds = getReplacedHeightBounds(textFrame, heightBasis);
        return replacedBounds ? { top: replacedBounds[1], bottom: replacedBounds[3] } : null;
    }

    /**
     * 仮想ボディで測った天地を返す（1行目の仮想ボディの上端〜最後の行の仮想ボディの下端）
     * - ポイント文字の複製で測る（エリア内文字は複製をポイント文字に変換する。行の位置は変わらない）
     * - 上端：1行目のベースラインから、その行でいちばん上に出る仮想ボディの上端
     * - 下端：最後の行のベースラインから、その行でいちばん下に出る仮想ボディの下端
     * @param {TextFrame} textFrame - 対象のテキスト（横組み）
     * @returns {{top: number, bottom: number}|null} 上端と下端。縦組み・パス上文字・見える文字が無いときは null
     */
    function getEmBoxHeightBounds(textFrame) {
        if (isVerticalText(textFrame)) return null;
        var pointFrame = duplicateAsPointText(textFrame);
        if (!pointFrame) return null;
        var emBounds = null;
        /* 書式の読み書きは、混在した書式などで例外になることがある / Reading or writing attributes may throw, e.g. with mixed formatting */
        try {
            emBounds = measurePointTextEmBounds(pointFrame);
        } catch (e) {
            emBounds = null;
        }
        safeRemove(pointFrame, 'pointFrame');
        return emBounds;
    }

    /**
     * テキストのポイント文字の複製を返す（エリア内文字は複製を変換する）
     * @param {TextFrame} textFrame - 対象のテキスト
     * @returns {TextFrame|null} ポイント文字の複製。パス上文字や、変換できないときは null
     */
    function duplicateAsPointText(textFrame) {
        if (textFrame.kind === TextType.POINTTEXT) return textFrame.duplicate();
        if (textFrame.kind !== TextType.AREATEXT) return null;
        var probeName = "__AddBackdropEmProbe__";
        var duplicateFrame = textFrame.duplicate();
        var container = duplicateFrame.parent;
        duplicateFrame.name = probeName;
        /* 変換すると複製の参照は別のオブジェクトを指すので触らない。名前は残るので、名前で探し直す
           After the conversion the reference points elsewhere; find the new point text by its name instead */
        try {
            duplicateFrame.convertAreaObjectToPointObject();
            return container.textFrames.getByName(probeName);
        } catch (e) {
            return null;
        }
    }

    /**
     * ポイント文字の仮想ボディの天地を測る（この関数の中でベースラインシフトを外し、文字を「H」に置き換える）
     * - 文字ごとの仮想ボディは、高さが 文字サイズ × 垂直比率。垂直比率は仮想ボディの中央を基準に伸び縮みする（字形も同じ。2026-12-05 実測）
     * - 1行目の上端は1行目のベースラインから、最後の行の下端は最後の行のベースラインから、文字ごとの仮想ボディの端を測る
     * @param {TextFrame} pointFrame - 測るポイント文字の複製
     * @returns {{top: number, bottom: number}|null} 上端と下端。見える文字が無い・置き換えで行数が変わったときは null
     */
    function measurePointTextEmBounds(pointFrame) {
        var firstBaseline = pointFrame.anchor[1];
        var ratioCache = {};
        var firstLineEdges = null;
        var lastLineEdges = null;
        for (var lineIndex = 0; lineIndex < pointFrame.lines.length; lineIndex++) {
            var lineEdges = measureLineEmEdges(pointFrame, pointFrame.lines[lineIndex], ratioCache);
            if (!lineEdges) continue;
            if (!firstLineEdges) firstLineEdges = lineEdges;
            lastLineEdges = lineEdges;
        }
        if (!firstLineEdges) return null;

        /* ベースラインシフトと垂直比率を外し、見える文字をすべて「H」にして、最後の行のベースラインを字形の下端で測る
           Drop baseline shifts and vertical scales, replace every visible character with "H", and take the last baseline from the outline bottom */
        var lineCount = pointFrame.lines.length;
        pointFrame.textRange.characterAttributes.baselineShift = 0;
        pointFrame.textRange.characterAttributes.verticalScale = 100;
        for (var i = 0; i < pointFrame.characters.length; i++) {
            var charRange = pointFrame.characters[i];
            if (isVisibleGlyphCode(charRange.contents.charCodeAt(0))) charRange.contents = "H";
        }
        if (pointFrame.lines.length !== lineCount) return null;
        /* 書き換えると枠ごと動くことがあるので、1行目のベースラインからの差で読む / Editing may move the frame; read the offset from the first baseline */
        var frameMoveY = pointFrame.anchor[1] - firstBaseline;
        var replacedBounds = measureOutlinedBounds(pointFrame.duplicate());
        if (!replacedBounds) return null;
        var lastBaseline = replacedBounds[3] - frameMoveY;
        return { top: firstBaseline + firstLineEdges.top, bottom: lastBaseline + lastLineEdges.bottom };
    }

    /**
     * 行の見える文字の仮想ボディの上端・下端を、ベースラインからの距離で返す（上端はいちばん上、下端はいちばん下）
     * @param {TextFrame} pointFrame - 測るポイント文字
     * @param {TextRange} lineRange - 行
     * @param {Object} ratioCache - フォントごとのアセントの比率の控え
     * @returns {{top: number, bottom: number}|null} ベースラインを0とした上端と下端（pt、上が正）。見える文字が無ければ null
     */
    function measureLineEmEdges(pointFrame, lineRange, ratioCache) {
        var lineChars = lineRange.characters;
        var lineEdges = null;
        for (var i = 0; i < lineChars.length; i++) {
            if (!isVisibleGlyphCode(lineChars[i].contents.charCodeAt(0))) continue;
            var charAttrs = lineChars[i].characterAttributes;
            /* 仮想ボディの中央は垂直比率で動かない / The em box center stays put under vertical scaling */
            var emCenter = charAttrs.baselineShift + charAttrs.size * (measureEmAscentRatio(pointFrame, charAttrs.textFont, ratioCache) - 0.5);
            var emHalfHeight = charAttrs.size * charAttrs.verticalScale / 100 / 2;
            var emTop = emCenter + emHalfHeight;
            var emBottom = emCenter - emHalfHeight;
            if (!lineEdges) {
                lineEdges = { top: emTop, bottom: emBottom };
                continue;
            }
            lineEdges.top = Math.max(lineEdges.top, emTop);
            lineEdges.bottom = Math.min(lineEdges.bottom, emBottom);
        }
        return lineEdges;
    }

    /**
     * フォントの仮想ボディのうち、ベースラインより上の比率を返す（小塚ゴシックなどは 0.88）
     * - 垂直比率100%のポイント文字の境界の上端が、仮想ボディの上端と同じになることを使う（100%未満では合わないので100%で測る）
     * @param {TextFrame} pointFrame - 測るポイント文字（複製して使う）
     * @param {TextFont} textFont - フォント
     * @param {Object} ratioCache - フォントごとの結果の控え
     * @returns {number} アセントの比率（仮想ボディの高さを1として）
     */
    function measureEmAscentRatio(pointFrame, textFont, ratioCache) {
        var cacheKey = textFont.name;
        if (ratioCache.hasOwnProperty(cacheKey)) return ratioCache[cacheKey];
        var probeSize = 100;
        var probeFrame = pointFrame.duplicate();
        probeFrame.contents = "H";
        var probeAttrs = probeFrame.textRange.characterAttributes;
        probeAttrs.textFont = textFont;
        probeAttrs.size = probeSize;
        probeAttrs.verticalScale = 100;
        probeAttrs.baselineShift = 0;
        ratioCache[cacheKey] = (probeFrame.geometricBounds[1] - probeFrame.anchor[1]) / probeSize;
        safeRemove(probeFrame, 'probeFrame');
        return ratioCache[cacheKey];
    }

    /**
     * 字形の見える文字か（空白・改行・制御文字は除く）
     * @param {number} charCode - 文字コード
     * @returns {boolean} 見える文字なら true
     */
    function isVisibleGlyphCode(charCode) {
        if (charCode <= 0x20 || charCode === 0xA0 || charCode === 0x3000 || charCode === 0xFEFF) return false;
        return !(charCode >= 0x2000 && charCode <= 0x200B) && charCode !== 0x2028 && charCode !== 0x2029;
    }

    /**
     * 欧文を置き換えて測った天地の範囲を返す
     * - "hhh"：すべて「H」（上端はキャップハイト、下端はベースライン）
     * - "hyhy"：上端は「H」、下端は「y」で測る（ディセンダーまで）。1文字や1行でも両方そろうよう、別々に置き換えて測る
     * @param {TextFrame} textFrame - 対象のテキスト
     * @param {string} heightBasis - 天地の基準（"hhh" / "hyhy"）
     * @returns {number[]|null} [左, 上, 右, 下]。測れないときは null
     */
    function getReplacedHeightBounds(textFrame, heightBasis) {
        var capBounds = getReplacedGlyphBounds(textFrame, "H");
        if (!capBounds || heightBasis !== "hyhy") return capBounds;
        var descenderBounds = getReplacedGlyphBounds(textFrame, "y");
        if (!descenderBounds) return null;
        return [capBounds[0], capBounds[1], capBounds[2], descenderBounds[3]];
    }

    /**
     * 字形の外形で測ったテキストの範囲を返す（アウトライン化した複製で測る）
     * @param {TextFrame} textFrame - 対象のテキスト
     * @returns {number[]|null} [左, 上, 右, 下]。字形が無ければ null
     */
    function getGlyphBounds(textFrame) {
        return measureOutlinedBounds(textFrame.duplicate());
    }

    /**
     * テキストの複製をアウトライン化して範囲を測り、複製とアウトラインを消す
     * @param {TextFrame} duplicateFrame - 測る複製（この関数の中で消す）
     * @returns {number[]|null} [左, 上, 右, 下]。字形が無くアウトライン化できなければ null
     */
    function measureOutlinedBounds(duplicateFrame) {
        var outlineGroup = null;
        var outlineBounds = null;
        /* 字形の無いテキストは createOutline() が例外になる / createOutline() throws for text without glyphs */
        try {
            outlineGroup = duplicateFrame.createOutline();
            outlineBounds = outlineGroup.geometricBounds;
        } catch (e) {
            outlineBounds = null;
        }
        /* createOutline() は複製を消費するので、残っているときだけ消す / createOutline() consumes the duplicate; remove it only if it remains */
        if (!outlineGroup) safeRemove(duplicateFrame, 'duplicateFrame');
        safeRemove(outlineGroup, 'outlineGroup');
        return outlineBounds;
    }


    /**
     * 欧文の文字をすべて指定の1文字に置き換えた複製で、字形の範囲を返す（「H」でキャップハイト、「y」でディセンダーを測る）
     * @param {TextFrame} textFrame - 対象のテキスト
     * @param {string} replacementChar - 置き換える文字
     * @returns {number[]|null} [左, 上, 右, 下]。欧文が無い、置き換えで行数が変わった、字形が無いときは null
     */
    function getReplacedGlyphBounds(textFrame, replacementChar) {
        var sourceText = textFrame.contents;
        var duplicateFrame = textFrame.duplicate();
        var lineCount = duplicateFrame.lines.length;
        var replacedCount = 0;
        /* characters の番号は contents と1対1。合わない特殊な文字があれば測らない
           Character indices match contents one to one; give up if some special character breaks that */
        try {
            for (var i = 0; i < sourceText.length; i++) {
                if (!isCapHeightTarget(sourceText.charCodeAt(i))) continue;
                duplicateFrame.characters[i].contents = replacementChar;
                replacedCount++;
            }
        } catch (e) {
            replacedCount = 0;
        }
        /* 欧文が無い、またはエリア内文字で折り返しが変わったら使わない / Skip without Latin letters or when area text rewraps */
        if (replacedCount === 0 || duplicateFrame.lines.length !== lineCount) {
            safeRemove(duplicateFrame, 'duplicateFrame');
            return null;
        }
        return measureOutlinedBounds(duplicateFrame);
    }


    /**
     * 置き換えて天地を測る文字か（空白・改行・和文・絵文字は除く）
     * @param {number} charCode - 文字コード
     * @returns {boolean} 置き換える文字なら true
     */
    function isCapHeightTarget(charCode) {
        return charCode > 0x20 && charCode < 0x2E80 && charCode !== 0x2028 && charCode !== 0x2029;
    }

    /**
     * 縦組みのテキストか（縦組みは置き換えて天地を測らない）
     * @param {TextFrame} textFrame - 対象のテキスト
     * @returns {boolean} 縦組みなら true
     */
    function isVerticalText(textFrame) {
        return textFrame.orientation === TextOrientation.VERTICAL;
    }


    /**
     * 選択オブジェクト全体の境界を測る（置き換える既存の背面図形は除く）
     * @param {Object} targetContext - 対象の情報
     * @returns {{left: number, top: number, right: number, bottom: number, w: number, h: number}} 矩形情報
     */
    function measureSelectionRect(targetContext) {
        var measuredItems = [];
        for (var i = 0; i < targetContext.selectionItems.length; i++) {
            var item = targetContext.selectionItems[i];
            if (!item || item === targetContext.existingBackdrop) continue;
            measuredItems.push(item);
        }
        /* プレビュー境界で測る（クリップグループはマスクの範囲） / Measure preview bounds (clip groups by their mask) */
        var unionBounds = getClipAwareUnionBounds(measuredItems, true);
        return boundsToRect(unionBounds || getClipAwareBounds(targetContext.targetItem, true));
    }

    /**
     * 背面図形の基準にする矩形を返す
     * - テキスト：見た目の境界（1文字モードではフレームの境界。天地は仮想ボディ）
     * - テキスト以外：選択全体の境界
     * @param {Object} dialogControls - コントロール
     * @param {Object} targetContext - 対象の情報
     * @returns {{left: number, top: number, right: number, bottom: number, w: number, h: number}} 矩形情報
     */
    function measureBaseRect(dialogControls, targetContext) {
        if (!targetContext.isTextMode) return measureSelectionRect(targetContext);
        if (isOneCharMode(dialogControls, targetContext)) return measureOneCharRect(targetContext);
        return measureTextVisualBounds(targetContext, getSelectedRadioKey(dialogControls.heightBasisRadios, 'hhh'));
    }

    /**
     * 1文字モードの基準の矩形を返す（左右はフレームの境界、天地は仮想ボディ。測れないときはフレームの境界。結果は控えて使い回す）
     * - エリア内文字のフレームの上端は文字の上端ではないので、仮想ボディで測る
     * @param {Object} targetContext - 対象の情報
     * @returns {{left: number, top: number, right: number, bottom: number, w: number, h: number, isEmBox: boolean}} 矩形情報（isEmBox は天地を仮想ボディで測れたとき true）
     */
    function measureOneCharRect(targetContext) {
        var cachedRect = targetContext.textVisualRects.oneChar;
        if (cachedRect) return cachedRect;
        var frameBounds = targetContext.textItem.geometricBounds;
        var emBounds = getEmBoxHeightBounds(targetContext.textItem);
        if (emBounds) frameBounds = [frameBounds[0], emBounds.top, frameBounds[2], emBounds.bottom];
        var oneCharRect = boundsToRect(frameBounds);
        oneCharRect.isEmBox = !!emBounds;
        targetContext.textVisualRects.oneChar = oneCharRect;
        return oneCharRect;
    }

    /**
     * 1文字モードの基準にする文字サイズを返す（読めないときは基準の矩形の長辺）
     * @param {Object} targetContext - 対象の情報
     * @param {{w: number, h: number}} baseRect - 基準の矩形
     * @returns {number} 文字サイズ（pt）
     */
    function readOneCharFontSize(targetContext, baseRect) {
        /* 空のテキストなどでは文字の属性を読めないことがある / Character attributes may be unreadable, e.g. for empty text */
        try {
            return targetContext.textItem.textRange.characterAttributes.size;
        } catch (e) {
            return Math.max(baseRect.w, baseRect.h);
        }
    }

    /**
     * 1文字モードで測るか（長方形のときと、グループとして適用するときは使わない）
     * @param {Object} dialogControls - コントロール
     * @param {Object} targetContext - 対象の情報
     * @returns {boolean} 1文字モードなら true
     */
    function isOneCharMode(dialogControls, targetContext) {
        return targetContext.isTextMode && dialogControls.cbOneChar.value && !dialogControls.isRectangle && !targetContext.groupedTextContexts;
    }
    /**
     * マージンと角丸の初期値を、対象の短辺から決める（前回の値が無いときだけ呼ぶ）
     * @param {Object} dialogControls - コントロール
     * @param {Object} targetContext - 対象の情報
     * @returns {void}
     */
    function applyDefaultsFromTarget(dialogControls, targetContext) {
        /* テキストが複数でも、最初の対象（グループのときはまとめた範囲）で決める / Use the first target (the combined range for a group) */
        var firstContext = buildTargetContexts(targetContext, dialogControls)[0];
        var baseRect = firstContext.isTextMode
            ? measureTextVisualBounds(firstContext, getSelectedRadioKey(dialogControls.heightBasisRadios, 'hhh'))
            : measureSelectionRect(firstContext);
        var shortSide = Math.min(Math.abs(baseRect.w), Math.abs(baseRect.h));
        if (!isFinite(shortSide) || shortSide <= 0) return;

        /* 短辺は pt なので、欄の単位に直して入れる / The short side is in points; convert to the field unit */
        setLengthPoints(dialogControls.marginVInput, shortSide / DEFAULT_MARGIN_DIVISOR);
        setLengthPoints(dialogControls.marginHInput, shortSide / DEFAULT_MARGIN_DIVISOR);
        syncMarginLink(dialogControls);

        setLengthPoints(dialogControls.roundInput, shortSide / DEFAULT_ROUND_DIVISOR);
        dialogControls.lastRoundRadius = readFieldNumber(dialogControls.roundInput, 0);
    }

    /**
     * 数値欄の値を数値で読む
     * @param {EditText} editText - 数値欄
     * @param {number} fallbackValue - 数値にならないときの値
     * @returns {number} 読み取った値
     */
    function readFieldNumber(editText, fallbackValue) {
        var value = parseFloat(editText.text);
        return isNaN(value) ? fallbackValue : value;
    }

    /**
     * ％の数値欄の値を 0〜100 に収めて読む
     * @param {EditText} editText - 数値欄
     * @param {number} fallbackValue - 数値にならないときの値
     * @returns {number} 0〜100 の値
     */
    function readPercentField(editText, fallbackValue) {
        return clampSteppedValue(readFieldNumber(editText, fallbackValue), { min: 0, max: 100 });
    }

    /**
     * ダイアログの値から、背面図形の中心と寸法を求める
     * - 正円・スーパー楕円：長辺の正方形がすっぽり入る円の直径 × 倍率（マージンは使わない）
     * - 長方形：余白込みの幅・高さ × 倍率。正方形は余白込みの長辺 × 倍率
     * - 1文字モード：文字サイズ × ONE_CHAR_DIAMETER_RATIO × 倍率（正円の直径・正方形の一辺）
     * @param {Object} dialogControls - コントロール
     * @param {Object} targetContext - 対象の情報
     * @returns {{cx: number, cy: number, diameter: number, rectW: number, rectH: number, baseW: number, scaleRatio: number}} 図形の寸法
     */
    function computeBackdropGeometry(dialogControls, targetContext) {
        var baseRect = measureBaseRect(dialogControls, targetContext);

        /* マージンは長方形だけ。楕円（マージンパネルが無い）は0として扱う / Margins apply to rectangles only; ellipses use 0 */
        var isRectangle = dialogControls.isRectangle;
        var marginY = isRectangle ? readLengthPoints(dialogControls.marginVInput, 0) : 0;
        var marginX = !isRectangle ? 0 : (dialogControls.marginLinkToggle.value ? marginY : readLengthPoints(dialogControls.marginHInput, 0));
        var paddedW = baseRect.w + marginX * 2;
        var paddedH = baseRect.h + marginY * 2;

        var cx = baseRect.left + baseRect.w / 2;
        var cy = baseRect.top - baseRect.h / 2;

        /* 長方形はスケールパネルが無いので100% / Rectangles have no Scale panel, so 100% */
        var scalePercent = dialogControls.isRectangle ? 100 : readFieldNumber(dialogControls.scaleInput, 100);
        if (scalePercent <= 0) scalePercent = 100;
        var scaleRatio = scalePercent / 100;

        var diameter;
        var squareSide;
        if (isOneCharMode(dialogControls, targetContext)) {
            /* 1文字モード：文字サイズを基準に、仮想ボディの中央を中心にする（測れないときは上端から文字サイズの半分）
               Size from the font size; center on the em box, or half the font size below the top */
            var fontSize = readOneCharFontSize(targetContext, baseRect);
            diameter = fontSize * ONE_CHAR_DIAMETER_RATIO * scaleRatio;
            squareSide = diameter;
            if (!baseRect.isEmBox) cy = baseRect.top - fontSize / 2;
        } else {
            /* 正方形がすっぽり入る円の直径 / Diameter of the circle that encloses the square */
            diameter = Math.max(paddedW, paddedH) * Math.SQRT2 * scaleRatio;
            /* 長方形の正方形は、余白込みの長辺を一辺にする / A rectangle's square takes the padded long side */
            squareSide = Math.max(paddedW, paddedH) * scaleRatio;
        }

        cx += readLengthPoints(dialogControls.offsetXInput, 0);
        cy += readLengthPoints(dialogControls.offsetYInput, 0);

        var isSquareOn = dialogControls.cbSquare.value;
        return {
            cx: cx,
            cy: cy,
            diameter: diameter,
            rectW: isSquareOn ? squareSide : paddedW * scaleRatio,
            rectH: isSquareOn ? squareSide : paddedH * scaleRatio,
            baseW: baseRect.w,
            scaleRatio: scaleRatio
        };
    }


    // =========================================
    // 背面図形の作成 / Backdrop creation
    // =========================================

    /**
     * 背面図形のカラーを決める
     * @param {Object} dialogControls - コントロール
     * @param {Object} targetContext - 対象の情報
     * @returns {Color} カラー
     */
    function resolveBackdropColor(dialogControls, targetContext) {
        if (dialogControls.rbTextColor.value) {
            /* 混在した書式などで読めないときはブラック。濃度は［文字の色の濃度］ / Black when unreadable; tinted by Text Color Tint */
            return tintColor(resolveTextColor(targetContext), readPercentField(dialogControls.textTintInput, 100));
        }
        if (dialogControls.rbWhite.value) return makeGrayColor(0);
        if (dialogControls.rbCustom.value && dialogControls.customColor) return dialogControls.customColor;
        return makeGrayColor(100);
    }

    /**
     * カラーの濃度を変えた色を返す（CMYK・グレー・特色は濃度を掛け、RGB・Lab は白に近づける。グラデーションなどはそのまま）
     * @param {Color} sourceColor - 元のカラー
     * @param {number} tintPercent - 濃度（％。100 で元のまま）
     * @returns {Color} 濃度を変えたカラー
     */
    function tintColor(sourceColor, tintPercent) {
        var ratio = Math.max(0, Math.min(100, tintPercent)) / 100;
        if (ratio >= 1 || !sourceColor) return sourceColor;
        var tinted;
        switch (sourceColor.typename) {
            case 'CMYKColor':
                tinted = new CMYKColor();
                tinted.cyan = sourceColor.cyan * ratio;
                tinted.magenta = sourceColor.magenta * ratio;
                tinted.yellow = sourceColor.yellow * ratio;
                tinted.black = sourceColor.black * ratio;
                return tinted;
            case 'RGBColor':
                tinted = new RGBColor();
                tinted.red = 255 - (255 - sourceColor.red) * ratio;
                tinted.green = 255 - (255 - sourceColor.green) * ratio;
                tinted.blue = 255 - (255 - sourceColor.blue) * ratio;
                return tinted;
            case 'GrayColor':
                return makeGrayColor(sourceColor.gray * ratio);
            case 'SpotColor':
                tinted = new SpotColor();
                tinted.spot = sourceColor.spot;
                tinted.tint = sourceColor.tint * ratio;
                return tinted;
            case 'LabColor':
                tinted = new LabColor();
                tinted.l = 100 - (100 - sourceColor.l) * ratio;
                tinted.a = sourceColor.a * ratio;
                tinted.b = sourceColor.b * ratio;
                return tinted;
            default:
                return sourceColor;
        }
    }

    /**
     * 対象のテキストの文字の色を返す（白い文字に色の付いた背面図形なら背面図形の色。テキストが無い・読めないときはブラック）
     * @param {Object} targetContext - 対象の情報
     * @returns {Color} カラー
     */
    function resolveTextColor(targetContext) {
        var overrideColor = findTextColorOverride(targetContext.textColorOverrides, targetContext.textItem);
        if (overrideColor) return overrideColor;
        return readTextFillColor(targetContext.textItem) || makeGrayColor(100);
    }

    /**
     * テキストの文字の色を読む（混在した書式などで読めないときは null）
     * @param {TextFrame} textFrame - 対象のテキスト
     * @returns {Color|null} 文字の色
     */
    function readTextFillColor(textFrame) {
        try {
            return textFrame.textRange.characterAttributes.fillColor || null;
        } catch (e) {
            return null;
        }
    }

    /**
     * 背面図形の色を読む（塗りがあれば塗り、無ければ線。複合パス・グループは最初のパス）
     * @param {PageItem} backdropItem - 背面図形
     * @returns {Color|null} 色（読めないときは null）
     */
    function readBackdropColor(backdropItem) {
        var colorSource = backdropItem;
        if (backdropItem.typename === 'CompoundPathItem') colorSource = backdropItem.pathItems[0];
        if (backdropItem.typename === 'GroupItem') colorSource = findFirstPathInGroup(backdropItem);
        if (!colorSource) return null;
        /* プラグインアイテムなど、塗りと線を持たないものもある / Some items, such as plug-in items, have no fill or stroke */
        try {
            if (colorSource.filled) return colorSource.fillColor;
            if (colorSource.stroked) return colorSource.strokeColor;
        } catch (e) { }
        return null;
    }

    /**
     * 白か（グレー・CMYK はほぼ0%、RGB はほぼ255、特色は濃度ほぼ0%）
     * @param {Color} checkedColor - 色
     * @returns {boolean} 白なら true
     */
    function isWhiteColor(checkedColor) {
        if (!checkedColor) return false;
        switch (checkedColor.typename) {
            case 'GrayColor':
                return checkedColor.gray <= 0.5;
            case 'CMYKColor':
                return checkedColor.cyan <= 0.5 && checkedColor.magenta <= 0.5 && checkedColor.yellow <= 0.5 && checkedColor.black <= 0.5;
            case 'RGBColor':
                return checkedColor.red >= 254.5 && checkedColor.green >= 254.5 && checkedColor.blue >= 254.5;
            case 'SpotColor':
                return checkedColor.tint <= 0.5;
            default:
                return false;
        }
    }

    /**
     * 置き換える背面図形ごとに、白い文字なら「背面図形の色を文字の色とみなす」組を集める
     * - グループの中の背面図形：同じグループの直下のテキスト
     * - グループの外の背面図形：選んだテキストすべて
     * @param {Object[]} replacements - 置き換える背面図形（{backdrop, enclosingGroup}）
     * @param {TextFrame[]} textItems - 選んだテキスト
     * @returns {Object[]} {textFrame: テキスト, color: 文字の色とみなす色} の配列
     */
    function collectTextColorOverrides(replacements, textItems) {
        var overrides = [];
        for (var i = 0; i < replacements.length; i++) {
            var backdropColor = readBackdropColor(replacements[i].backdrop);
            if (!backdropColor || isWhiteColor(backdropColor)) continue;
            var enclosingGroup = replacements[i].enclosingGroup;
            for (var j = 0; j < textItems.length; j++) {
                if (enclosingGroup && textItems[j].parent !== enclosingGroup) continue;
                if (!isWhiteColor(readTextFillColor(textItems[j]))) continue;
                overrides.push({ textFrame: textItems[j], color: backdropColor });
            }
        }
        return overrides;
    }

    /**
     * テキストに、文字の色とみなす色があれば返す
     * @param {Object[]} overrides - collectTextColorOverrides() の戻り値
     * @param {TextFrame} textFrame - 対象のテキスト
     * @returns {Color|null} 色（無ければ null）
     */
    function findTextColorOverride(overrides, textFrame) {
        if (!overrides || !textFrame) return null;
        for (var i = 0; i < overrides.length; i++) {
            if (overrides[i].textFrame === textFrame) return overrides[i].color;
        }
        return null;
    }

    /**
     * 背面図形に塗り／線を設定する
     * @param {PageItem} backdropItem - 背面図形
     * @param {Object} dialogControls - コントロール
     * @param {Object} targetContext - 対象の情報
     * @returns {void}
     */
    function applyBackdropStyle(backdropItem, dialogControls, targetContext) {
        /* 図形の変換後などに色を受け付けないことがある。そのときは薄いグレーの塗り / Falls back to a light gray fill */
        try {
            var backdropColor = resolveBackdropColor(dialogControls, targetContext);
            var isFillOn = dialogControls.cbFill.value;
            var isStrokeOn = dialogControls.cbStroke.value;
            backdropItem.filled = isFillOn;
            if (isFillOn) backdropItem.fillColor = backdropColor;
            backdropItem.stroked = isStrokeOn;
            if (isStrokeOn) {
                var strokeWidth = readLengthPoints(dialogControls.strokeWidthInput, 1);
                backdropItem.strokeWidth = (strokeWidth < 0) ? 1 : strokeWidth;
                /* 塗りと両方のときは、線を文字の色にする（カラーの設定は塗りに使う） / With a fill, the stroke takes the text color */
                backdropItem.strokeColor = isFillOn ? resolveTextColor(targetContext) : backdropColor;
            }
        } catch (e) {
            backdropItem.fillColor = makeGrayColor(20);
            backdropItem.filled = true;
            backdropItem.stroked = false;
        }
    }

    /**
     * 長方形の背面図形を作る（角丸・ピル形状はライブ効果）
     * @param {Document} doc - 対象ドキュメント
     * @param {Object} dialogControls - コントロール
     * @param {Object} geometry - 図形の寸法
     * @returns {PathItem} 作った図形
     */
    function createRectangleBackdrop(doc, dialogControls, geometry) {
        var rectTop = geometry.cy + geometry.rectH / 2;

        if (dialogControls.cbPill.value) {
            /* ピル形状：高さの半分を半径にし、幅は少なくとも「元の幅＋高さ」 / Pill: radius is half the height */
            var minPillWidth = Math.abs(geometry.baseW) * geometry.scaleRatio + geometry.rectH;
            var pillWidth = Math.max(geometry.rectW, minPillWidth);
            var pillShape = doc.pathItems.rectangle(rectTop, geometry.cx - pillWidth / 2, pillWidth, geometry.rectH);
            applyRoundCornersLive(pillShape, geometry.rectH / 2);
            return pillShape;
        }

        var rectShape = doc.pathItems.rectangle(rectTop, geometry.cx - geometry.rectW / 2, geometry.rectW, geometry.rectH);
        if (dialogControls.cbRoundEnable.value) applyRoundCornersLive(rectShape, readLengthPoints(dialogControls.roundInput, 0));
        return rectShape;
    }

    /**
     * 背面図形を作り、対象の背面に置いて色を付ける
     * @param {Document} doc - 対象ドキュメント
     * @param {Object} dialogControls - コントロール
     * @param {Object} targetContext - 対象の情報
     * @param {PreviewManager} [previewManager] - プレビューのときに渡す（作った図形を巻き戻しの対象に控える）
     * @param {number} [uniformSize] - ［大きさを揃える］のときの寸法（pt。長方形は正方形の一辺、楕円は直径）
     * @returns {PathItem} 作った図形
     */
    function createBackdrop(doc, dialogControls, targetContext, previewManager, uniformSize) {
        var geometry = computeBackdropGeometry(dialogControls, targetContext);
        /* ［大きさを揃える］のときは、いちばん大きい図形の寸法にする（長方形は正方形の一辺、楕円は直径） / Match Sizes uses the largest size */
        if (uniformSize && dialogControls.isRectangle) geometry.rectW = geometry.rectH = uniformSize;
        if (uniformSize && !dialogControls.isRectangle) geometry.diameter = uniformSize;
        var backdropShape;
        if (dialogControls.isRectangle) {
            backdropShape = createRectangleBackdrop(doc, dialogControls, geometry);
        } else {
            var diameter = geometry.diameter;
            backdropShape = doc.pathItems.ellipse(geometry.cy + diameter / 2, geometry.cx - diameter / 2, diameter, diameter);
            if (getShapeKey(dialogControls) === 'superellipse') morphPathToSuperellipse(backdropShape, geometry.cx, geometry.cy, diameter, diameter, readSuperellipseExponent(dialogControls));
        }
        /* 途中で失敗しても消せるよう、作った直後に控える / Track it right away so a later failure still cleans up */
        if (previewManager) previewManager.track(backdropShape);

        placeBehindItem(backdropShape, targetContext.targetItem);

        applyBackdropStyle(backdropShape, dialogControls, targetContext);
        return backdropShape;
    }

    /**
     * 図形を対象の直後（背面）へ移す。移せない位置（別のレイヤーの中など）なら最背面へ
     * @param {PageItem} movedItem - 移す図形
     * @param {PageItem} anchorItem - 基準のオブジェクト
     * @returns {void}
     */
    function placeBehindItem(movedItem, anchorItem) {
        try {
            movedItem.move(anchorItem, ElementPlacement.PLACEAFTER);
        } catch (e) {
            try {
                movedItem.zOrder(ZOrderMethod.SENDTOBACK);
            } catch (eZOrder) {
                logDebug('zOrder fallback failed: ' + eZOrder);
            }
        }
    }

    /**
     * 確定時の仕上げ：正円は「シェイプに変換」、長方形は「ライブパスファインダー（合体）」（スーパー楕円はそのまま）
     * @param {Document} doc - 対象ドキュメント
     * @param {PathItem} backdropShape - 背面図形
     * @param {Object} dialogControls - コントロール
     * @param {Object} targetContext - 対象の情報
     * @returns {PageItem} 仕上げたオブジェクト
     */
    function finalizeBackdropShape(doc, backdropShape, dialogControls, targetContext) {
        var shapeKey = getShapeKey(dialogControls);
        if (shapeKey === 'superellipse') return backdropShape;
        var menuCommand = (shapeKey === 'circle') ? 'Convert to Shape' : 'Live Pathfinder Add';
        try {
            var finalizedShape = runMenuCommandOnItem(doc, backdropShape, menuCommand);
            applyBackdropStyle(finalizedShape, dialogControls, targetContext);
            return finalizedShape;
        } catch (e) {
            logDebug(menuCommand + ' failed: ' + e);
            return backdropShape;
        }
    }

    /**
     * 背面図形を対象の背面に置く（グループ化がONなら対象と1つのグループにする。グループとして適用するときはテキストすべて）
     * @param {PageItem} backdropShape - 背面図形
     * @param {Object} targetContext - 対象の情報
     * @param {boolean} groupWithTarget - 対象とグループ化するか
     * @returns {PageItem} 配置後のオブジェクト（グループ化したときはグループ）
     */
    function placeBackdrop(backdropShape, targetContext, groupWithTarget) {
        var targetItem = targetContext.targetItem;
        /* 前面から順に入れ、背面図形を最後（最背面）に足す / Add front to back, then the backdrop last */
        var groupedItems = targetContext.groupedTextContexts ? targetContext.textItems : [targetItem];
        if (!groupWithTarget) {
            placeBehindItem(backdropShape, targetItem);
            return backdropShape;
        }

        try {
            var resultGroup = targetItem.parent.groupItems.add();
            try {
                resultGroup.move(targetItem, ElementPlacement.PLACEAFTER);
            } catch (eMoveGroup) {
                logDebug('group move failed: ' + eMoveGroup);
            }
            for (var i = 0; i < groupedItems.length; i++) groupedItems[i].move(resultGroup, ElementPlacement.PLACEATEND);
            backdropShape.move(resultGroup, ElementPlacement.PLACEATEND);
            return resultGroup;
        } catch (eGroup) {
            alert(labelValueText("alert.groupFailed", eGroup));
            return backdropShape;
        }
    }

    /**
     * 「ライブパスファインダー（中マド）」で文字部分を抜く
     * @param {Document} doc - 対象ドキュメント
     * @param {PageItem} resultItem - 配置後のオブジェクト
     * @returns {PageItem} 処理後のオブジェクト
     */
    function applyExclude(doc, resultItem) {
        try {
            return runMenuCommandOnItem(doc, resultItem, 'Live Pathfinder Exclude');
        } catch (e) {
            alert(labelValueText("alert.excludeFailed", e));
            doc.selection = null;
            return resultItem;
        }
    }

    // =========================================
    // 既存の背面図形の置き換え / Replacing an existing backdrop
    // =========================================

    /**
     * プレビュー用：既存の背面図形をすべて隠す（グループは解除せず、背面図形だけを隠す。巻き戻しで表示に戻る）
     * @param {Object} targetContext - 対象の情報
     * @param {PreviewManager} previewManager - プレビューの管理役
     * @returns {void}
     */
    function hideReplacedBackdrop(targetContext, previewManager) {
        for (var i = 0; i < targetContext.replacements.length; i++) previewManager.hideItem(targetContext.replacements[i].backdrop);
    }

    /**
     * 確定用：既存の背面図形をすべて削除する（グループは中身を出してから削除）
     * @param {Object} targetContext - 対象の情報
     * @returns {void}
     */
    function removeReplacedBackdrop(targetContext) {
        for (var i = 0; i < targetContext.replacements.length; i++) {
            var replacement = targetContext.replacements[i];
            if (replacement.enclosingGroup) {
                try {
                    releaseGroupChildren(replacement.enclosingGroup, replacement.backdrop);
                } catch (e) {
                    logDebug('removeReplacedBackdrop ungroup failed: ' + e);
                }
            }
            safeRemove(replacement.backdrop, 'existingBackdrop');
            safeRemove(replacement.enclosingGroup, 'enclosingGroup');
        }
        targetContext.replacements = [];
        targetContext.existingBackdrop = null;
        targetContext.enclosingGroup = null;
    }


    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 選択から処理対象を決める
     * @param {PageItem[]} selectionItems - 選択オブジェクト
     * @returns {Object} 対象の情報（テキスト、配置の基準、既存の背面図形など）
     */
    function resolveContext(selectionItems) {
        var textItems = collectSelectionTextFrames(selectionItems);
        var textItem = textItems[0] || null;
        var backdropMatch = findExistingBackdrop(selectionItems, textItem);
        /* 置き換える既存の背面図形。グループを複数選んだときは、グループごとの背面図形をすべて置き換える
           Backdrops to replace; with several groups selected, every group's backdrop is replaced */
        var replacements = (selectionItems.length >= 2) ? findGroupedBackdrops(selectionItems) : [];
        if (backdropMatch.backdrop) replacements.push({ backdrop: backdropMatch.backdrop, enclosingGroup: backdropMatch.enclosingGroup });
        return {
            /* 白い文字に色の付いた背面図形（［文字を白に］で作ったもの）は、背面図形の色を文字の色として扱う
               For white text on a colored backdrop (made with White Text), the backdrop's color stands in for the text color */
            textColorOverrides: collectTextColorOverrides(replacements, textItems),
            selectionItems: selectionItems,
            textItem: textItem,
            textItems: textItems, /* 選択したテキストすべて（前面から順） / every selected text, front first */
            isTextMode: !!textItem,
            /* テキストが無いときは、グループなど選択の先頭を配置の基準にする / Without text, the first selected item is the anchor */
            targetItem: textItem || backdropMatch.target || selectionItems[0],
            /* 形状の判定（AddBackdrop）や範囲の計測から外す背面図形は、最初の1つ / The first one is used for shape detection and excluded from measuring */
            existingBackdrop: replacements.length ? replacements[0].backdrop : null,
            enclosingGroup: replacements.length ? replacements[0].enclosingGroup : null,
            replacements: replacements,
            textVisualRects: {}, /* 天地の基準ごとの計測結果 / measured rects per height basis */
            textRectCaches: [] /* テキストを2つ以上選んだとき、テキストごとの計測結果 / per-text measured rects for multiple texts */
        };
    }

    /**
     * ［大きさを揃える］のとき、対象ごとの図形のうちいちばん大きい寸法を返す（正方形は一辺、楕円は直径）
     * @param {Object} dialogControls - コントロール
     * @param {Object[]} targetContexts - buildTargetContexts() の戻り値
     * @returns {number} 寸法（pt）。揃えないときは 0
     */
    function computeUniformSize(dialogControls, targetContexts) {
        if (targetContexts.length < 2) return 0;
        var isSquareUniform = dialogControls.isRectangle && dialogControls.cbSquare.value && dialogControls.cbUniformSquare.value;
        var isEllipseUniform = !dialogControls.isRectangle && dialogControls.cbUniformEllipse.value;
        if (!isSquareUniform && !isEllipseUniform) return 0;
        var largestSize = 0;
        for (var i = 0; i < targetContexts.length; i++) {
            var geometry = computeBackdropGeometry(dialogControls, targetContexts[i]);
            largestSize = Math.max(largestSize, isSquareUniform ? geometry.rectW : geometry.diameter);
        }
        return largestSize;
    }


    /**
     * 背面図形を作る対象の一覧を返す
     * - テキストが1つ以下：選択全体の対象のまま
     * - テキストが2つ以上：［それぞれに適用］はテキストごと、［グループとして適用］はテキストすべてをまとめた1つ（最背面のテキストの背面に置く）
     * @param {Object} targetContext - resolveContext() の戻り値
     * @param {Object} dialogControls - コントロール
     * @returns {Object[]} 対象の情報の配列
     */
    function buildTargetContexts(targetContext, dialogControls) {
        var textItems = targetContext.textItems;
        if (textItems.length < 2) return [targetContext];
        var textContexts = [];
        for (var i = 0; i < textItems.length; i++) {
            /* 計測結果はプレビューをまたいで使い回す / Reuse measurements across previews */
            if (!targetContext.textRectCaches[i]) targetContext.textRectCaches[i] = {};
            textContexts.push({
                selectionItems: [textItems[i]],
                textItem: textItems[i],
                textItems: [textItems[i]],
                isTextMode: true,
                targetItem: textItems[i],
                existingBackdrop: null,
                enclosingGroup: null,
                textVisualRects: targetContext.textRectCaches[i],
                textColorOverrides: targetContext.textColorOverrides
            });
        }
        if (getSelectedRadioKey(dialogControls.multiTextRadios, 'each') === 'each') return textContexts;
        return [{
            selectionItems: targetContext.selectionItems,
            textItem: textItems[0],
            textItems: textItems,
            isTextMode: true,
            targetItem: textItems[textItems.length - 1],
            existingBackdrop: targetContext.existingBackdrop,
            enclosingGroup: targetContext.enclosingGroup,
            textVisualRects: targetContext.textVisualRects,
            groupedTextContexts: textContexts,
            textColorOverrides: targetContext.textColorOverrides
        }];
    }

    /**
     * 選んだテキストに、ディセンダーのある欧文（g・j・p・q・y など）が含まれるか
     * @param {TextFrame[]} textItems - 対象のテキスト
     * @returns {boolean} 含まれれば true
     */
    function hasDescenderLetter(textItems) {
        var descenderPattern = /[gjpqy\u00B5\u00E7\u00FE\u0105\u0119\u012F\u0123\u0137\u013C\u0146\u014B\u0157\u015F\u0163\u0173\u0192\u0219\u021B]/;
        for (var i = 0; i < textItems.length; i++) {
            if (descenderPattern.test(String(textItems[i].contents || ''))) return true;
        }
        return false;
    }

    /**
     * 選んだテキストに、置き換えて天地を測る欧文が含まれるか
     * @param {TextFrame[]} textItems - 対象のテキスト
     * @returns {boolean} 含まれれば true
     */
    function hasCapHeightLetter(textItems) {
        for (var i = 0; i < textItems.length; i++) {
            var sourceText = String(textItems[i].contents || '');
            for (var j = 0; j < sourceText.length; j++) {
                if (isCapHeightTarget(sourceText.charCodeAt(j))) return true;
            }
        }
        return false;
    }

    /**
     * 対象に合わせてダイアログの初期状態を調整する
     * @param {Object} dialogControls - コントロール
     * @param {Object} targetContext - 対象の情報
     * @returns {void}
     */
    function adjustDialogForTarget(dialogControls, targetContext) {
        /* 既存の背面図形があれば形状を合わせる / Match the shape of an existing backdrop */
        if (targetContext.existingBackdrop) {
            selectShapeKey(dialogControls, detectShapeType(targetContext.existingBackdrop));
            syncShapeDependentPanels(dialogControls);
        }

        if (!targetContext.isTextMode) {
            /* テキストが無いときは「1文字」も使わない / No single-character mode without text */
            dialogControls.cbOneChar.value = false;
            dialogControls.cbOneChar.enabled = false;
            /* テキストが無いときは「テキストカラー」と「テキストの天地」を使わない / No text color or text height without text */
            if (dialogControls.rbTextColor.value) selectRadioKey(dialogControls.colorRadios, 'black', 'black');
            dialogControls.rbTextColor.enabled = false;
            dialogControls.cbWhiteText.value = false;
            dialogControls.cbWhiteText.enabled = false;
            dialogControls.heightBasisPanel.enabled = false;
            dialogControls.multiTextPanel.enabled = false;
            return;
        }

        /* テキストを2つ以上選んだときだけ［複数のテキスト］を使う / Multiple Texts needs two or more texts */
        dialogControls.multiTextPanel.enabled = targetContext.textItems.length >= 2;
        dialogControls.hasMultipleTexts = dialogControls.multiTextPanel.enabled;
        syncUniformSize(dialogControls);
        /* 欧文が無ければ［仮想ボディ］、ディセンダーのある文字があれば［ディセンダーを含む］、無ければ［ディセンダーを除く］
           Pick the height basis from the letters: Em Box without Latin letters */
        var autoHeightBasis = 'em';
        if (hasDescenderLetter(targetContext.textItems)) autoHeightBasis = 'hyhy';
        else if (hasCapHeightLetter(targetContext.textItems)) autoHeightBasis = 'hhh';
        selectRadioKey(dialogControls.heightBasisRadios, autoHeightBasis, 'hhh');

        /* 空白を除いて1文字だけなら「1文字」をON / Turn on single-character mode for a single visible character */
        if (String(targetContext.textItem.contents || '').replace(/\s+/g, '').length === 1) {
            dialogControls.cbOneChar.value = true;
        }
    }

    /**
     * キー入力で形状を切り替える（E: 楕円 / S: スーパー楕円 / R: 長方形）
     * 数値欄にフォーカスがあっても効く（押した文字は欄に入らない）
     * @param {Object} dialogControls - コントロール
     * @returns {void}
     */
    function addShapeKeyHandler(dialogControls) {
        /* ダイアログの入力欄はすべて数値 / Every field in this dialog is numeric */
        var numericFields = [
            dialogControls.scaleInput, dialogControls.marginVInput, dialogControls.marginHInput, dialogControls.roundInput,
            dialogControls.offsetXInput, dialogControls.offsetYInput, dialogControls.strokeWidthInput, dialogControls.textTintInput
        ];
        /**
         * キーで形状を切り替える（E：楕円＝楕円パネルの選択のまま、S：スーパー楕円、R：長方形）
         * @param {string} shapeKey - 'ellipse' | 'superellipse' | 'rect'
         * @returns {boolean} キーを使ったので true
         */
        function switchShapeByKey(shapeKey) {
            var nextShape = (shapeKey === 'ellipse') ? (dialogControls.rbSuperellipse.value ? 'superellipse' : 'circle') : shapeKey;
            selectShapeKey(dialogControls, nextShape);
            if (dialogControls.onShapeChanged) dialogControls.onShapeChanged();
            return true;
        }
        addKeyShortcuts(dialogControls.dialog, {
            "E": function () { return switchShapeByKey('ellipse'); },
            "S": function () { return switchShapeByKey('superellipse'); },
            "R": function () { return switchShapeByKey('rect'); }
        }, { numericFields: numericFields });
    }
    /**
     * 形状・スケールのイベントをつなぐ
     * @param {Object} dialogControls - コントロール
     * @param {Function} updatePreview - プレビューを更新する処理
     * @returns {void}
     */
    function bindShapeEvents(dialogControls, updatePreview) {
        var onShapeChanged = function () {
            syncShapeDependentPanels(dialogControls);
            updatePreview();
        };
        dialogControls.onShapeChanged = onShapeChanged;
        var onEllipseChanged = function () {
            syncSuperellipseSlider(dialogControls);
            updatePreview();
        };
        for (var ellipseKey in dialogControls.ellipseRadios) dialogControls.ellipseRadios[ellipseKey].onClick = onEllipseChanged;
        /* ドラッグ中も 0.1 刻みに合わせてプレビューする / Preview while dragging, snapped to 0.1 */
        dialogControls.superellipseSlider.onChanging = function () {
            setSuperellipseExponent(dialogControls, dialogControls.superellipseSlider.value);
            updatePreview();
        };
        addShapeKeyHandler(dialogControls);

        bindNumberField(dialogControls.scaleInput, updatePreview);
        dialogControls.cbOneChar.onClick = updatePreview;
    }
    /**
     * マージンのイベントをつなぐ
     * @param {Object} dialogControls - コントロール
     * @param {Function} updatePreview - プレビューを更新する処理
     * @returns {void}
     */
    function bindMarginEvents(dialogControls, updatePreview) {
        var onMarginLinkChanged = function () {
            syncMarginLink(dialogControls);
            updatePreview();
        };
        bindNumberField(dialogControls.marginVInput, onMarginLinkChanged);
        bindNumberField(dialogControls.marginHInput, updatePreview);
        dialogControls.onMarginLinkToggle = onMarginLinkChanged;
        dialogControls.cbSquare.onClick = function () {
            /* 正方形ONでピル形状をOFFにする / Square turns the pill shape off */
            if (dialogControls.cbSquare.value) {
                dialogControls.cbPill.value = false;
                syncRoundInput(dialogControls);
            }
            syncUniformSize(dialogControls);
            updatePreview();
        };
        dialogControls.cbUniformSquare.onClick = updatePreview;
        dialogControls.cbUniformEllipse.onClick = updatePreview;
    }

    /**
     * 角丸のイベントをつなぐ
     * @param {Object} dialogControls - コントロール
     * @param {Function} updatePreview - プレビューを更新する処理
     * @returns {void}
     */
    function bindRoundEvents(dialogControls, updatePreview) {
        bindNumberField(dialogControls.roundInput, function () {
            dialogControls.lastRoundRadius = readFieldNumber(dialogControls.roundInput, 0);
            updatePreview();
        });
        dialogControls.cbRoundEnable.onClick = function () {
            syncRoundInput(dialogControls);
            if (dialogControls.cbRoundEnable.value && !dialogControls.cbPill.value) dialogControls.roundInput.active = true;
            updatePreview();
        };
        dialogControls.cbPill.onClick = function () {
            syncRoundInput(dialogControls);
            updatePreview();
        };
    }

    /**
     * テキストの天地（ディセンダーを除く／含む）のイベントをつなぐ
     * @param {Object} dialogControls - コントロール
     * @param {Function} updatePreview - プレビューを更新する処理
     * @returns {void}
     */
    function bindHeightBasisEvents(dialogControls, updatePreview) {
        for (var basisKey in dialogControls.heightBasisRadios) dialogControls.heightBasisRadios[basisKey].onClick = updatePreview;
    }

    /**
     * 複数のテキスト（それぞれに適用／グループとして適用）のイベントをつなぐ
     * @param {Object} dialogControls - コントロール
     * @param {Function} updatePreview - プレビューを更新する処理
     * @returns {void}
     */
    function bindMultiTextEvents(dialogControls, updatePreview) {
        var onMultiTextChanged = function () {
            syncUniformSize(dialogControls);
            updatePreview();
        };
        for (var multiKey in dialogControls.multiTextRadios) dialogControls.multiTextRadios[multiKey].onClick = onMultiTextChanged;
    }

    /**
     * グループ化・中マド処理のイベントをつなぐ
     * @param {Object} dialogControls - コントロール
     * @param {Function} updatePreview - プレビューを更新する処理
     * @returns {void}
     */
    function bindGroupingEvents(dialogControls, updatePreview) {
        dialogControls.cbExclude.onClick = function () {
            /* 中マド処理にはグループ化とテキストカラーが要る / Exclude needs grouping and the text color */
            if (dialogControls.cbExclude.value) {
                dialogControls.cbGroupWithText.value = true;
                /* テキストが無いときは［文字の色］が無効なので選ばない / Text Color is disabled without text */
                if (dialogControls.rbTextColor.enabled) selectRadioKey(dialogControls.colorRadios, 'text', 'text');
                syncColor(dialogControls);
            }
            updatePreview();
        };
        dialogControls.cbGroupWithText.onClick = function () {
            if (!dialogControls.cbGroupWithText.value) dialogControls.cbExclude.value = false;
            updatePreview();
        };
    }

    /**
     * 位置の調整のイベントをつなぐ
     * @param {Object} dialogControls - コントロール
     * @param {Function} updatePreview - プレビューを更新する処理
     * @returns {void}
     */
    function bindOffsetEvents(dialogControls, updatePreview) {
        bindNumberField(dialogControls.offsetXInput, updatePreview);
        bindNumberField(dialogControls.offsetYInput, updatePreview);
    }

    /**
     * 塗りと線のイベントをつなぐ（どちらか1つは必ずオン。線だけにしたらカラーを［文字の色］に）
     * @param {Object} dialogControls - コントロール
     * @param {Function} updatePreview - プレビューを更新する処理
     * @returns {void}
     */
    function bindFillStrokeEvents(dialogControls, updatePreview) {
        dialogControls.cbFill.onClick = function () {
            /* 最後の1つはオフにできない / The last one cannot be turned off */
            if (!dialogControls.cbFill.value && !dialogControls.cbStroke.value) dialogControls.cbFill.value = true;
            syncFillStroke(dialogControls);
            updatePreview();
        };
        dialogControls.cbStroke.onClick = function () {
            if (!dialogControls.cbFill.value && !dialogControls.cbStroke.value) dialogControls.cbStroke.value = true;
            /* 線だけにしたら、カラーを［文字の色］にする（テキストが無いときは無効なので変えない）
               Stroke alone switches the color to Text Color (unless it is unavailable) */
            if (dialogControls.cbStroke.value && !dialogControls.cbFill.value && dialogControls.rbTextColor.enabled) {
                selectRadioKey(dialogControls.colorRadios, 'text', 'text');
                syncColor(dialogControls);
            }
            syncFillStroke(dialogControls);
            updatePreview();
        };
        bindNumberField(dialogControls.strokeWidthInput, updatePreview);
    }

    /**
     * カラーのイベントをつなぐ（［文字の色］と［カスタム］は別のグループにあるので、排他は selectRadioKey() で取る）
     * @param {Object} dialogControls - コントロール
     * @param {Function} updatePreview - プレビューを更新する処理
     * @returns {void}
     */
    function bindColorEvents(dialogControls, updatePreview) {
        /**
         * カラーのラジオを選ぶ
         * @param {string} colorKey - colorRadios のキー
         * @returns {void}
         */
        function selectColorKey(colorKey) {
            selectRadioKey(dialogControls.colorRadios, colorKey, 'black');
            syncColor(dialogControls);
            updatePreview();
        }
        for (var colorKey in dialogControls.colorRadios) {
            (function (radioKey) {
                dialogControls.colorRadios[radioKey].onClick = function () { selectColorKey(radioKey); };
            })(colorKey);
        }
        /* 色見本で色を選んだら［カスタム］にする / Picking a swatch color selects Custom */
        dialogControls.onCustomColorPicked = function () { selectColorKey('custom'); };
        bindNumberField(dialogControls.textTintInput, updatePreview);
        dialogControls.cbWhiteText.onClick = updatePreview;
    }


    /**
     * ダイアログのイベントをつなぐ
     * @param {Object} dialogControls - コントロール
     * @param {Function} updatePreview - プレビューを更新する処理
     * @returns {void}
     */
    function bindDialogEvents(dialogControls, updatePreview) {
        dialogControls.onPresetPick = function (preset) {
            applyPreset(dialogControls, preset);
            updatePreview();
        };
        bindShapeEvents(dialogControls, updatePreview);
        bindHeightBasisEvents(dialogControls, updatePreview);
        bindMultiTextEvents(dialogControls, updatePreview);
        bindMarginEvents(dialogControls, updatePreview);
        bindRoundEvents(dialogControls, updatePreview);
        bindGroupingEvents(dialogControls, updatePreview);
        bindOffsetEvents(dialogControls, updatePreview);
        bindFillStrokeEvents(dialogControls, updatePreview);
        bindColorEvents(dialogControls, updatePreview);
    }

    /**
     * テキストに付ける文字の色を決める
     * - ［文字を白に］がオン：白
     * - オフで、白い文字に色の付いた背面図形を置き換えるとき：背面図形の色に戻す（白い文字のままだと白い背景で見えない）
     * - それ以外：変えない（null）
     * @param {Object} dialogControls - コントロール
     * @param {Object} targetContext - 対象の情報
     * @param {TextFrame} textFrame - 対象のテキスト
     * @returns {Color|null} 付ける色（変えないときは null）
     */
    function getPlannedTextFill(dialogControls, targetContext, textFrame) {
        if (dialogControls.cbWhiteText.value) return makeGrayColor(0);
        return findTextColorOverride(targetContext.textColorOverrides, textFrame);
    }

    /**
     * 対象のテキストに文字の色を付ける（確定用。getPlannedTextFill() が null のテキストは変えない）
     * @param {Object} dialogControls - コントロール
     * @param {Object} targetContext - 対象の情報
     * @returns {void}
     */
    function applyPlannedTextFills(dialogControls, targetContext) {
        for (var i = 0; i < targetContext.textItems.length; i++) {
            var plannedColor = getPlannedTextFill(dialogControls, targetContext, targetContext.textItems[i]);
            if (plannedColor) setTextFill(targetContext.textItems[i], plannedColor);
        }
    }

    /**
     * テキストの文字の色を変える（ロックされた文字などで失敗してもログを出して続行）
     * @param {TextFrame} textFrame - 対象のテキスト
     * @param {Color} fillColor - 色
     * @returns {void}
     */
    function setTextFill(textFrame, fillColor) {
        try {
            textFrame.textRange.characterAttributes.fillColor = fillColor;
        } catch (e) {
            logDebug('setTextFill failed: ' + e);
        }
    }

    /**
     * プレビュー用：色を変えた複製を元のテキストの前に置き、元のテキストを隠す（巻き戻しで複製を消し、元を表示に戻す）
     * 複製は元を隠す前に作る（duplicate() は hidden を引き継ぐ）
     * @param {Object} dialogControls - コントロール
     * @param {Object} targetContext - 対象の情報
     * @param {PreviewManager} previewManager - プレビューの管理役
     * @returns {void}
     */
    function previewPlannedTextFills(dialogControls, targetContext, previewManager) {
        for (var i = 0; i < targetContext.textItems.length; i++) {
            var sourceText = targetContext.textItems[i];
            if (sourceText.hidden) continue;
            var plannedColor = getPlannedTextFill(dialogControls, targetContext, sourceText);
            if (!plannedColor) continue;
            setTextFill(previewManager.track(sourceText.duplicate(sourceText, ElementPlacement.PLACEBEFORE)), plannedColor);
            previewManager.hideItem(sourceText);
        }
    }


    /**
     * 確定処理：既存の背面図形を消し、対象ごとに背面図形を作って仕上げ、対象の背面に置く
     * @param {Document} doc - 対象ドキュメント
     * @param {Object} dialogControls - コントロール
     * @param {Object} targetContext - 対象の情報
     * @returns {void}
     */
    function commitBackdrop(doc, dialogControls, targetContext) {
        removeReplacedBackdrop(targetContext);
        var targetContexts = buildTargetContexts(targetContext, dialogControls);
        var uniformSize = computeUniformSize(dialogControls, targetContexts);
        var resultItems = [];
        for (var i = 0; i < targetContexts.length; i++) {
            var backdropShape = createBackdrop(doc, dialogControls, targetContexts[i], null, uniformSize);
            backdropShape = finalizeBackdropShape(doc, backdropShape, dialogControls, targetContexts[i]);
            /* 背面図形が文字の色を使うことがあるので、図形に色を付けたあとで文字の色を変える / Change the text color after the backdrop has read it */
            applyPlannedTextFills(dialogControls, targetContexts[i]);
            var resultItem = placeBackdrop(backdropShape, targetContexts[i], dialogControls.cbGroupWithText.value);
            if (dialogControls.cbExclude.value) resultItem = applyExclude(doc, resultItem);
            resultItems.push(resultItem);
        }
        doc.selection = null;
        for (var j = 0; j < resultItems.length; j++) {
            /* メニューコマンドの結果は選択できないことがある / The result of a menu command may refuse selection */
            try {
                resultItems[j].selected = true;
            } catch (e) {
                logDebug('result selection failed: ' + e);
            }
        }
    }

    /**
     * プレビューを作り直し、ダイアログの値を控える処理を作る
     * @param {Document} doc - 対象ドキュメント
     * @param {Object} dialogControls - コントロール
     * @param {Object} targetContext - 対象の情報
     * @param {PreviewManager} previewManager - プレビューの管理役
     * @returns {Function} プレビューを更新する処理
     */
    function createPreviewUpdater(doc, dialogControls, targetContext, previewManager) {
        return function () {
            previewManager.rollback();
            previewManager.addStep(function () {
                hideReplacedBackdrop(targetContext, previewManager);
                var targetContexts = buildTargetContexts(targetContext, dialogControls);
                var uniformSize = computeUniformSize(dialogControls, targetContexts);
                for (var i = 0; i < targetContexts.length; i++) {
                    createBackdrop(doc, dialogControls, targetContexts[i], previewManager, uniformSize);
                    previewPlannedTextFills(dialogControls, targetContexts[i], previewManager);
                }
            });
            /* 値が変わったら、プリセットの強調を合わせる / Keep the preset highlight in step with the values */
            refreshPresetButtons(dialogControls);
            saveDialogState(dialogControls);
        };
    }

    /**
     * ［透明グリッドを表示］［キャンセル］ボタンのイベントをつなぐ
     * @param {Object} dialogControls - コントロール
     * @param {PreviewManager} previewManager - プレビューの管理役
     * @returns {void}
     */
    function bindDialogButtons(dialogControls, previewManager) {
        dialogControls.btnTransparencyGrid.onClick = function () {
            /* 表示の切り替えなので Undo 履歴には残らない / A view toggle, so it adds no undo step */
            app.executeMenuCommand('TransparencyGrid Menu Item');
            app.redraw();
        };
        dialogControls.btnCancel.onClick = function () {
            previewManager.rollback();
            dialogControls.dialog.close(0);
        };
    }

    /**
     * エントリーポイント
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }
        var doc = app.activeDocument;
        var selectionItems = doc.selection;
        if (!selectionItems || selectionItems.length === 0) {
            alert(getLabel("alert.noSelection"));
            return;
        }

        var targetContext = resolveContext(selectionItems);
        dialogState = settingsStore.load(DEFAULT_SETTINGS);
        var hadSavedState = dialogState._hasSaved;
        var previewManager = new PreviewManager();

        var dialogControls = buildDialog();
        restoreDialogState(dialogControls);
        syncAllPanels(dialogControls);
        adjustDialogForTarget(dialogControls, targetContext);

        var updatePreview = createPreviewUpdater(doc, dialogControls, targetContext, previewManager);
        bindDialogEvents(dialogControls, updatePreview);
        bindDialogButtons(dialogControls, previewManager);

        dialogControls.dialog.onShow = function () {
            dialogControls.isDialogShown = true;
            /* 使える方の欄にカーソルを置く / Focus whichever field is available */
            if (dialogControls.scalePanel.isPresent) dialogControls.scaleInput.active = true;
            else dialogControls.marginVInput.active = true;
            if (!hadSavedState) {
                /* 計測に失敗しても初期値のまま開く / Keep the stock values if measuring fails */
                try {
                    applyDefaultsFromTarget(dialogControls, targetContext);
                } catch (e) {
                    logDebug('applyDefaultsFromTarget failed: ' + e);
                }
            }
            updatePreview();
        };

        addVersionFooter(dialogControls.dialog);
        prepareDialogWindow(dialogControls.dialog, SCRIPT_NAME);
        var dialogResult = dialogControls.dialog.show();
        saveDialogState(dialogControls);
        if (dialogResult !== 1) {
            previewManager.rollback();
            return;
        }

        /* プレビューを巻き戻し、確定処理を1回だけ実行（Undo 1段）/ Roll back, then run the final action once */
        previewManager.confirm(function () {
            commitBackdrop(doc, dialogControls, targetContext);
        });
    }

    try {
        main();
    } catch (err) {
        alert(labelValueText("alert.genericError", err));
    }

})();
