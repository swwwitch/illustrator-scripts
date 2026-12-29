#target illustrator
#targetengine "SwwwitchPalettes"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.ImportAndApplyGraphicStylePalette
Meta-Default-language=ja
Name=グラフィックスタイルを読み込んで適用
Name[en]=Import a graphic style and apply it
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.4.15
Release-Date=2026-07-01
Tags=text,テキスト
X-com.swwwitch-Script-Name=ImportAndApplyGraphicStylePalette
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ImportAndApplyGraphicStylePalette.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ImportAndApplyGraphicStylePalette.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/ImportAndApplyGraphicStylePalette.jsx
Description-BEGIN
[ja]
ポイント文字・パス上文字・図形＋テキストを、見た目を保ったままエリア内文字へ変換します。
あわせて、指定したファイルからグラフィックスタイルを取り込んで適用できます。
[en]
Converts point text, text on a path, or a shape plus text into area text while preserving the appearance.
A graphic style can be imported from a file you choose and applied at the same time.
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
    "Version": "1.4.15",
    "Name": "グラフィックスタイルを読み込んで適用",
    "X-com.swwwitch-Script-Name": "ImportAndApplyGraphicStylePalette",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ImportAndApplyGraphicStylePalette.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ImportAndApplyGraphicStylePalette.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/ImportAndApplyGraphicStylePalette.jsx"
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

    /* 大きさ調整「する」の既定倍率（幅・高さ）/ Default size-adjustment ratios (width, height) */
    var BUTTON_WIDTH_RATIO = 1.2;   /* 元の幅に対する倍率 / Ratio of original width */
    var BUTTON_HEIGHT_RATIO = 1.6;  /* 元の高さに対する倍率 / Ratio of original height */

    // =========================================
    // レイアウト / Layout
    // =========================================

    var SIZE_LABEL_WIDTH       = 44;                /* 「サイズ」ラベルの幅 / width of the Size label */
    var RATIO_INPUT_WIDTH      = 40;                /* 幅・高さの入力欄の幅 / width of the ratio fields */
    var STYLE_LIST_HEIGHT      = 120;               /* スタイル一覧の高さ / height of the style list */
    var FILE_NAME_WIDTH        = 240;               /* ファイル名表示の幅 / width of the file name label */
    var LOAD_BUTTON_ROW_MARGINS = [0, 7, 0, 0];     /* 読み込みボタン行の余白 / margins of the load button row */
    var BUTTON_HEIGHT_TRIM     = 2;                 /* パネル内のボタンの高さを詰める量（px）/ px trimmed from panel buttons */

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
    // 設定ファイル / Preferences file
    // =========================================

    /* 参照した AI ファイルとスタイル名の保存名（TextWithShapeToAreaType と ImportAndApplyGraphicStylePalette で共用）
       Store name for the picked AI file and its style names (shared by TextWithShapeToAreaType and ImportAndApplyGraphicStylePalette) */
    var STYLE_STORE_NAME = "TextWithShapeToAreaTypeStyles";
    /* 以前の設定ファイル（読み継ぎ用。消さない）/ Former prefs file (read for migration, never deleted) */
    var LEGACY_PREFS_FILE_NAME = "styles_for_TextWithShapeToAreaType.txt";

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

    /* 日英ラベル定義（カテゴリ構造）/ Japanese-English label definitions (categorized) */
    var LABELS = {
        dialog: {
            title: { ja: "エリア内文字に変換", en: "Convert to Area Type" },
            pickFile: { ja: "スタイルの AI ファイルを選択", en: "Select a style AI file" }
        },
        panel: {
            areaTypeOption: { ja: "エリア内文字オプション", en: "Area Type Options" },
            graphicStyle: { ja: "グラフィックスタイル", en: "Graphic style" },
            loadStyles: { ja: "スタイルの読み込み", en: "Load Styles" }
        },
        checkbox: {
            convertToAreaType: { ja: "エリア内文字に変換", en: "Convert to area type" },
            usedOnly: { ja: "ドキュメント内で使用しているもののみ", en: "Only those used in the document" }
        },
        radio: {
            doAdjust: { ja: "調整する", en: "Adjust" },
            dontAdjust: { ja: "調整しない", en: "Don't adjust" }
        },
        fieldLabel: {
            size: { ja: "サイズ", en: "Size" },
            widthRatio: { ja: "幅", en: "Width" },
            heightRatio: { ja: "高さ", en: "Height" }
        },
        listItem: {
            styleOriginal: { ja: "元の見た目", en: "Original appearance" }
        },
        status: {
            noFileSelected: { ja: "ファイル未選択", en: "No file selected" }
        },
        button: {
            runConvert: { ja: "変換", en: "Convert" },
            clearStyle: { ja: "クリア", en: "Clear" },
            openStylePanel: { ja: "パネル", en: "Panel" },
            load: { ja: "読み込み", en: "Load" },
            reload: { ja: "再読み込み", en: "Reload" }
        },
        tooltip: {
            convertToAreaType: {
                ja: "オンにすると、［変換］でポイント文字・パス上文字（またはテキストと長方形）をエリア内文字に変換します。オフのときは選んだグラフィックスタイルを適用するだけです。",
                en: "When on, Convert turns point text, path text, or text plus a rectangle into area type. When off, Convert only applies the chosen graphic style."
            },
            doAdjust: {
                ja: "ポイント文字を変換するとき、実寸に幅・高さの倍率を掛けた枠にし、元の見た目ならボタン状の背景を付けます。",
                en: "When converting point text, sizes the frame to the measured size times the width and height ratios, and adds a button-shaped background for the original appearance."
            },
            dontAdjust: { ja: "ポイント文字を変換するとき、実寸と同じ大きさの枠にします。", en: "When converting point text, makes the frame the same size as the text." },
            widthRatio: { ja: "枠の幅を、テキストの実寸に対する割合（%）で指定します。", en: "Frame width as a percentage of the text's measured width." },
            heightRatio: { ja: "枠の高さを、テキストの実寸に対する割合（%）で指定します。", en: "Frame height as a percentage of the text's measured height." },
            styleList: {
                ja: "選ぶと、選択中のオブジェクトにすぐ適用します。「元の見た目」は何も適用しません。",
                en: "Picking a style applies it to the selected objects right away. “Original appearance” applies nothing."
            },
            runConvert: {
                ja: "［エリア内文字に変換］がオンなら選択をエリア内文字に変換し、オフなら選んだグラフィックスタイルを選択に適用します。",
                en: "Converts the selection to area type when “Convert to area type” is on; otherwise applies the chosen graphic style to the selection."
            },
            openStylePanel: { ja: "グラフィックスタイルパネルに移動", en: "Go to the Graphic Styles panel." },
            clearStyle: { ja: "未使用のグラフィックスタイルを削除", en: "Delete unused graphic styles." },
            load: {
                ja: "「読み込み」でスタイルの AI ファイルを選択してください。",
                en: "Click “Load” to choose a style AI file."
            },
            reload: { ja: "記憶したファイルからスタイルを取り込み直します。", en: "Re-import styles from the remembered file." },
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
            selectText: {
                ja: "ポイント文字・パス上文字、またはテキストと図形を選択してください。",
                en: "Please select point text, path text, or text and a shape."
            },
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            rectangleOnly: {
                ja: "フレームに使える図形は長方形のみです。長方形を選択してください。",
                en: "Only a rectangle can serve as the frame. Please select a rectangle."
            },
            fileNotFound: {
                ja: "指定されたファイルが見つかりません：\n",
                en: "The specified file was not found:\n"
            },
            fileAlreadyOpen: {
                ja: "このファイルは開いています。閉じてからもう一度選んでください：\n",
                en: "This file is open. Close it and choose it again:\n"
            },
            styleNotFound: {
                ja: "このドキュメントにグラフィックスタイル「{name}」がありません。",
                en: "This document has no graphic style “{name}”."
            },
            staleList: {
                ja: "ドキュメントが切り替わったため、スタイルの一覧を読み込み直しました。スタイルを選び直してください。",
                en: "The active document has changed, so the style list was reloaded. Please choose the style again."
            },
            stylesNotRestored: {
                ja: "使用中のスタイルを調べるために一時的に削除したスタイルのうち、{count} 個を元に戻せませんでした。［編集］メニューの［取り消し］で戻せるか確かめてください。",
                en: "{count} graphic styles that were removed temporarily to find the used ones could not be restored. Check whether Edit > Undo brings them back."
            },
            itemsFailed: { ja: "{count} 個のオブジェクトを処理できませんでした。", en: "{count} objects could not be processed." },
            busy: {
                ja: "前の処理がまだ終わっていません。終わってからもう一度お試しください。",
                en: "The previous operation is still running. Try again once it has finished."
            },
            noResult: { ja: "処理に時間がかかっています。終わるまでお待ちください。", en: "This is taking a while. Please wait until it finishes." },
            failed: { ja: "処理できませんでした。\n{message}", en: "The operation failed.\n{message}" }
        }
    };

    // =========================================
    // BridgeTalk 委譲基盤 / BridgeTalk delegation
    // 常駐パレットの app は表示中に DOM 接続を失うため、DOM を触る処理は worker 関数に集約し、
    // 押下のたびにメインエンジン（illustrator）へ同期委譲する。
    // A resident palette's app loses its DOM connection while shown, so DOM work lives in worker
    // functions and is delegated synchronously to the main engine (illustrator) on each action.
    // =========================================

    /* 戻り値マーカー / Result markers */
    var MARKER_OK = "OK";
    var MARKER_NODOC = "NODOC";
    var MARKER_NOSEL = "NOSEL";
    var MARKER_ERR = "ERR";

    /* 委譲する worker 関数を全登録（追加漏れ防止）。
       worker 関数内は「// 行コメント禁止・/* *\/ のみ・必ずセミコロンで終える」（toString が改行を消すため）。
       Register every worker function here (avoid omissions). Inside workers: no // comments, /* *\/ only,
       always end statements with a semicolon (toString strips newlines). */
    var WORKER_FUNCS = [];

    /* 再入防止ガード / Re-entrancy guard */
    var isBusy = false;

    /**
     * 登録された worker 関数を連結して worker ソースを生成する
     * @returns {string} worker 関数のソース
     */
    function buildWorkerSource() {
        var workerSource = "";
        for (var i = 0; i < WORKER_FUNCS.length; i++) {
            workerSource += WORKER_FUNCS[i].toString() + "\n";
        }
        return workerSource;
    }

    /* タイムアウトのあと、遅れて届く結果を待つ上限（ミリ秒）。待つあいだは次の処理を送らない（押し直しで二重に実行しないため）
       How long to wait for a late result after a timeout (ms); nothing more is sent meanwhile, so pressing again never runs the work twice */
    var LATE_RESULT_WAIT_MS = 120000;
    /* 遅れて届く結果を待っている期限（0 なら待っていない）/ Deadline while waiting for a late result (0 = not waiting) */
    var lateResultDeadline = 0;

    /**
     * worker 呼び出し式をメインエンジンへ同期委譲し、戻り値の文字列を返す。
     * タイムアウトしたあとは、遅れて結果が届くまで（上限 LATE_RESULT_WAIT_MS）送らずに "ERR:busy" を返す
     * @param {string} callExpr - 文字列を返す式（例: 'workerOpenStylePanel()'）
     * @returns {string} worker の戻り値（失敗時は "ERR:..."）
     */
    function delegate(callExpr) {
        if (isBusy) return MARKER_ERR + ":busy";
        if (lateResultDeadline > (new Date()).getTime()) return MARKER_ERR + ":busy";
        lateResultDeadline = 0;
        isBusy = true;
        var resultHolder = { result: null };
        /* BridgeTalk の送信は失敗しうる / Sending through BridgeTalk can fail */
        try {
            var payload = buildWorkerSource() + "\n" + callExpr + ";";
            var bridgeTalk = new BridgeTalk();
            bridgeTalk.target = BridgeTalk.appSpecifier;
            /* バックスラッシュ・多バイト・改行の破損を避けるため encodeURIComponent で包む
               Wrap via encodeURIComponent to avoid backslash / multibyte / newline corruption */
            bridgeTalk.body = "eval(decodeURIComponent(\"" + encodeURIComponent(payload) + "\"));";
            /* 遅れて届いた結果でも待ちを解く / a late result also ends the wait */
            bridgeTalk.onResult = function (message) { resultHolder.result = message.body; lateResultDeadline = 0; };
            bridgeTalk.onError = function (message) { resultHolder.result = MARKER_ERR + ":" + message.body; lateResultDeadline = 0; };
            bridgeTalk.send(10); /* 同期送信 / Synchronous send */
            /* 結果が無い＝タイムアウト。メインエンジンはまだ処理を続けている / no result = timed out; the main engine is still working */
            if (resultHolder.result === null) lateResultDeadline = (new Date()).getTime() + LATE_RESULT_WAIT_MS;
        } catch (e) {
            resultHolder.result = MARKER_ERR + ":" + e;
        } finally {
            isBusy = false;
        }
        return (resultHolder.result === null) ? (MARKER_ERR + ":noresult") : resultHolder.result;
    }

    /**
     * worker 呼び出し式をメインエンジンへ非同期で送り、戻り値の文字列を onDone に渡す（時間がかかりうる読み込み・一覧作り・変換用）。
     * 結果が届くまで（上限 LATE_RESULT_WAIT_MS）は delegate() も delegateAsync() も送らずに "ERR:busy" を返す（押し直しで二重に実行しないため）
     * @param {string} callExpr - 文字列を返す式（例: 'workerImportStyles("…")'）
     * @param {Function} onDone - 戻り値の文字列を受け取る関数（失敗時は "ERR:..."）
     * @returns {void}
     */
    function delegateAsync(callExpr, onDone) {
        if (isBusy || lateResultDeadline > (new Date()).getTime()) {
            onDone(MARKER_ERR + ":busy");
            return;
        }
        lateResultDeadline = (new Date()).getTime() + LATE_RESULT_WAIT_MS;
        /* 待ちを解いてから渡す。パレットを閉じたあとに届いた結果で例外になっても止めない
           End the wait before handing over; a result that arrives after the palette closed must not throw */
        function finish(resultText) {
            lateResultDeadline = 0;
            try { onDone(resultText); } catch (e) { $.writeln("delegateAsync: " + e); }
        }
        try {
            var payload = buildWorkerSource() + "\n" + callExpr + ";";
            var bridgeTalk = new BridgeTalk();
            bridgeTalk.target = BridgeTalk.appSpecifier;
            bridgeTalk.body = "eval(decodeURIComponent(\"" + encodeURIComponent(payload) + "\"));";
            bridgeTalk.onResult = function (message) { finish(message.body); };
            bridgeTalk.onError = function (message) { finish(MARKER_ERR + ":" + message.body); };
            bridgeTalk.send(); /* 待たずに戻る / Returns without waiting */
        } catch (e) {
            finish(MARKER_ERR + ":" + e);
        }
    }

    /**
     * 文字列を委譲用の JS 文字列リテラルへエスケープする
     * @param {string} text - エスケープする文字列
     * @returns {string} ダブルクォートで囲んだ文字列リテラル
     */
    function jsStringLiteral(text) {
        var sourceText = String(text);
        var literalText = '"';
        for (var i = 0; i < sourceText.length; i++) {
            var character = sourceText.charAt(i);
            if (character === '\\') literalText += '\\\\';
            else if (character === '"') literalText += '\\"';
            else if (character === '\n') literalText += '\\n';
            else if (character === '\r') literalText += '\\r';
            else if (character === '\t') literalText += '\\t';
            else literalText += character;
        }
        return literalText + '"';
    }

    /**
     * worker の "OK:<改行で連結して encodeURIComponent した一覧>" 形式の戻り値を解析する
     * （タブや改行が転送で化けても読めるよう、一覧は worker 側で encodeURIComponent してある）
     * @param {string} resultText - worker の戻り値
     * @returns {{ok: boolean, marker: string, items: string[], text: string}} 解析結果（text は戻り値そのもの）
     */
    function parseMarkerList(resultText) {
        if (!resultText) return { ok: false, marker: MARKER_ERR, items: [], text: MARKER_ERR + ":noresult" };
        var colonIndex = resultText.indexOf(":");
        var marker = (colonIndex >= 0) ? resultText.substring(0, colonIndex) : resultText;
        if (marker !== MARKER_OK) return { ok: false, marker: marker, items: [], text: resultText };
        var listText = (colonIndex >= 0) ? resultText.substring(colonIndex + 1) : "";
        /* 不正なエスケープは decodeURIComponent が例外を投げる / decodeURIComponent throws on malformed escapes */
        try { listText = decodeURIComponent(listText); } catch (e) { return { ok: false, marker: MARKER_ERR, items: [], text: resultText }; }
        var listItems = listText.length ? listText.split("\n") : [];
        return { ok: true, marker: MARKER_OK, items: listItems, text: resultText };
    }

    /**
     * worker の戻り値が失敗なら、その内容をアラートで知らせる
     * @param {string} resultText - worker の戻り値
     * @param {string} [styleName] - 適用しようとしたスタイル名（NOSTYLE のとき表示する）
     * @returns {boolean} 成功（"OK" か "OK:…"）なら true
     */
    function alertIfWorkerFailed(resultText, styleName) {
        var text = (resultText == null) ? (MARKER_ERR + ":noresult") : String(resultText);
        if (text === MARKER_OK || text.indexOf(MARKER_OK + ":") === 0) return true;
        if (text === MARKER_NODOC) alert(getLabel("alert.noDocument"));
        else if (text === MARKER_NOSEL || text === "NOTEXT") alert(getLabel("alert.selectText"));
        else if (text === "RECTONLY") alert(getLabel("alert.rectangleOnly"));
        else if (text === "NOSTYLE") alert(getLabel("alert.styleNotFound", { name: styleName || "" }));
        else if (text.indexOf("FAILED:") === 0) alert(getLabel("alert.itemsFailed", { count: text.substring(7) }));
        else if (text === MARKER_ERR + ":busy") alert(getLabel("alert.busy"));
        else if (text === MARKER_ERR + ":noresult") alert(getLabel("alert.noResult"));
        else alert(getLabel("alert.failed", { message: text }));
        return false;
    }

    // ---- worker 関数 / Worker functions（メインエンジンで実行 / run in the main engine）----
    // toString() で送るため JSDoc を付けず、説明は関数の外の1行コメントにする
    // Serialized with toString(), so no JSDoc: each worker is described by a one-line comment outside it

    // 一時アクション・ワーカー版（再利用パーツ） / Temporary action, worker version (reusable)

    /**
     * メインエンジンへ送る文字列を、呼び出し式に埋め込める引数リテラルにする（パレット側で使う）
     * @param {string} sourceText - 送る文字列
     * @returns {string} decodeURIComponent("…") の形の式
     */
    function buildTemporaryActionWorkerArg(sourceText) {
        return 'decodeURIComponent("' + encodeURIComponent(String(sourceText)) + '")';
    }

    /**
     * workerRunTemporaryAction の呼び出し式を組み立てる（パレット側で使う。評価結果は true / false）
     * @param {string} actionSource - アクション定義のテキスト
     * @param {string} setName - アクションセット名
     * @param {string} actionName - 実行するアクション名
     * @returns {string} メインエンジンで評価する呼び出し式
     */
    function buildTemporaryActionWorkerCall(actionSource, setName, actionName) {
        return "workerRunTemporaryAction("
            + buildTemporaryActionWorkerArg(actionSource) + ", "
            + buildTemporaryActionWorkerArg(setName) + ", "
            + buildTemporaryActionWorkerArg(actionName) + ")";
    }

    /* 送るワーカー関数の一覧（関数宣言は巻き上がるのでここで参照できる） / Worker functions to send (declarations are hoisted) */
    var TEMPORARY_ACTION_WORKER_FUNCS = [
        workerToActionHex,
        workerBuildActionNameLines,
        workerUnloadTemporaryActionSet,
        workerLoadTemporaryActionSet,
        workerRunTemporaryAction
    ];

    function workerToActionHex(sourceText) {
        var utf8Text = unescape(encodeURIComponent(String(sourceText)));
        var hexText = "";
        for (var i = 0; i < utf8Text.length; i++) {
            var hexByte = utf8Text.charCodeAt(i).toString(16);
            hexText += (hexByte.length < 2 ? "0" : "") + hexByte;
        }
        return hexText;
    }

    function workerBuildActionNameLines(indent, nameText, fieldName) {
        var nameHex = workerToActionHex(nameText);
        return [
            indent + "/" + (fieldName || "name") + " [ " + (nameHex.length / 2),
            indent + String.fromCharCode(9) + nameHex,
            indent + "]"
        ];
    }

    function workerUnloadTemporaryActionSet(setName) {
        try {
            app.unloadAction(setName, "");
        } catch (e) {
        }
    }

    function workerLoadTemporaryActionSet(actionSource, setName) {
        var actionFile = new File(Folder.temp + "/" + setName + "_" + new Date().getTime() + ".aia");
        try {
            actionFile.encoding = "UTF-8";
            if (!actionFile.open("w")) throw new Error("cannot open " + actionFile.fsName);
            actionFile.write(actionSource);
            actionFile.close();
            workerUnloadTemporaryActionSet(setName);
            app.loadAction(actionFile);
            return true;
        } catch (e) {
            $.writeln("workerLoadTemporaryActionSet: " + e);
            return false;
        } finally {
            try { actionFile.close(); } catch (closeError) { }
            try { actionFile.remove(); } catch (removeError) { }
        }
    }

    function workerRunTemporaryAction(actionSource, setName, actionName) {
        if (!workerLoadTemporaryActionSet(actionSource, setName)) return false;
        try {
            app.doScript(actionName, setName);
            return true;
        } catch (e) {
            $.writeln("workerRunTemporaryAction: " + e);
            return false;
        } finally {
            workerUnloadTemporaryActionSet(setName);
        }
    }

    /* 区切りの文（直後のコメントが最後のワーカーに取り込まれるのを防ぐ） / Separator statement: keeps the comments below out of the last worker */
    var TEMPORARY_ACTION_WORKER_END = true;

    // 一時アクション・ワーカー版（再利用パーツ）ここまで / End of the reusable temporary action worker
    WORKER_FUNCS.push.apply(WORKER_FUNCS, TEMPORARY_ACTION_WORKER_FUNCS);

    /* worker: グラフィックスタイルパネルを表示 / Show the Graphic Styles panel */
    function workerOpenStylePanel() {
        try {
            app.executeMenuCommand("Adobe Style Palette");
            return "OK";
        } catch (e) {
            return "ERR:" + e;
        }
    }
    WORKER_FUNCS.push(workerOpenStylePanel);

    /* worker: メニューコマンド1件のイベントブロックを組み立て / Build one menu-command event block */
    function workerMenuEventBlock(eventIndex, internalName, localizedNameHex, commandNameHex, value, hasDialog) {
        var blockLines = [];
        blockLines.push("\t/event-" + eventIndex + " {");
        blockLines.push("\t\t/useRulersIn1stQuadrant 1");
        blockLines.push("\t\t/internalName (" + internalName + ")");
        blockLines.push("\t\t/localizedName [ " + (localizedNameHex.length / 2));
        blockLines.push("\t\t\t" + localizedNameHex);
        blockLines.push("\t\t]");
        blockLines.push("\t\t/isOpen 0");
        blockLines.push("\t\t/isOn 1");
        blockLines.push("\t\t/hasDialog " + (hasDialog ? "1" : "0"));
        if (hasDialog) { blockLines.push("\t\t/showDialog 0"); }
        blockLines.push("\t\t/parameterCount 1");
        blockLines.push("\t\t/parameter-1 {");
        blockLines.push("\t\t\t/key 1835363957");
        blockLines.push("\t\t\t/showInPalette 1");
        blockLines.push("\t\t\t/type (enumerated)");
        blockLines.push("\t\t\t/name [ " + (commandNameHex.length / 2));
        blockLines.push("\t\t\t\t" + commandNameHex);
        blockLines.push("\t\t\t]");
        blockLines.push("\t\t\t/value " + value);
        blockLines.push("\t\t}");
        blockLines.push("\t}");
        return blockLines.join("\n");
    }
    WORKER_FUNCS.push(workerMenuEventBlock);

    /* worker: グラフィックスタイル用「未使用をすべて選択 → 削除」の一時アクション定義を組み立て
       Build the "Select All Unused -> Delete" action for graphic styles */
    function workerBuildPruneAction(setName, actionName) {
        var internalName = "ai_plugin_styles";
        var localizedNameHex = "e382b0e383a9e38395e382a3e38383e382afe382b9e382bfe382a4e383ab";
        var selectValue = 14;
        var deleteValue = 3;
        var deleteNameHex = "44656c657465205374796c65";
        var selectAllUnusedHex = "53656c65637420416c6c20556e75736564";
        var aiaParts = [];
        aiaParts.push("/version 3");
        aiaParts.push.apply(aiaParts, workerBuildActionNameLines("", setName));
        aiaParts.push("/isOpen 1");
        aiaParts.push("/actionCount 1");
        aiaParts.push("/action-1 {");
        aiaParts.push.apply(aiaParts, workerBuildActionNameLines("\t", actionName));
        aiaParts.push("\t/keyIndex 0");
        aiaParts.push("\t/colorIndex 0");
        aiaParts.push("\t/isOpen 1");
        aiaParts.push("\t/eventCount 2");
        aiaParts.push(workerMenuEventBlock(1, internalName, localizedNameHex, selectAllUnusedHex, selectValue, false));
        aiaParts.push(workerMenuEventBlock(2, internalName, localizedNameHex, deleteNameHex, deleteValue, true));
        aiaParts.push("}");
        return aiaParts.join("\n");
    }
    WORKER_FUNCS.push(workerBuildPruneAction);

    /* worker: 未使用グラフィックスタイルをアクションで削除し、削除件数を返す（アクションを実行できなければ -1）/ Prune unused graphic styles, return the count (-1 when the action could not run) */
    function workerPruneUnusedCore(doc) {
        var countBefore = doc.graphicStyles.length;
        var source = workerBuildPruneAction("ImportAndApplyGraphicStyle_Prune", "TemporaryActionName");
        if (!workerRunTemporaryAction(source, "ImportAndApplyGraphicStyle_Prune", "TemporaryActionName")) { return -1; }
        try { app.redraw(); } catch (e) { /* ignore */ }
        var removed = countBefore - doc.graphicStyles.length;
        if (removed < 0) { removed = 0; }
        return removed;
    }
    WORKER_FUNCS.push(workerPruneUnusedCore);

    /* worker: 未使用スタイル名の集合を取得（未使用削除→残りから判定→削除があれば undo で復元）。
       DOM にはオブジェクトに適用中のスタイルを読む手段が無いため、削除して取り消す方法のまま。undo で戻らなかった数を missing に入れる
       Get the set of unused style names (delete unused, classify by what remains, undo only if deleted).
       The DOM cannot tell which style an object uses, so this keeps the delete-and-undo approach; styles the undo did not bring back are counted in missing */
    function workerComputeUnusedSet(doc) {
        var computed = { unused: {}, missing: 0 };
        var namesBefore = [];
        var i;
        for (i = 1; i < doc.graphicStyles.length; i++) { namesBefore.push(doc.graphicStyles[i].name); }
        if (namesBefore.length === 0) { return computed; }
        var lengthBefore = doc.graphicStyles.length;
        workerPruneUnusedCore(doc);
        var remainingNames = {};
        var j;
        for (j = 1; j < doc.graphicStyles.length; j++) { remainingNames[doc.graphicStyles[j].name] = true; }
        var k;
        for (k = 0; k < namesBefore.length; k++) {
            if (!remainingNames[namesBefore[k]]) { computed.unused[namesBefore[k]] = true; }
        }
        if (doc.graphicStyles.length < lengthBefore) {
            try { app.undo(); app.redraw(); } catch (e) { /* ignore */ }
            /* the delete may span several undo steps or stop midway: count the names that did not come back */
            var restoredNames = {};
            var m;
            for (m = 1; m < doc.graphicStyles.length; m++) { restoredNames[doc.graphicStyles[m].name] = true; }
            var n;
            for (n = 0; n < namesBefore.length; n++) {
                if (!restoredNames[namesBefore[n]]) { computed.missing++; }
            }
        }
        return computed;
    }
    WORKER_FUNCS.push(workerComputeUnusedSet);

    /* worker: ドキュメントの識別子（パスか名前）。一覧を読んだあとにドキュメントが切り替わったかを見分ける
       Document key (path or name), to notice a switch to another document after the list was read */
    function workerDocKey(doc) {
        var docPath = "";
        try { docPath = doc.fullName.fsName; } catch (e) { docPath = ""; }
        if (!docPath) { try { docPath = doc.name; } catch (e2) { docPath = ""; } }
        return docPath;
    }
    WORKER_FUNCS.push(workerDocKey);

    /* worker: 現在のドキュメントのグラフィックスタイル名を返す（既定と temp_style を除外、usedOnly で未使用も除外）
       戻り値: "OK:" + [ドキュメントの識別子, 名前…] を \n 連結して encodeURIComponent したもの / "NODOC"。
       usedOnly で一時的に削除したスタイルが戻らなかったときは "NOTRESTORED:" + 数 + ":" + 同じ一覧
       Return the document's graphic-style names (skip default and temp_style; usedOnly also skips unused).
       Returns "OK:" + [document key, names...] joined by \n and percent-encoded, or "NODOC".
       When usedOnly could not restore the styles it removed: "NOTRESTORED:" + count + ":" + the same list */
    function workerGetStyleNames(usedOnly) {
        if (app.documents.length === 0) { return "NODOC"; }
        var doc = app.activeDocument;
        var computed = { unused: {}, missing: 0 };
        if (usedOnly) { computed = workerComputeUnusedSet(doc); }
        var styleNames = [workerDocKey(doc)];
        var i;
        for (i = 1; i < doc.graphicStyles.length; i++) {
            var styleName = doc.graphicStyles[i].name;
            if (styleName === "temp_style") { continue; }
            if (usedOnly && computed.unused[styleName]) { continue; }
            styleNames.push(styleName);
        }
        var listText = encodeURIComponent(styleNames.join("\n"));
        if (computed.missing > 0) { return "NOTRESTORED:" + computed.missing + ":" + listText; }
        return "OK:" + listText;
    }
    WORKER_FUNCS.push(workerGetStyleNames);

    /* worker: 未使用グラフィックスタイルを削除。戻り値: "OK:" + 件数 / "NODOC" / "ERR:action"
       Prune unused graphic styles. Returns "OK:" + count, or "NODOC" / "ERR:action" */
    function workerPruneUnused() {
        if (app.documents.length === 0) { return "NODOC"; }
        var removed = workerPruneUnusedCore(app.activeDocument);
        if (removed < 0) { return "ERR:action"; }
        return "OK:" + removed;
    }
    WORKER_FUNCS.push(workerPruneUnused);

    /* worker: 指定 AI ファイルからグラフィックスタイルを現在のドキュメントへ取り込む
       開いているファイルは app.open が同じドキュメントを返し、保存せずに閉じてしまうため "ALREADYOPEN" を返して触らない。
       例外のときも、開いたファイルは閉じて元のドキュメントへ戻す
       戻り値: "OK:" + 実際に登録された名前を \n 連結して encodeURIComponent したもの / "NOFILE" / "NODOC" / "ALREADYOPEN"
       Import graphic styles from the AI file into the current document.
       A file that is already open is left alone ("ALREADYOPEN"): app.open would return it and it would be closed unsaved.
       Returns "OK:" + the registered names joined by \n and percent-encoded, or "NOFILE" / "NODOC" / "ALREADYOPEN" */
    function workerImportStyles(filePath) {
        var styleFile = new File(filePath);
        if (!styleFile.exists) { return "NOFILE"; }
        if (app.documents.length === 0) { return "NODOC"; }
        var d;
        for (d = 0; d < app.documents.length; d++) {
            var openPath = "";
            try { openPath = app.documents[d].fullName.fsName; } catch (eOpen) { openPath = ""; }
            if (openPath !== "" && openPath === styleFile.fsName) { return "ALREADYOPEN"; }
        }
        var destinationDoc = app.activeDocument;
        var styleSourceDoc = app.open(styleFile);
        var sourceStyleNames = [];
        var i;
        try {
            for (i = 1; i < styleSourceDoc.graphicStyles.length; i++) { sourceStyleNames.push(styleSourceDoc.graphicStyles[i].name); }
            app.executeMenuCommand("selectallinartboard");
            app.executeMenuCommand("copy");
        } finally {
            /* close the source and return to the destination even when copying fails */
            try { styleSourceDoc.close(SaveOptions.DONOTSAVECHANGES); } catch (eClose) { }
            app.activeDocument = destinationDoc;
        }
        var importLayerName = "// _imported";
        var importLayer;
        try { importLayer = destinationDoc.layers.getByName(importLayerName); }
        catch (e) { importLayer = destinationDoc.layers.add(); importLayer.name = importLayerName; }
        importLayer.locked = false;
        importLayer.visible = true;
        destinationDoc.activeLayer = importLayer;
        var layersBeforePaste = [];
        var p;
        for (p = 0; p < destinationDoc.layers.length; p++) { layersBeforePaste.push(destinationDoc.layers[p]); }
        /* deselect first so that only the pasted objects end up selected */
        try { destinationDoc.selection = null; } catch (eDeselect) { }
        app.executeMenuCommand("paste");
        workerRemovePastedItems(destinationDoc, layersBeforePaste);
        try { importLayer.remove(); } catch (e2) { /* ignore */ }
        try { app.redraw(); } catch (e3) { /* ignore */ }
        var importedNames = [];
        var k;
        for (k = 0; k < sourceStyleNames.length; k++) {
            var styleExists = false;
            try { destinationDoc.graphicStyles.getByName(sourceStyleNames[k]); styleExists = true; } catch (e4) { styleExists = false; }
            if (styleExists) { importedNames.push(sourceStyleNames[k]); }
        }
        return "OK:" + encodeURIComponent(importedNames.join("\n"));
    }
    WORKER_FUNCS.push(workerImportStyles);

    /* worker: レイヤーが空か（サブレイヤーも含めて）/ Whether a layer is empty, sublayers included */
    function workerLayerIsEmpty(layer) {
        try {
            if (layer.pageItems.length > 0) { return false; }
            var i;
            for (i = 0; i < layer.layers.length; i++) {
                if (!workerLayerIsEmpty(layer.layers[i])) { return false; }
            }
            return true;
        } catch (e) {
            return false;
        }
    }
    WORKER_FUNCS.push(workerLayerIsEmpty);

    /* worker: 貼り付けた直後の選択を削除し、貼り付けで増えた空のレイヤーも削除する
       （「ペースト時にレイヤーを保持」がオンだと、取り込み用のレイヤーではなく元の名前のレイヤーに入るため）
       Remove the objects selected right after pasting, and the empty layers the paste added
       (with Paste Remembers Layers on, they go to layers named as in the source, not to the import layer) */
    function workerRemovePastedItems(doc, layersBefore) {
        var pastedItems = null;
        try { pastedItems = doc.selection; } catch (e) { pastedItems = null; }
        var i;
        if (pastedItems && pastedItems.typename !== "TextRange") {
            for (i = pastedItems.length - 1; i >= 0; i--) {
                try { pastedItems[i].remove(); } catch (e1) { /* ignore */ }
            }
        }
        var j, k;
        for (j = doc.layers.length - 1; j >= 0; j--) {
            var candidateLayer = doc.layers[j];
            var existedBefore = false;
            for (k = 0; k < layersBefore.length; k++) {
                if (layersBefore[k] === candidateLayer) { existedBefore = true; break; }
            }
            if (!existedBefore && workerLayerIsEmpty(candidateLayer)) {
                try { candidateLayer.remove(); } catch (e2) { /* ignore */ }
            }
        }
    }
    WORKER_FUNCS.push(workerRemovePastedItems);

    /* worker: 直前の操作を取り消す（★ドキュメント確認を app.undo() より先に）
       Undo the last operation (doc check MUST come before app.undo()) */
    function workerUndoLast() {
        if (app.documents.length === 0) { return "NODOC"; }
        try { app.undo(); app.redraw(); } catch (e) { return "ERR:" + e; }
        return "OK";
    }
    WORKER_FUNCS.push(workerUndoLast);

    /* worker: 選択オブジェクトに指定グラフィックスタイルを適用
       undoFirst=true なら直前のプレビューを app.undo() で取り消してから再適用（★ドキュメント確認を先に）
       expectedDocKey が空でなく、一覧を読んだドキュメントと異なれば何もせず "STALE"
       戻り値: "OK" / "NODOC" / "STALE" / "NOSEL"（文字の編集中も）/ "NOSTYLE" / "FAILED:" + 適用できなかった数
       Apply the named graphic style to the current selection. When undoFirst is true, undo the previous
       preview first, then re-apply (doc check comes before app.undo()).
       When expectedDocKey is set and the active document is not the one the list was read from, change nothing and return "STALE".
       Returns OK/NODOC/STALE/NOSEL (also while editing text)/NOSTYLE, or "FAILED:" + the number of items that failed */
    function workerApplyStyleToSelection(styleName, undoFirst, expectedDocKey) {
        if (app.documents.length === 0) { return "NODOC"; }
        if (expectedDocKey && workerDocKey(app.activeDocument) !== expectedDocKey) { return "STALE"; }
        if (undoFirst) {
            try { app.undo(); app.redraw(); } catch (e) { /* ignore */ }
        }
        var doc = app.activeDocument;
        var currentSelection = doc.selection;
        if (!currentSelection || currentSelection.length === 0) { return "NOSEL"; }
        if (currentSelection.typename === "TextRange") { return "NOSEL"; }
        var graphicStyle = null;
        try { graphicStyle = doc.graphicStyles.getByName(styleName); } catch (e2) { graphicStyle = null; }
        if (!graphicStyle) { return "NOSTYLE"; }
        var failedCount = 0;
        var i;
        for (i = 0; i < currentSelection.length; i++) {
            try { graphicStyle.applyTo(currentSelection[i]); } catch (e3) { failedCount++; }
        }
        try { app.redraw(); } catch (e4) { /* ignore */ }
        if (failedCount > 0) { return "FAILED:" + failedCount; }
        return "OK";
    }
    WORKER_FUNCS.push(workerApplyStyleToSelection);

    // ---- エリア内文字変換 worker 群 / Area-type conversion workers ----

    /* worker: /name ブロック（1行・大文字hex）/ /name block (single line, uppercase hex) */
    function workerNameBlockAscii(text) {
        var nameHex = workerToActionHex(text).toUpperCase();
        return "/name [ " + (nameHex.length / 2) + " " + nameHex + " ]";
    }
    WORKER_FUNCS.push(workerNameBlockAscii);

    /* worker: アクションセット定義(.aia)文字列を組み立て / Build an action set (.aia) string */
    function workerBuildActionSetAIA(setName, internalName, localizedNameHex, paramKeyInt, actionDefs) {
        var aiaText = "/version 3" + workerNameBlockAscii(setName) + "/isOpen 1" + "/actionCount " + actionDefs.length;
        var i;
        for (i = 0; i < actionDefs.length; i++) {
            var actionDef = actionDefs[i];
            aiaText += "/action-" + (i + 1) + " {" +
                " " + workerNameBlockAscii(actionDef.name) +
                " /keyIndex 0" +
                " /colorIndex 0" +
                " /isOpen 1" +
                " /eventCount 1" +
                " /event-1 {" +
                " /useRulersIn1stQuadrant 0" +
                " /internalName (" + internalName + ")" +
                (localizedNameHex ? (" /localizedName [ " + localizedNameHex + " ]") : "") +
                " /isOpen 0" +
                " /isOn 1" +
                " /hasDialog 0" +
                " /parameterCount 1" +
                " /parameter-1 {" +
                " /key " + paramKeyInt +
                " /showInPalette 4294967295" +
                " /type (integer)" +
                " /value " + actionDef.value +
                " }" +
                " }" +
                "}";
        }
        return aiaText;
    }
    WORKER_FUNCS.push(workerBuildActionSetAIA);

    /* worker: フレーム整列アクション（AlignTop/Center/Bottom/Justify）を読み込む / Load frame-alignment actions */
    function workerLoadAreaTextActions() {
        var aiaText = workerBuildActionSetAIA(
            "ImportAndApplyGraphicStyle_AreaText",
            "adobe_frameAlignment",
            "39 e382a8e383aae382a2e58685e69687e5ad97e381aee38395e383ace383bce383a0e695b4e58897",
            1717660782,
            [
                { name: "AlignTop", value: 0 },
                { name: "AlignCenter", value: 1 },
                { name: "AlignBottom", value: 2 },
                { name: "AlignJustify", value: 3 }
            ]
        );
        workerLoadTemporaryActionSet(aiaText, "ImportAndApplyGraphicStyle_AreaText");
    }
    WORKER_FUNCS.push(workerLoadAreaTextActions);

    /* worker: フレーム整列アクションを破棄 / Unload frame-alignment actions */
    function workerUnloadAreaTextActions() {
        workerUnloadTemporaryActionSet("ImportAndApplyGraphicStyle_AreaText");
    }
    WORKER_FUNCS.push(workerUnloadAreaTextActions);

    /* worker: 縦方向の配置アクションを実行（0=上,1=中央,2=下,3=均等）/ Run vertical-placement action */
    function workerRunFrameAlignment(valueInt) {
        var actionNames = ["AlignTop", "AlignCenter", "AlignBottom", "AlignJustify"];
        if (valueInt !== 0 && valueInt !== 1 && valueInt !== 2 && valueInt !== 3) { return; }
        try { app.doScript(actionNames[valueInt], "ImportAndApplyGraphicStyle_AreaText", false); } catch (e) { /* ignore */ }
    }
    WORKER_FUNCS.push(workerRunFrameAlignment);

    /* worker: 指定フレームに縦方向の配置を適用 / Apply vertical placement to a frame */
    function workerApplyFrameAlignment(areaType, valueInt) {
        try {
            var doc = app.activeDocument;
            doc.selection = null;
            doc.selection = [areaType];
            app.redraw();
            workerRunFrameAlignment(valueInt);
        } catch (e) { /* ignore */ }
    }
    WORKER_FUNCS.push(workerApplyFrameAlignment);

    /* worker: TextFrame の見た目を temp_style として登録し、登録名を返す / Register the appearance as temp_style */
    function workerRegisterTempStyle(textFrame) {
        if (!textFrame) { return null; }
        var doc = app.activeDocument;
        if (!doc) { return null; }
        var graphicStyles = doc.graphicStyles;
        if (!graphicStyles) { return null; }
        try { graphicStyles.getByName("temp_style").remove(); } catch (e) { /* ignore */ }
        doc.selection = null;
        try { textFrame.selected = true; } catch (selErr) { return null; }
        var countBefore = graphicStyles.length;
        var aiaText = '/version 3 /name [ 39 496d706f7274416e644170706c79477261706869635374796c655f477261706869635374796c65 ] /isOpen 1 /actionCount 1 /action-1 { /name [ 17 4164644e6577576974686f75744e616d65 ] /keyIndex 0 /colorIndex 0 /isOpen 1 /eventCount 1 /event-1 { /useRulersIn1stQuadrant 0 /internalName (ai_plugin_styles) /localizedName [ 30 e382b0e383a9e38395e382a3e38383e382afe382b9e382bfe382a4e383ab ] /isOpen 1 /isOn 1 /hasDialog 1 /showDialog 0 /parameterCount 1 /parameter-1 { /key 1835363957 /showInPalette 4294967295 /type (enumerated) /name [ 36 e696b0e8a68fe382b0e383a9e38395e382a3e38383e382afe382b9e382bfe382a4e383ab ] /value 1 } } }';
        workerRunTemporaryAction(aiaText, "ImportAndApplyGraphicStyle_GraphicStyle", "AddNewWithoutName");
        if (graphicStyles.length <= countBefore) { return null; }
        graphicStyles[graphicStyles.length - 1].name = "temp_style";
        return "temp_style";
    }
    WORKER_FUNCS.push(workerRegisterTempStyle);

    /* worker: 名前でグラフィックスタイルを適用 / Apply a graphic style by name */
    function workerApplyStyleByName(styleName, targetItem) {
        if (!styleName || !targetItem) { return false; }
        try { app.activeDocument.graphicStyles.getByName(styleName).applyTo(targetItem); return true; } catch (e) { return false; }
    }
    WORKER_FUNCS.push(workerApplyStyleByName);

    /* worker: 名前でグラフィックスタイルを削除 / Remove a graphic style by name */
    function workerRemoveStyleByName(styleName) {
        if (!styleName) { return; }
        try { app.activeDocument.graphicStyles.getByName(styleName).remove(); } catch (e) { /* ignore */ }
    }
    WORKER_FUNCS.push(workerRemoveStyleByName);

    /* worker: 選択の可視バウンディングボックスの和 / Union of visibleBounds over a selection */
    function workerSelectionVisibleBounds(currentSelection) {
        if (!currentSelection || !currentSelection.length) { return null; }
        var left = null, top = null, right = null, bottom = null;
        var i;
        for (i = 0; i < currentSelection.length; i++) {
            var itemBounds;
            try { itemBounds = currentSelection[i].visibleBounds; } catch (e) { continue; }
            if (!itemBounds) { continue; }
            if (left === null || itemBounds[0] < left) { left = itemBounds[0]; }
            if (top === null || itemBounds[1] > top) { top = itemBounds[1]; }
            if (right === null || itemBounds[2] > right) { right = itemBounds[2]; }
            if (bottom === null || itemBounds[3] < bottom) { bottom = itemBounds[3]; }
        }
        if (left === null) { return null; }
        return [left, top, right, bottom];
    }
    WORKER_FUNCS.push(workerSelectionVisibleBounds);

    /* worker: 複製→アピアランス分割→アウトラインで正確な可視サイズを計測 / Measure accurate visible size */
    function workerMeasureAccurateBounds(sourceItem) {
        var doc = app.activeDocument;
        var savedSelection = doc.selection;
        var measured = null;
        var duplicatedItem = null;
        try {
            duplicatedItem = sourceItem.duplicate();
            doc.selection = null;
            duplicatedItem.selected = true;
            app.redraw();
            try { app.executeMenuCommand("expandStyle"); } catch (e) { /* ignore */ }
            try { app.executeMenuCommand("outline"); } catch (e5) { /* ignore */ }
            app.redraw();
            var resultSelection = doc.selection;
            var unionBounds = workerSelectionVisibleBounds(resultSelection);
            if (unionBounds) {
                measured = { left: unionBounds[0], top: unionBounds[1], right: unionBounds[2], bottom: unionBounds[3], width: unionBounds[2] - unionBounds[0], height: unionBounds[1] - unionBounds[3] };
            }
            var k;
            for (k = resultSelection.length - 1; k >= 0; k--) {
                try { resultSelection[k].remove(); } catch (e2) { /* ignore */ }
            }
        } catch (e0) {
            if (duplicatedItem) { try { duplicatedItem.remove(); } catch (e3) { /* ignore */ } }
        }
        try { doc.selection = savedSelection; } catch (e4) { /* ignore */ }
        return measured;
    }
    WORKER_FUNCS.push(workerMeasureAccurateBounds);

    /* worker: geometricBounds を {left, top, width, height} で返す / geometricBounds as an object */
    function workerGeometricBounds(sourceItem) {
        var itemBounds = sourceItem.geometricBounds;
        return { left: itemBounds[0], top: itemBounds[1], width: itemBounds[2] - itemBounds[0], height: itemBounds[1] - itemBounds[3] };
    }
    WORKER_FUNCS.push(workerGeometricBounds);

    /* worker: 軸並行・直線コーナーの長方形か判定 / Is this an axis-aligned straight-corner rectangle */
    function workerIsRectanglePath(pageItem) {
        if (!pageItem || pageItem.typename !== "PathItem" || !pageItem.closed) { return false; }
        var points;
        try { points = pageItem.pathPoints; } catch (e) { return false; }
        if (!points || points.length !== 4) { return false; }
        var i;
        for (i = 0; i < points.length; i++) {
            var anchor = points[i].anchor, left = points[i].leftDirection, right = points[i].rightDirection;
            if (Math.abs(anchor[0] - left[0]) >= 0.01 || Math.abs(anchor[1] - left[1]) >= 0.01) { return false; }
            if (Math.abs(anchor[0] - right[0]) >= 0.01 || Math.abs(anchor[1] - right[1]) >= 0.01) { return false; }
        }
        var distinctX = [], distinctY = [];
        var j, k;
        for (j = 0; j < points.length; j++) {
            var ax = points[j].anchor[0], ay = points[j].anchor[1];
            var foundX = false, foundY = false;
            for (k = 0; k < distinctX.length; k++) { if (Math.abs(distinctX[k] - ax) < 0.01) { foundX = true; } }
            if (!foundX) { distinctX.push(ax); }
            for (k = 0; k < distinctY.length; k++) { if (Math.abs(distinctY[k] - ay) < 0.01) { foundY = true; } }
            if (!foundY) { distinctY.push(ay); }
        }
        return distinctX.length === 2 && distinctY.length === 2;
    }
    WORKER_FUNCS.push(workerIsRectanglePath);

    /* worker: 元テキストの自動カーニングと文字組みを取得 / Capture auto-kerning and mojikumi */
    function workerReadKerningMojikumi(sourceText) {
        var textSnapshot = { kerningMethod: null, mojikumi: null };
        try { textSnapshot.kerningMethod = sourceText.textRange.characterAttributes.kerningMethod; } catch (e) { /* ignore */ }
        try {
            if (sourceText.paragraphs.length > 0) { textSnapshot.mojikumi = sourceText.paragraphs[0].paragraphAttributes.mojikumi; }
        } catch (e2) { /* ignore */ }
        return textSnapshot;
    }
    WORKER_FUNCS.push(workerReadKerningMojikumi);

    /* worker: 自動カーニングと文字組みをエリア内文字へ適用 / Apply auto-kerning and mojikumi */
    function workerApplyKerningMojikumi(areaType, textSnapshot) {
        if (textSnapshot.kerningMethod !== null) {
            try { areaType.textRange.characterAttributes.kerningMethod = textSnapshot.kerningMethod; } catch (e) { /* ignore */ }
        }
        if (textSnapshot.mojikumi !== null && textSnapshot.mojikumi !== undefined) {
            var areaParagraphs = areaType.paragraphs;
            var i;
            for (i = 0; i < areaParagraphs.length; i++) {
                try { areaParagraphs[i].paragraphAttributes.mojikumi = textSnapshot.mojikumi; } catch (e2) { /* ignore */ }
            }
        }
    }
    WORKER_FUNCS.push(workerApplyKerningMojikumi);

    /* worker: 図形パスをエリア内文字にして内容・書式・スタイルを移す（スタイルを適用できなければ消して例外）/ Turn a path into area type carrying text (removes it and throws when the style cannot be applied) */
    function workerFillAreaType(doc, framePath, sourceText, graphicStyleName) {
        var sourceFont = null, sourceSize = 0;
        try {
            var sourceAttributes = sourceText.textRange.characterAttributes;
            sourceFont = sourceAttributes.textFont;
            sourceSize = sourceAttributes.size;
        } catch (e) { /* ignore */ }
        var textSnapshot = workerReadKerningMojikumi(sourceText);
        var areaType = doc.textFrames.areaText(framePath);
        areaType.contents = sourceText.contents;
        try {
            if (sourceFont) { areaType.textRange.characterAttributes.textFont = sourceFont; }
            if (sourceSize > 0) { areaType.textRange.characterAttributes.size = sourceSize; }
        } catch (e2) { /* ignore */ }
        workerApplyKerningMojikumi(areaType, textSnapshot);
        if (graphicStyleName && !workerApplyStyleByName(graphicStyleName, areaType)) {
            /* style failed: let the caller remove the new frame and keep the original text */
            areaType.remove();
            throw new Error("style");
        }
        return areaType;
    }
    WORKER_FUNCS.push(workerFillAreaType);

    /* worker: エリア内文字を水平・垂直とも中央に / Center area-type contents */
    function workerCenterAreaType(areaType) {
        try { areaType.textRange.paragraphAttributes.justification = Justification.CENTER; } catch (e) { /* ignore */ }
        workerApplyFrameAlignment(areaType, 1);
    }
    WORKER_FUNCS.push(workerCenterAreaType);

    /* worker: 塗り2枚＋長方形シェイプ効果でボタン状の背景に / Add two fills + rectangle shape effect */
    function workerApplyButtonShape(areaType) {
        try {
            app.activeDocument.selection = null;
            areaType.selected = true;
            app.redraw();
            app.executeMenuCommand("Adobe New Fill Shortcut");
            app.executeMenuCommand("Adobe New Fill Shortcut");
            areaType.applyEffect('<LiveEffect name="Adobe Shape Effects" isPre="1"><Dict data="U DisplayString Rectangle I Shape 0 R RelWidth 0 R RelHeight 0 R AbsWidth 0 R AbsHeight 0 R Absolute 0 R CornerRadius 9 "/></LiveEffect>');
        } catch (e) { /* ignore */ }
    }
    WORKER_FUNCS.push(workerApplyButtonShape);

    /* worker: パス上文字を字形を保ったままポイント文字へ分離 / Detach path text into point text */
    function workerDetachPathText(doc, pathTextFrames) {
        function ignoreErrors(attemptAction) { try { return attemptAction(); } catch (e) { return undefined; } }
        var createdTexts = [];
        if (!doc || !pathTextFrames || !pathTextFrames.length) { return createdTexts; }
        ignoreErrors(function () { doc.selection = null; });
        var j;
        for (j = pathTextFrames.length - 1; j >= 0; j--) {
            var pathText = pathTextFrames[j];
            if (!pathText || pathText.typename !== "TextFrame" || pathText.kind !== TextType.PATHTEXT) { continue; }
            var originalPath = null;
            ignoreErrors(function () { originalPath = pathText.textPath; });
            if (!originalPath) { continue; }
            var attributeSnapshots = [];
            var i;
            for (i = 0; i < pathText.characters.length; i++) {
                var sourceAttributes = pathText.characters[i].characterAttributes;
                attributeSnapshots.push({ font: sourceAttributes.textFont, size: sourceAttributes.size, fillColor: sourceAttributes.fillColor, strokeColor: sourceAttributes.strokeColor, strokeWeight: sourceAttributes.strokeWeight, autoLeading: sourceAttributes.autoLeading, leading: sourceAttributes.leading });
            }
            var textContents = "";
            ignoreErrors(function () { textContents = pathText.contents; });
            var justification = null;
            ignoreErrors(function () {
                if (pathText.paragraphs && pathText.paragraphs.length > 0) { justification = pathText.paragraphs[0].paragraphAttributes.justification; }
            });
            var pointText = doc.textFrames.add();
            var anchorPoint = null;
            ignoreErrors(function () {
                if (originalPath.pathPoints && originalPath.pathPoints.length > 0) { anchorPoint = originalPath.pathPoints[0].anchor; }
            });
            if (anchorPoint) { pointText.position = [anchorPoint[0], anchorPoint[1]]; }
            pointText.contents = textContents;
            if (justification !== null && pointText.paragraphs && pointText.paragraphs.length > 0) {
                ignoreErrors(function () { pointText.paragraphs[0].paragraphAttributes.justification = justification; });
            }
            ignoreErrors(function () {
                var noColor = new NoColor();
                pointText.textRange.characterAttributes.strokeColor = noColor;
                pointText.textRange.characterAttributes.strokeWeight = 0;
            });
            var restoreCount = Math.min(pointText.characters.length, attributeSnapshots.length);
            var k;
            for (k = 0; k < restoreCount; k++) {
                var targetAttr = pointText.characters[k].characterAttributes;
                var savedAttr = attributeSnapshots[k];
                ignoreErrors(function () { targetAttr.textFont = savedAttr.font; });
                ignoreErrors(function () { targetAttr.size = savedAttr.size; });
                ignoreErrors(function () { targetAttr.fillColor = savedAttr.fillColor; });
                ignoreErrors(function () {
                    var savedStroke = savedAttr.strokeColor;
                    targetAttr.strokeColor = savedStroke;
                    targetAttr.strokeWeight = (savedStroke && savedStroke.typename === "NoColor") ? 0 : savedAttr.strokeWeight;
                });
                ignoreErrors(function () { targetAttr.baselineShift = 0; });
                ignoreErrors(function () { targetAttr.horizontalScale = 100; });
                ignoreErrors(function () { targetAttr.verticalScale = 100; });
                ignoreErrors(function () { targetAttr.autoLeading = savedAttr.autoLeading; });
                if (!savedAttr.autoLeading) { ignoreErrors(function () { targetAttr.leading = savedAttr.leading; }); }
            }
            ignoreErrors(function () { pathText.remove(); });
            ignoreErrors(function () { pointText.selected = true; });
            createdTexts.push(pointText);
        }
        return createdTexts;
    }
    WORKER_FUNCS.push(workerDetachPathText);

    /* worker: 選択内のパス上文字をポイント文字へ置き換えた選択配列を返す / Replace path text with point text */
    function workerPreprocessPathText(doc, currentSelection) {
        if (!doc || !currentSelection || !currentSelection.length) { return currentSelection; }
        var pathTexts = [];
        var i;
        for (i = 0; i < currentSelection.length; i++) {
            var selectedItem = currentSelection[i];
            try {
                if (selectedItem && selectedItem.typename === "TextFrame" && selectedItem.kind === TextType.PATHTEXT) { pathTexts.push(selectedItem); }
            } catch (e0) { /* ignore */ }
        }
        if (!pathTexts.length) { return currentSelection; }
        var pointTexts = workerDetachPathText(doc, pathTexts);
        if (!pointTexts.length) { return currentSelection; }
        var replaced = [];
        var j;
        for (j = 0; j < currentSelection.length; j++) {
            var keepItem = currentSelection[j];
            try {
                if (keepItem && keepItem.typename === "TextFrame" && keepItem.kind === TextType.PATHTEXT) { /* skip old */ }
                else if (keepItem) { replaced.push(keepItem); }
            } catch (e1) { /* ignore */ }
        }
        var k;
        for (k = 0; k < pointTexts.length; k++) { replaced.push(pointTexts[k]); }
        try { doc.selection = replaced; } catch (e) { /* ignore */ }
        try { app.redraw(); } catch (e2) { /* ignore */ }
        return replaced;
    }
    WORKER_FUNCS.push(workerPreprocessPathText);

    /* worker: 適用スタイルを決定（外部スタイル or 元テキストの一時スタイル）/ Resolve the style to apply */
    function workerResolveStyle(externalStyleName, sourceText) {
        if (externalStyleName) { return { name: externalStyleName, isTemp: false }; }
        return { name: workerRegisterTempStyle(sourceText), isTemp: true };
    }
    WORKER_FUNCS.push(workerResolveStyle);

    /* worker: 作りかけのエリア内文字（無ければフレームのパス）を消す / Remove a half-made area type, or its frame path */
    function workerRemoveUnfinished(areaType, framePath) {
        if (areaType) {
            try { areaType.remove(); return; } catch (e) { /* ignore */ }
        }
        if (framePath) {
            try { framePath.remove(); } catch (e2) { /* ignore */ }
        }
    }
    WORKER_FUNCS.push(workerRemoveUnfinished);

    /* worker: テキスト＋図形 → 図形を複製してエリア内文字に（作れなかった数を createdFrames.failedCount に）
       Text + shape -> duplicate the shape into area type (the number that failed goes in createdFrames.failedCount) */
    function workerConvertTextIntoShape(doc, selectedItems, externalStyleName) {
        var createdFrames = [];
        createdFrames.failedCount = 0;
        var sourceText = null, sourceShape = null;
        var i;
        for (i = 0; i < selectedItems.length; i++) {
            var selectedItem = selectedItems[i];
            if (!sourceText && selectedItem.typename === "TextFrame") { sourceText = selectedItem; }
            else if (!sourceShape && workerIsRectanglePath(selectedItem)) { sourceShape = selectedItem; }
        }
        if (!sourceText || !sourceShape) { return createdFrames; }
        var styleInfo = workerResolveStyle(externalStyleName, sourceText);
        var framePath = null, areaType = null, isFinished = false;
        try {
            framePath = sourceShape.duplicate();
            framePath.filled = false;
            framePath.stroked = false;
            areaType = workerFillAreaType(doc, framePath, sourceText, styleInfo.name);
            workerCenterAreaType(areaType);
            if (styleInfo.isTemp) { workerApplyButtonShape(areaType); }
            isFinished = true;
            createdFrames.push(areaType);
            sourceText.remove();
            sourceShape.remove();
        } catch (e) {
            /* count the failure; remove what was half made (the original is kept) */
            createdFrames.failedCount++;
            if (!isFinished) { workerRemoveUnfinished(areaType, framePath); }
        } finally {
            if (styleInfo.isTemp) { workerRemoveStyleByName(styleInfo.name); }
        }
        return createdFrames;
    }
    WORKER_FUNCS.push(workerConvertTextIntoShape);

    /* worker: ポイント文字のみ → 計測した実寸でフレームを作り中央配置（作れなかった数を createdFrames.failedCount に）
       Point text -> frame at measured size, centered (the number that failed goes in createdFrames.failedCount) */
    function workerConvertPointText(doc, selectedItems, adjust, widthRatio, heightRatio, externalStyleName) {
        var createdFrames = [];
        createdFrames.failedCount = 0;
        var appliedWidthRatio = adjust ? widthRatio : 1;
        var appliedHeightRatio = adjust ? heightRatio : 1;
        var i;
        for (i = selectedItems.length - 1; i >= 0; i--) {
            var sourceText = selectedItems[i];
            if (!(sourceText.typename === "TextFrame" && sourceText.kind === TextType.POINTTEXT)) { continue; }
            var styleInfo = workerResolveStyle(externalStyleName, sourceText);
            var framePath = null, areaType = null, isFinished = false;
            try {
                var measuredBounds = workerMeasureAccurateBounds(sourceText);
                if (!measuredBounds) { measuredBounds = workerGeometricBounds(sourceText); }
                var frameWidth = measuredBounds.width * appliedWidthRatio;
                var frameHeight = measuredBounds.height * appliedHeightRatio;
                var centerX = measuredBounds.left + measuredBounds.width / 2;
                var centerY = measuredBounds.top - measuredBounds.height / 2;
                var frameLeft = centerX - frameWidth / 2;
                var frameTop = centerY + frameHeight / 2;
                framePath = doc.pathItems.rectangle(frameTop, frameLeft, frameWidth, frameHeight);
                framePath.filled = false;
                framePath.stroked = false;
                areaType = workerFillAreaType(doc, framePath, sourceText, styleInfo.name);
                workerCenterAreaType(areaType);
                if (adjust) {
                    if (styleInfo.isTemp) { workerApplyButtonShape(areaType); }
                }
                isFinished = true;
                createdFrames.push(areaType);
                sourceText.remove();
            } catch (e) {
                /* count the failure; remove the empty frame or half-made area type (the original is kept) */
                createdFrames.failedCount++;
                if (!isFinished) { workerRemoveUnfinished(areaType, framePath); }
            } finally {
                if (styleInfo.isTemp) { workerRemoveStyleByName(styleInfo.name); }
            }
        }
        return createdFrames;
    }
    WORKER_FUNCS.push(workerConvertPointText);

    /* worker: 選択をエリア内文字へ変換（エントリ）
       expectedDocKey が空でなく、一覧を読んだドキュメントと異なれば何もせず "STALE"。選択の判定はパス上文字の分離より先に行う
       戻り値: "OK" / "NODOC" / "STALE" / "NOSEL"（文字の編集中も）/ "NOTEXT" / "RECTONLY" / "NOSTYLE" / "FAILED:" + 変換できなかった数 / "ERR:..."
       Convert the selection to area type (entry). Returns markers; "FAILED:" + count when some items could not be converted.
       "STALE" (nothing changed) when expectedDocKey is set and does not match. The selection is checked before path text is detached. */
    function workerConvertSelection(adjust, widthRatio, heightRatio, externalStyleName, undoFirst, expectedDocKey) {
        if (app.documents.length === 0) { return "NODOC"; }
        if (expectedDocKey && workerDocKey(app.activeDocument) !== expectedDocKey) { return "STALE"; }
        if (undoFirst) {
            try { app.undo(); app.redraw(); } catch (eU) { /* ignore */ }
        }
        var doc = app.activeDocument;
        var currentSelection = doc.selection;
        if (!currentSelection || currentSelection.length === 0) { return "NOSEL"; }
        if (currentSelection.typename === "TextRange") { return "NOSEL"; }
        if (externalStyleName) {
            try { doc.graphicStyles.getByName(externalStyleName); } catch (eStyle) { return "NOSTYLE"; }
        }
        /* check the selection before detaching path text, so a refused selection is left untouched */
        var hasSourceText = false, hasFrameShape = false, hasNonRectShape = false;
        var i;
        for (i = 0; i < currentSelection.length; i++) {
            var selectedItem = currentSelection[i];
            if (selectedItem.typename === "TextFrame" && (selectedItem.kind === TextType.POINTTEXT || selectedItem.kind === TextType.PATHTEXT)) { hasSourceText = true; }
            if (workerIsRectanglePath(selectedItem)) { hasFrameShape = true; }
            else if (selectedItem.typename === "PathItem" && selectedItem.closed) { hasNonRectShape = true; }
        }
        if (!hasSourceText) { return "NOTEXT"; }
        if (hasNonRectShape && !hasFrameShape) { return "RECTONLY"; }
        workerLoadAreaTextActions();
        var resultMarker = "OK";
        try {
            workerPreprocessPathText(doc, currentSelection);
            var updatedSelection = doc.selection;
            if (!updatedSelection || updatedSelection.length === 0) { return "NOSEL"; }
            var createdFrames = hasFrameShape
                ? workerConvertTextIntoShape(doc, updatedSelection, externalStyleName)
                : workerConvertPointText(doc, updatedSelection, adjust, widthRatio, heightRatio, externalStyleName);
            if (createdFrames.length > 0) {
                try { doc.selection = createdFrames; app.redraw(); } catch (e) { /* ignore */ }
            }
            if (createdFrames.failedCount > 0) { resultMarker = "FAILED:" + createdFrames.failedCount; }
        } catch (eMain) {
            resultMarker = "ERR:" + eMain;
        } finally {
            workerUnloadAreaTextActions();
        }
        return resultMarker;
    }
    WORKER_FUNCS.push(workerConvertSelection);

    // =========================================
    // 設定ファイルとファイル選択 / Prefs & file picking
    // =========================================

    /**
     * パスから表示用ファイル名を取得する
     * @param {string} filePath - ファイルのパス
     * @returns {string} 表示用のファイル名（デコードできなければパスのまま）
     */
    function getDisplayFileName(filePath) {
        /* 不正なエスケープは decodeURI が例外を投げる / decodeURI throws on malformed escapes */
        try { return decodeURI(new File(filePath).name); } catch (e) { return filePath; }
    }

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

    /* 参照した AI ファイルとスタイル名の保存先（Folder.userData/illustrator-scripts/TextWithShapeToAreaTypeStyles.json）。
       旧ファイルは新しい保存が無いときだけ読み継ぐ（styleNames はタブ区切りの文字列を配列に直す）
       Store for the picked AI file and its style names; the old file is read only until the first save
       (its tab-separated styleNames become an array) */
    var styleStateStore = createSettingsStore(STYLE_STORE_NAME, "persistent", {
        legacy: function () {
            var legacyValues = readSettingsLegacyFile(Folder.userData + "/" + LEGACY_PREFS_FILE_NAME);
            if (legacyValues && typeof legacyValues.styleNames === "string") {
                legacyValues.styleNames = legacyValues.styleNames ? legacyValues.styleNames.split("\t") : [];
            }
            return legacyValues;
        }
    });
    var DEFAULT_STYLE_STATE = { styleFilePath: "", styleNames: [] }; /* 既定値 / defaults */

    /**
     * 記憶しているスタイルファイルのパスとスタイル名を読み込む
     * @returns {{filePath: string, styleNames: string[]}} 記憶していた内容（無ければ空）
     */
    function loadSavedStyleState() {
        var storedState = styleStateStore.load(DEFAULT_STYLE_STATE);
        var styleNames = [];
        /* 文字列以外の要素は捨てる / drop non-string items */
        for (var i = 0; i < storedState.styleNames.length; i++) {
            if (typeof storedState.styleNames[i] === "string") styleNames.push(storedState.styleNames[i]);
        }
        return { filePath: storedState.styleFilePath, styleNames: styleNames };
    }

    /**
     * スタイルファイルのパスとスタイル名を記憶する
     * @param {string} filePath - スタイルファイルのパス
     * @param {string[]} styleNames - 取り込んだスタイル名
     * @returns {void}
     */
    function saveStyleState(filePath, styleNames) {
        styleStateStore.save({ styleFilePath: filePath, styleNames: styleNames });
    }

    /**
     * スタイル用 AI ファイルを選ばせる
     * @returns {string} 選んだファイルのパス（キャンセルで空文字）
     */
    function pickStyleFile() {
        var pickedFile = File.openDialog(getLabel("dialog.pickFile"), function (candidate) {
            return (candidate instanceof Folder) || /\.ai$/i.test(candidate.name);
        });
        return pickedFile ? pickedFile.fsName : "";
    }

    // =========================================
    // パレット / Palette
    // =========================================

    /**
     * ［エリア内文字オプション］パネルを組み立てる（マスターのチェックでほかの項目を有効化）
     * @param {Window} paletteWindow - 追加先のパレット
     * @returns {object} パネル内のコントロール（convertCheckbox / adjustOnRadio / widthInput / heightInput / convertButton）
     */
    function addAreaTypeOptionPanel(paletteWindow) {
        var areaTypeOptionPanel = paletteWindow.add("panel", undefined, getLabel("panel.areaTypeOption"));
        setupPanel(areaTypeOptionPanel, 6);

        /* マスターチェック：オンのときだけ他パーツを有効化 / Master checkbox: enables the other parts only when checked */
        var convertCheckbox = areaTypeOptionPanel.add("checkbox", undefined, getLabel("checkbox.convertToAreaType"));
        convertCheckbox.helpTip = getLabel("tooltip.convertToAreaType");
        convertCheckbox.value = false; /* 既定はオフ / Default: off */

        /* サイズ：調整する / 調整しない / Size: adjust / don't adjust */
        var adjustModeGroup = areaTypeOptionPanel.add("group");
        var sizeLabel = adjustModeGroup.add("statictext", undefined, labelText("fieldLabel.size"));
        sizeLabel.preferredSize.width = SIZE_LABEL_WIDTH;
        var adjustOnRadio = adjustModeGroup.add("radiobutton", undefined, getLabel("radio.doAdjust"));
        adjustOnRadio.helpTip = getLabel("tooltip.doAdjust");
        var adjustOffRadio = adjustModeGroup.add("radiobutton", undefined, getLabel("radio.dontAdjust"));
        adjustOffRadio.helpTip = getLabel("tooltip.dontAdjust");
        adjustOffRadio.value = true; /* 既定は「しない」/ Default: off */

        /* 幅・高さの倍率（1行に横並び、百分率 % で入力）/ Width and height ratios (one row, entered as %) */
        var ratioRow = areaTypeOptionPanel.add("group");
        var widthInput = addRatioField(ratioRow, "widthRatio", BUTTON_WIDTH_RATIO);
        var heightInput = addRatioField(ratioRow, "heightRatio", BUTTON_HEIGHT_RATIO);

        /* 変換ボタン（このパネル内・主アクション）。パネル幅いっぱいに広げず右寄せ・自然幅に
           onClick は各パネル構築後に割り当て
           Convert button (primary action, inside this panel); right-aligned at its natural width (not full width)
           onClick is assigned after all panels are built */
        var convertButton = areaTypeOptionPanel.add("button", undefined, getLabel("button.runConvert"), { name: "ok" });
        convertButton.helpTip = getLabel("tooltip.runConvert");
        convertButton.alignment = ["right", "center"]; /* 親の fill を上書きして広げない / Override the panel's fill so it doesn't stretch */

        /**
         * マスターのチェックと「する／しない」に合わせて各項目の有効・無効を切り替える
         * @returns {void}
         */
        function updateAreaTypeOptionEnabled() {
            var convertOn = convertCheckbox.value;
            /* マスターがオフなら する/しない ラジオごとディム / Dim the on/off radios when the master is off */
            adjustOnRadio.enabled = convertOn;
            adjustOffRadio.enabled = convertOn;
            /* 幅・高さはマスターオン かつ「する」のときのみ / Width/height only when the master is on and "On" is chosen */
            var ratioEnabled = convertOn && adjustOnRadio.value;
            widthInput.enabled = ratioEnabled;
            heightInput.enabled = ratioEnabled;
            /* ∧∨も入力欄と一緒に無効にし、自作描画をディム表示に合わせて描き直す / dim the steppers with the fields and redraw them */
            widthInput.stepperGroup.enabled = ratioEnabled;
            heightInput.stepperGroup.enabled = ratioEnabled;
            redrawSteppersIn(ratioRow);
        }
        convertCheckbox.onClick = updateAreaTypeOptionEnabled;
        adjustOnRadio.onClick = updateAreaTypeOptionEnabled;
        adjustOffRadio.onClick = updateAreaTypeOptionEnabled;
        updateAreaTypeOptionEnabled();

        return {
            convertCheckbox: convertCheckbox,
            adjustOnRadio: adjustOnRadio,
            widthInput: widthInput,
            heightInput: heightInput,
            convertButton: convertButton
        };
    }

    /**
     * 倍率の入力欄（ラベル＋∧∨＋入力欄＋%）を追加する
     * @param {Group} ratioRow - 追加先の行
     * @param {string} labelKey - LABELS.fieldLabel と LABELS.tooltip のキー
     * @param {number} defaultRatio - 初期値の倍率（1 = 100%）
     * @returns {EditText} 追加した入力欄
     */
    function addRatioField(ratioRow, labelKey, defaultRatio) {
        ratioRow.add("statictext", undefined, labelText("fieldLabel." + labelKey));
        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var stepperInputGroup = ratioRow.add("group");
        stepperInputGroup.orientation = "row";
        stepperInputGroup.alignChildren = ["left", "center"];
        stepperInputGroup.spacing = 0;
        stepperInputGroup.margins = 0;
        var ratioInput;
        /* 1%以上（0以下は readRatio() で既定の倍率に戻るため） / at least 1% (0 or less falls back to the default ratio) */
        var stepperGroup = addStepper(stepperInputGroup, function () { return ratioInput; }, { min: 1 });
        ratioInput = stepperInputGroup.add("edittext", undefined, String(Math.round(defaultRatio * 100)));
        bindSteppedArrowKeys(ratioInput, stepperGroup);
        ratioInput.stepperGroup = stepperGroup; /* 有効／無効の切り替えで参照 / used when toggling enabled */
        ratioInput.characters = 4;
        ratioInput.preferredSize.width = RATIO_INPUT_WIDTH;
        ratioInput.helpTip = getLabel("tooltip." + labelKey);
        ratioRow.add("statictext", undefined, "%");
        return ratioInput;
    }

    /**
     * ［グラフィックスタイル］パネルを組み立てる
     * @param {Window} paletteWindow - 追加先のパレット
     * @returns {object} パネル内のコントロール（usedOnlyCheckbox / styleListbox / btnClearStyle / btnOpenStylePanel）
     */
    function addStylePanel(paletteWindow) {
        var stylePanel = paletteWindow.add("panel", undefined, getLabel("panel.graphicStyle"));
        setupPanel(stylePanel, 6);

        /* 使用中のみ表示するフィルタ / Filter to show only styles used in the document */
        var usedOnlyCheckbox = stylePanel.add("checkbox", undefined, getLabel("checkbox.usedOnly"));
        usedOnlyCheckbox.value = false;

        /* スタイル選択リスト（先頭が「元の見た目」、以降が現在のドキュメントのグラフィックスタイル）
           Style list (first row = original appearance, then the document's graphic styles) */
        var styleListbox = stylePanel.add("listbox", undefined, [], { multiselect: false });
        styleListbox.preferredSize.height = STYLE_LIST_HEIGHT;
        styleListbox.helpTip = getLabel("tooltip.styleList");

        /* 最下部のボタン行（左＝未使用のスタイルを削除、右＝グラフィックスタイルパネルへ）
           Bottom button row (left = delete unused styles, right = jump to the Graphic Styles panel) */
        var buttonRow = addButtonRow(stylePanel);
        var btnClearStyle = buttonRow.leftGroup.add("button", undefined, getLabel("button.clearStyle"));
        btnClearStyle.helpTip = getLabel("tooltip.clearStyle");
        var btnOpenStylePanel = buttonRow.rightGroup.add("button", undefined, getLabel("button.openStylePanel"));
        btnOpenStylePanel.helpTip = getLabel("tooltip.openStylePanel");
        alignRightOnlyButtonRow(buttonRow);

        return {
            usedOnlyCheckbox: usedOnlyCheckbox,
            styleListbox: styleListbox,
            btnClearStyle: btnClearStyle,
            btnOpenStylePanel: btnOpenStylePanel
        };
    }

    /**
     * ［スタイルの読み込み］パネルを組み立てる（ファイル名を上、ボタンを下に表示）
     * @param {Window} paletteWindow - 追加先のパレット
     * @returns {object} パネル内のコントロール（fileNameText / loadButton / reloadButton）
     */
    function addLoadPanel(paletteWindow) {
        var loadPanel = paletteWindow.add("panel", undefined, getLabel("panel.loadStyles"));
        setupPanel(loadPanel, 6);
        var fileNameText = loadPanel.add("statictext", undefined, "", { truncate: "middle" });
        fileNameText.preferredSize.width = FILE_NAME_WIDTH;
        /* 読み込み / 再読み込みボタンを左寄せで横並び / Load & Reload buttons in a left-aligned row */
        var loadButtonRow = loadPanel.add("group");
        loadButtonRow.alignment = "left";
        loadButtonRow.margins = LOAD_BUTTON_ROW_MARGINS;
        var loadButton = loadButtonRow.add("button", undefined, getLabel("button.load"));
        loadButton.helpTip = getLabel("tooltip.load"); /* 使い方はツールチップで案内 / Usage hint shown as a tooltip */
        var reloadButton = loadButtonRow.add("button", undefined, getLabel("button.reload"));
        reloadButton.helpTip = getLabel("tooltip.reload"); /* 記憶したファイルから再取り込み / Re-import from the remembered file */

        return { fileNameText: fileNameText, loadButton: loadButton, reloadButton: reloadButton };
    }

    /**
     * 百分率の入力を倍率に換算する（不正な値は既定の倍率）
     * @param {EditText} ratioInput - 倍率の入力欄（%）
     * @param {number} defaultRatio - 既定の倍率
     * @returns {number} 倍率
     */
    function readRatio(ratioInput, defaultRatio) {
        var percentValue = parseFloat(ratioInput.text);
        return (isNaN(percentValue) || percentValue <= 0) ? defaultRatio : percentValue / 100;
    }

    /**
     * 常駐パレットを構築して表示する。「変換」ボタンで選択をエリア内文字化（DOM 処理はメインエンジンへ委譲）
     * 「読み込み」ボタンで別の AI ファイルを選ぶと、その場でリストを組み直す
     * @param {{filePath: string, styleNames: string[]}} savedStyleState - 記憶していたスタイルファイルとスタイル名
     * @returns {void}
     */
    function showPalette(savedStyleState) {
        /* すでにパレットが開いていれば前面に出して終了 / If the palette already exists, bring it forward and return */
        /* 閉じたパレットの参照は読めないことがある / A closed palette's reference may be unreadable */
        try {
            if ($.global.__importAndApplyGraphicStylePalette && $.global.__importAndApplyGraphicStylePalette.visible) {
                $.global.__importAndApplyGraphicStylePalette.show();
                return;
            }
        } catch (eExisting) { /* ignore */ }

        var styleState = {
            filePath: (savedStyleState && savedStyleState.filePath) || "",
            styleNames: (savedStyleState && savedStyleState.styleNames) || []
        };

        var paletteWindow = new Window("palette", getLabel("dialog.title"), undefined, { resizeable: false });
        $.global.__importAndApplyGraphicStylePalette = paletteWindow;
        setupWindow(paletteWindow);

        var optionControls = addAreaTypeOptionPanel(paletteWindow);
        var styleControls = addStylePanel(paletteWindow);
        var loadControls = addLoadPanel(paletteWindow);
        var styleListbox = styleControls.styleListbox;

        var styleListValues = []; /* 各行に対応する値（null=元の見た目、以降はスタイル名）/ Value per row (null = original, else style name) */

        /* リビルド中は onChange の即時適用を抑止 / Suppress live-apply during a rebuild */
        var isRebuildingStyleList = false;

        /* 一覧を読んだドキュメントの識別子。スタイルを使う処理に添え、切り替わっていたら worker が "STALE" を返す
           Key of the document the list was read from; sent with style actions so the worker returns "STALE" after a switch */
        var listedDocKey = "";

        /**
         * 選択中のファイル名表示と再読み込みボタンの有効状態を更新する
         * @returns {void}
         */
        function refreshFileLabel() {
            loadControls.fileNameText.text = styleState.filePath ? getDisplayFileName(styleState.filePath) : getLabel("status.noFileSelected");
            loadControls.reloadButton.enabled = !!styleState.filePath; /* 記憶したファイルが無ければ再読み込み不可 / Disable Reload without a remembered file */
        }

        /**
         * 現在のグラフィックスタイルでリストを組み直す（一覧取得はメインエンジンへ委譲）。
         * 「使用中のみ」は未使用のスタイルを削除して取り消すため時間がかかりうるので、非同期で送り、結果が届いてから組む
         * @returns {void}
         */
        function rebuildStyleList() {
            /* 「使用中のみ」ON のときだけ未使用を除外（判定は worker 内で実施）
               Skip unused only when the filter is on (classification happens inside the worker) */
            var isUsedOnly = styleControls.usedOnlyCheckbox.value;
            var callExpr = "workerGetStyleNames(" + (isUsedOnly ? "true" : "false") + ")";
            if (isUsedOnly) delegateAsync(callExpr, fillStyleList);
            else fillStyleList(delegate(callExpr));
        }

        /**
         * workerGetStyleNames の戻り値でリストを組む（処理中なら知らせてリストはそのまま、ドキュメントが無ければ「元の見た目」だけ）
         * @param {string} resultText - workerGetStyleNames の戻り値
         * @returns {void}
         */
        function fillStyleList(resultText) {
            var listResultText = (resultText == null) ? "" : String(resultText);
            if (listResultText === MARKER_ERR + ":busy") {
                alertIfWorkerFailed(listResultText);
                return;
            }
            /* "NOTRESTORED:<数>:<一覧>" は一覧を読んだうえで、戻らなかった数を知らせる
               "NOTRESTORED:<count>:<list>": read the list, then report the count that was not restored */
            var notRestoredCount = 0;
            var notRestoredMatch = /^NOTRESTORED:(\d+):/.exec(listResultText);
            if (notRestoredMatch) {
                notRestoredCount = parseInt(notRestoredMatch[1], 10);
                listResultText = MARKER_OK + ":" + listResultText.substring(notRestoredMatch[0].length);
            }
            var parsedNames = parseMarkerList(listResultText);

            styleListbox.removeAll();
            styleListValues = [];
            /* 先頭に「元の見た目」/ First row = original appearance */
            styleListbox.add("item", getLabel("listItem.styleOriginal"));
            styleListValues.push(null);
            if (parsedNames.ok) {
                /* 1行目はドキュメントの識別子 / The first line is the document key */
                listedDocKey = parsedNames.items.length ? parsedNames.items[0] : "";
                for (var j = 1; j < parsedNames.items.length; j++) {
                    styleListbox.add("item", parsedNames.items[j]);
                    styleListValues.push(parsedNames.items[j]);
                }
            } else {
                listedDocKey = "";
                /* ドキュメントが無いときは「元の見た目」だけにして黙る / With no document, show only the original row silently */
                if (parsedNames.marker !== MARKER_NODOC) alertIfWorkerFailed(parsedNames.text);
            }
            isRebuildingStyleList = true;
            styleListbox.selection = 0; /* 既定は「元の見た目」/ Default: original appearance */
            isRebuildingStyleList = false;
            if (notRestoredCount > 0) alert(getLabel("alert.stylesNotRestored", { count: notRestoredCount }));
        }

        /**
         * スタイルを使う処理の結果を知らせる。"STALE"（一覧を読んだあとにドキュメントが切り替わった）なら一覧を組み直して知らせる
         * @param {string} resultText - worker の戻り値
         * @param {string} [styleName] - 適用しようとしたスタイル名
         * @returns {boolean} 成功なら true
         */
        function reportStyleActionResult(resultText, styleName) {
            if (resultText === "STALE") {
                rebuildStyleList();
                alert(getLabel("alert.staleList"));
                return false;
            }
            return alertIfWorkerFailed(resultText, styleName);
        }

        /**
         * AI ファイルからスタイルを取り込み（メインエンジンへ委譲）、記憶してリストを組み直す
         * @param {string} filePath - スタイルの AI ファイルのパス
         * @returns {void}
         */
        function importAndRemember(filePath) {
            /* 別のファイルを開いてコピー・ペーストするため時間がかかりうる。非同期で送り、結果が届いてから続ける
               Opening another file and copy-pasting can take a while: send asynchronously and continue when the result arrives */
            delegateAsync("workerImportStyles(" + jsStringLiteral(filePath) + ")", function (resultText) {
                var parsedNames = parseMarkerList(resultText);
                if (!parsedNames.ok) {
                    if (parsedNames.marker === "NOFILE") alert(getLabel("alert.fileNotFound") + getDisplayFileName(filePath));
                    else if (parsedNames.marker === "ALREADYOPEN") alert(getLabel("alert.fileAlreadyOpen") + getDisplayFileName(filePath));
                    else alertIfWorkerFailed(parsedNames.text);
                    return;
                }
                styleState.filePath = filePath;
                styleState.styleNames = parsedNames.items;
                saveStyleState(filePath, parsedNames.items); /* 次回以降このファイルを参照 / Remember for next runs */
                refreshFileLabel();
                rebuildStyleList();
            });
        }

        styleControls.btnClearStyle.onClick = function () {
            /* 未使用削除はメインエンジンへ委譲（ダイナミックアクション）/ Delegate the unused-prune to the main engine (dynamic action) */
            if (!alertIfWorkerFailed(delegate("workerPruneUnused()"))) return;
            rebuildStyleList();
        };
        styleControls.btnOpenStylePanel.onClick = function () {
            /* DOM/メニュー操作はメインエンジンへ委譲 / Delegate the DOM/menu op to the main engine */
            alertIfWorkerFailed(delegate("workerOpenStylePanel()"));
        };
        styleControls.usedOnlyCheckbox.onClick = function () { rebuildStyleList(); };

        /* listbox で選んだグラフィックスタイルを、その時点の選択オブジェクトへ即適用（「適用」ボタン無し）
           「元の見た目」行・リビルド時は適用しない。選択なしはクリックごとに警告せず無言で無視し、それ以外の失敗は知らせる
           Live-apply the picked style to the current selection (no Apply button);
           skip the "Original" row and rebuilds, ignore no-selection silently, and report other failures */
        styleListbox.onChange = function () {
            if (isRebuildingStyleList) return;
            if (!styleListbox.selection) return;
            var pickedStyleName = styleListValues[styleListbox.selection.index];
            if (!pickedStyleName) return; // 「元の見た目」は適用対象なし / "Original appearance" has nothing to apply
            var pickResult = delegate("workerApplyStyleToSelection(" + jsStringLiteral(pickedStyleName) + ",false," + jsStringLiteral(listedDocKey) + ")");
            if (pickResult !== MARKER_NOSEL) reportStyleActionResult(pickResult, pickedStyleName);
        };

        /* onClick で連結（addEventListener は発火しない環境があるため）/ Use onClick, not addEventListener */
        loadControls.loadButton.onClick = function () {
            var pickedPath = pickStyleFile();
            if (!pickedPath) return;
            importAndRemember(pickedPath);
        };

        /* 記憶したファイルを選び直さずに再取り込み（別ドキュメントでも同じファイルを再利用）
           Re-import from the remembered file without re-picking (reuse the same file in another document) */
        loadControls.reloadButton.onClick = function () {
            if (!styleState.filePath) return;
            importAndRemember(styleState.filePath);
        };

        refreshFileLabel();
        rebuildStyleList();

        /* 「変換」：現在の UI 設定で選択をエリア内文字化。DOM 処理はメインエンジンへ委譲し、パレットは開いたまま
           "Convert": convert the selection using the current UI settings. DOM work is delegated; the palette stays open. */
        optionControls.convertButton.onClick = function () {
            /* 幅・高さは百分率 % 入力を倍率へ換算 / Width/height: convert the % input to a ratio */
            var widthRatio = readRatio(optionControls.widthInput, BUTTON_WIDTH_RATIO);
            var heightRatio = readRatio(optionControls.heightInput, BUTTON_HEIGHT_RATIO);
            /* 「元の見た目」なら null、スタイル選択時はその名前 / null for original, else the selected style name */
            var externalStyleName = null;
            if (styleListbox.selection) { externalStyleName = styleListValues[styleListbox.selection.index]; }

            /* スタイルを選んでいるときだけ、一覧を読んだドキュメントかを確かめる（「元の見た目」はどのドキュメントでも使える）
               Check the document only when a style is chosen (the original appearance works in any document) */
            var expectedDocKey = externalStyleName ? listedDocKey : "";

            if (optionControls.convertCheckbox.value) {
                /* エリア内文字変換はメインエンジンへ委譲。オブジェクトが多いと時間がかかりうるので非同期で送る
                   Delegate the area-type conversion; many objects can take a while, so send asynchronously */
                delegateAsync("workerConvertSelection(" +
                    (optionControls.adjustOnRadio.value ? "true" : "false") + "," +
                    widthRatio + "," +
                    heightRatio + "," +
                    jsStringLiteral(externalStyleName ? externalStyleName : "") + ",false," +
                    jsStringLiteral(expectedDocKey) + ")", function (convertResult) {
                    reportStyleActionResult(convertResult, externalStyleName);
                });
            } else if (externalStyleName) {
                /* 変換OFF：選択したグラフィックスタイルを選択オブジェクトへ適用（メインエンジンへ委譲）
                   Convert off: apply the chosen graphic style to the selection (delegated to the main engine) */
                var applyResult = delegate("workerApplyStyleToSelection(" + jsStringLiteral(externalStyleName) + ",false," + jsStringLiteral(expectedDocKey) + ")");
                reportStyleActionResult(applyResult, externalStyleName);
            }
        };

        /* パレットをアクティブにして Esc キーで閉じる / Close the palette with Esc while it is active */
        paletteWindow.addEventListener("keydown", function (event) {
            if (event && event.keyName === "Escape") { paletteWindow.close(); }
        });

        /* パネル内のボタンはレイアウト確定後に高さを詰める / Trim panel buttons' height after layout */
        paletteWindow.onShow = function () {
            trimButtonHeight(loadControls.loadButton, BUTTON_HEIGHT_TRIM);
            trimButtonHeight(loadControls.reloadButton, BUTTON_HEIGHT_TRIM);
            trimButtonHeight(styleControls.btnClearStyle, BUTTON_HEIGHT_TRIM);
            trimButtonHeight(styleControls.btnOpenStylePanel, BUTTON_HEIGHT_TRIM);
        };
        /* 閉じたらグローバル参照を解放 / Release the global reference when closed */
        paletteWindow.onClose = function () {
            $.global.__importAndApplyGraphicStylePalette = null;
        };

        addVersionFooter(paletteWindow);
        paletteWindow.show();
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 記憶した参照ファイルとスタイル名を読み込み、常駐パレットを表示する
     * 変換・スタイル適用は「変換」ボタンから実行する（DOM 処理はメインエンジンへ委譲）
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }
        showPalette(loadSavedStyleState());
    }

    main();

})();
