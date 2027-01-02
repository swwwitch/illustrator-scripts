#target illustrator
#targetengine "ExcelTableNormalizerEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.ExcelTableNormalizer
Meta-Default-language=ja
Name=Excel由来のデータを表組みとして整形
Name[en]=Normalize Excel artwork into a usable table
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.2.14
Release-Date=2026-04-30
Tags=table,表
X-com.swwwitch-Script-Name=ExcelTableNormalizer
X-com.swwwitch-Updated=2027-01-02
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ExcelTableNormalizer.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ExcelTableNormalizer.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/table/ExcelTableNormalizer.jsx
Description-BEGIN
[ja]
Excel由来のIllustratorデータを、表組みとして扱いやすい状態に整形します。
クリッピングマスクの解除、テキストの整理と配置、セル背景の抽出、罫線の中心線化と均等配置をまとめて行います。
[en]
Normalizes Illustrator artwork that came from Excel so that it is easier to work with as a table.
It releases clipping masks, tidies and aligns the text, extracts cell backgrounds, and converts the rules to evenly distributed center lines.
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
    "Version": "1.2.14",
    "Name": "Excel由来のデータを表組みとして整形",
    "X-com.swwwitch-Script-Name": "ExcelTableNormalizer",
    "X-com.swwwitch-Updated": "2027-01-02",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ExcelTableNormalizer.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ExcelTableNormalizer.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/table/ExcelTableNormalizer.jsx"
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

    var TEXT_LAYER_NAME = "_text_all";          /* テキストをまとめるレイヤー / Layer that collects the text */
    var PATH_LAYER_NAME = "_cell_rectangle";    /* セル背景をまとめるレイヤー / Layer that collects the cell backgrounds */

    // =========================================
    // 処理の中断 / Cancellation
    // =========================================

    /* 列ごとの配置ダイアログをキャンセルしたときに投げる目印 / Marker thrown when the column alignment dialog is cancelled */
    var USER_CANCELLED_COLUMN_ALIGNMENT = "USER_CANCELLED_COLUMN_ALIGNMENT";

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

    /* ダイアログ固有の寸法 / Dialog-specific sizes */
    var SAMPLE_LABEL_CHARS = 17;                /* 列ごとの配置：サンプル欄の幅（文字数） / Column alignment: sample width in characters */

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

    /* 日英ラベル定義 / Define Japanese-English labels */
    var LABELS = {
        dialog: {
            title: { ja: "Excelデータを整形", en: "Format Excel Data" },
            columnAlignmentTitle: { ja: "列ごとの配置", en: "Column Alignment" }
        },
        panel: {
            options: { ja: "オプション", en: "Options" },
            text: { ja: "テキスト", en: "Text" },
            cellBackground: { ja: "セル背景", en: "Cell Background" },
            rules: { ja: "罫線", en: "Rules" },
            placementMode: { ja: "罫線の配置", en: "Rule placement" },
            style: { ja: "スタイル", en: "Style" }
        },
        checkbox: {
            releaseMask: { ja: "クリッピングマスクを解除", en: "Release clipping masks" },
            removeSmallObjects: { ja: "小さいマークなどを削除", en: "Remove small marks" },
            moveTextToLayer: { ja: "専用レイヤーへ移動", en: "Move text to dedicated layer" },
            setTextK100: { ja: "印刷用の「黒」に", en: "Set text to print black" },
            removeDuplicateTexts: { ja: "重複テキストを削除", en: "Remove duplicate texts" },
            adjustCellBackground: { ja: "セル背景を抽出・統合", en: "Extract and merge cell backgrounds" },
            equalizeHeights: { ja: "罫線にスナップ", en: "Snap to rules" },
            centerline: { ja: "罫線を中心線化", en: "Convert rules to centerlines" },
            outerToRect: { ja: "外枠を長方形に変換", en: "Convert outer frame to rectangle" },
            rulesK100: { ja: "罫線を印刷用の「黒」に", en: "Set rules to print black" }
        },
        radio: {
            placementUniformForced: { ja: "行・列を均等に配置", en: "Distribute rows and columns evenly" },
            placementUniformMerged: { ja: "結合セルを考慮して均等配置", en: "Distribute evenly with merged cells" },
            placementKeepWidths: { ja: "列幅を保持", en: "Preserve column widths" },
            alignLeft: { ja: "左", en: "Left" },
            alignCenter: { ja: "中央", en: "Center" },
            alignRight: { ja: "右", en: "Right" }
        },
        fieldLabel: {
            strokeWidth: { ja: "線幅", en: "Stroke width" }
        },
        /* 列ごとの配置ダイアログの各行 / Rows of the column alignment dialog */
        columnRow: {
            columnNumber: { ja: "列目", en: "Column" },
            noSample: { ja: "サンプルなし", en: "No sample" }
        },
        tooltip: {
            releaseMask: {
                ja: "貼り付けた表に掛かっているクリッピングマスクを外します。",
                en: "Releases the clipping mask that comes with the pasted table."
            },
            removeSmallObjects: {
                ja: "ごく小さなゴミオブジェクトを削除します。",
                en: "Deletes the tiny stray objects that come with the paste."
            },
            moveTextToLayer: { ja: "テキストを専用のレイヤーへまとめて移します。", en: "Moves the text onto a layer of its own." },
            setTextK100: { ja: "テキストの色をスミ100%（K100）にします。", en: "Sets the text color to 100% black (K100)." },
            removeDuplicateTexts: {
                ja: "同じ位置に重なっている同じ文字列を1つにまとめます。",
                en: "Merges duplicated text that sits on top of itself."
            },
            adjustCellBackground: {
                ja: "セルの背景を、ケイ線に合わせて引き直します。",
                en: "Redraws the cell backgrounds to line up with the rules."
            },
            equalizeHeights: { ja: "同じ行のセルの高さをそろえます。", en: "Gives the cells in a row the same height." },
            centerline: {
                ja: "太い長方形のケイ線を、中心を通る1本の線に置き換えます。",
                en: "Replaces thick rectangular rules with a single centre line."
            },
            outerToRect: { ja: "表の外周のケイ線を1つの長方形にまとめます。", en: "Merges the outer rules into a single rectangle." },
            placementUniformForced: { ja: "セル幅を強制的に均等にそろえます。", en: "Forces every cell to the same width." },
            placementUniformMerged: {
                ja: "結合セルを考慮しながら、セル幅を均等にそろえます。",
                en: "Evens out the cell widths while respecting merged cells."
            },
            placementKeepWidths: { ja: "元の幅をそのまま保ちます。", en: "Keeps the original widths as they are." },
            strokeWidth: { ja: "ケイ線の太さです。", en: "Weight of the rules." },
            rulesK100: { ja: "ケイ線の色をスミ100%（K100）にします。", en: "Sets the rule color to 100% black (K100)." },
            columnAlignment: { ja: "この列のテキストの行揃えです。", en: "How the text in this column is aligned." },
            autoAlignment: {
                ja: "すべての列を最初の判定に戻します（数字が多い列は右、それ以外は左）。",
                en: "Resets every column to the detected default: right for mostly numeric columns, left otherwise."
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
            cancel: { ja: "キャンセル", en: "Cancel" },
            autoAlignment: { ja: "自動判定", en: "Auto" }
        },
        alert: {
            noSelection: { ja: "オブジェクトが選択されていません。", en: "No objects selected." }
        }
    };

    // =========================================
    // 共通ユーティリティ / Common utilities
    // =========================================

    /**
     * 関数を呼び、例外が出たら握りつぶして null を返す（失敗しても続行してよい DOM 操作用）
     * @param {Function} callback - 呼ぶ関数
     * @returns {*} 関数の戻り値。例外時は null
     */
    function safeCall(callback) {
        try {
            return callback();
        } catch (e) { }
        return null;
    }

    /**
     * 配列に同じ値（参照）が含まれているかどうか
     * @param {Array} itemList - 調べる配列
     * @param {*} targetItem - 探す値
     * @returns {boolean} 含まれていれば true
     */
    function containsItem(itemList, targetItem) {
        for (var i = 0; i < itemList.length; i++) {
            if (itemList[i] === targetItem) return true;
        }
        return false;
    }

    /**
     * アイテムを削除する（削除できないものは飛ばす）
     * @param {PageItem[]} pageItems - 削除するアイテム
     * @param {number} startIndex - この位置から後ろを削除する
     * @returns {void}
     */
    function removeItemsQuietly(pageItems, startIndex) {
        for (var i = startIndex; i < pageItems.length; i++) {
            var pageItem = pageItems[i];
            safeCall(function () { pageItem.remove(); });
        }
    }

    /**
     * 対象にするレイヤー（除外名に当たらず、ロックされておらず、表示中のもの）を返す
     * @param {Document} doc - 対象のドキュメント
     * @param {string[]} excludeLayerNames - 除外するレイヤー名
     * @returns {Layer[]} 対象のレイヤー
     */
    function getTargetLayers(doc, excludeLayerNames) {
        var targetLayers = [];
        for (var layerIndex = 0; layerIndex < doc.layers.length; layerIndex++) {
            var docLayer = doc.layers[layerIndex];
            if (containsItem(excludeLayerNames, docLayer.name) || docLayer.locked || !docLayer.visible) continue;
            targetLayers.push(docLayer);
        }
        return targetLayers;
    }

    /**
     * 名前でレイヤーを探し、無ければ作る
     * @param {Document} doc - 対象のドキュメント
     * @param {string} layerName - レイヤー名
     * @returns {Layer} 見つけた（または作った）レイヤー
     */
    function findOrCreateLayer(doc, layerName) {
        for (var layerIndex = 0; layerIndex < doc.layers.length; layerIndex++) {
            if (doc.layers[layerIndex].name === layerName) return doc.layers[layerIndex];
        }
        var newLayer = doc.layers.add();
        newLayer.name = layerName;
        return newLayer;
    }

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
     * 線幅欄の初期値を返す
     * @param {string} unitLabel - 線の単位ラベル
     * @returns {string} pt なら "0.25"、それ以外は "0.1"
     */
    function getDefaultStrokeWidthText(unitLabel) {
        return (unitLabel === "pt") ? "0.25" : "0.1";
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * ダイアログを表示し、OK で整形処理を実行する
     * @returns {void}
     */
    function main() {
        safeCall(function () { app.executeMenuCommand('Colors8'); });
        var strokeUnit = getUnitInfo("strokeUnits");
        var dialogControls = buildMainDialog(strokeUnit.label);

        dialogControls.btnOK.onClick = function () {
            var normalizeOptions = readMainDialogOptions(dialogControls, strokeUnit);
            dialogControls.mainDialog.close();
            runWithUndoRollback(function () {
                executeRelease(normalizeOptions);
            });
        };
        addVersionFooter(dialogControls.mainDialog);
        prepareDialogWindow(dialogControls.mainDialog, SCRIPT_NAME);
        dialogControls.mainDialog.show();
    }

    /**
     * tooltip 付きのチェックボックスを追加する
     * @param {Panel} parentPanel - 追加先のパネル
     * @param {string} labelPath - 表示名の LABELS パス
     * @param {string} tooltipPath - tooltip の LABELS パス
     * @param {boolean} initialValue - 初期値
     * @returns {Checkbox} 追加したチェックボックス
     */
    function addOptionCheckbox(parentPanel, labelPath, tooltipPath, initialValue) {
        var optionCheckbox = parentPanel.add("checkbox", undefined, getLabel(labelPath));
        optionCheckbox.helpTip = getLabel(tooltipPath);
        optionCheckbox.value = initialValue;
        return optionCheckbox;
    }

    /**
     * tooltip 付きのラジオボタンを追加する
     * @param {Object} parentContainer - 追加先のパネルまたはグループ
     * @param {string} labelPath - 表示名の LABELS パス
     * @param {string} tooltipPath - tooltip の LABELS パス
     * @returns {RadioButton} 追加したラジオボタン
     */
    function addOptionRadio(parentContainer, labelPath, tooltipPath) {
        var optionRadio = parentContainer.add("radiobutton", undefined, getLabel(labelPath));
        optionRadio.helpTip = getLabel(tooltipPath);
        return optionRadio;
    }

    /**
     * 整形オプションのダイアログを組み立てる
     * @param {string} strokeUnitLabel - 線の単位ラベル
     * @returns {Object} ダイアログ（mainDialog）と各コントロール
     */
    function buildMainDialog(strokeUnitLabel) {
        var mainDialog = new Window('dialog', getLabel("dialog.title"));
        setupWindow(mainDialog);

        var columnsGroup = mainDialog.add("group");
        columnsGroup.orientation = "row";
        columnsGroup.alignChildren = "top";
        columnsGroup.spacing = COLUMN_SPACING;

        var leftColumn = columnsGroup.add("group");
        leftColumn.orientation = "column";
        leftColumn.alignChildren = "fill";
        leftColumn.spacing = WINDOW_SPACING;

        var rightColumn = columnsGroup.add("group");
        rightColumn.orientation = "column";
        rightColumn.alignChildren = "fill";
        rightColumn.spacing = WINDOW_SPACING;

        var optionsPanel = leftColumn.add("panel", undefined, getLabel("panel.options"));
        setupPanel(optionsPanel, 6);
        var releaseMaskCheckbox = addOptionCheckbox(optionsPanel, "checkbox.releaseMask", "tooltip.releaseMask", true);
        var removeSmallCheckbox = addOptionCheckbox(optionsPanel, "checkbox.removeSmallObjects", "tooltip.removeSmallObjects", true);

        var textPanel = leftColumn.add("panel", undefined, getLabel("panel.text"));
        setupPanel(textPanel, 6);
        var moveTextCheckbox = addOptionCheckbox(textPanel, "checkbox.moveTextToLayer", "tooltip.moveTextToLayer", true);
        var setK100Checkbox = addOptionCheckbox(textPanel, "checkbox.setTextK100", "tooltip.setTextK100", true);
        var removeDuplicateCheckbox = addOptionCheckbox(textPanel, "checkbox.removeDuplicateTexts", "tooltip.removeDuplicateTexts", true);

        var cellBgPanel = leftColumn.add("panel", undefined, getLabel("panel.cellBackground"));
        setupPanel(cellBgPanel, 6);
        var adjustCellBgCheckbox = addOptionCheckbox(cellBgPanel, "checkbox.adjustCellBackground", "tooltip.adjustCellBackground", true);
        var equalizeHeightsCheckbox = addOptionCheckbox(cellBgPanel, "checkbox.equalizeHeights", "tooltip.equalizeHeights", true);
        equalizeHeightsCheckbox.enabled = adjustCellBgCheckbox.value;

        adjustCellBgCheckbox.onClick = function () {
            equalizeHeightsCheckbox.enabled = adjustCellBgCheckbox.value;
        };

        var rulesPanel = rightColumn.add("panel", undefined, getLabel("panel.rules"));
        setupPanel(rulesPanel);
        var centerlineCheckbox = addOptionCheckbox(rulesPanel, "checkbox.centerline", "tooltip.centerline", true);
        var outerToRectCheckbox = addOptionCheckbox(rulesPanel, "checkbox.outerToRect", "tooltip.outerToRect", true);

        var placementPanel = rulesPanel.add("panel", undefined, getLabel("panel.placementMode"));
        setupPanel(placementPanel, 6);
        var placementUniformForcedRadio = addOptionRadio(placementPanel, "radio.placementUniformForced", "tooltip.placementUniformForced");
        var placementUniformMergedRadio = addOptionRadio(placementPanel, "radio.placementUniformMerged", "tooltip.placementUniformMerged");
        var placementKeepWidthsRadio = addOptionRadio(placementPanel, "radio.placementKeepWidths", "tooltip.placementKeepWidths");
        placementKeepWidthsRadio.value = true;

        var stylePanel = rulesPanel.add("panel", undefined, getLabel("panel.style"));
        setupPanel(stylePanel);
        stylePanel.alignChildren = "fill";

        var strokeWidthGroup = stylePanel.add("group");
        strokeWidthGroup.orientation = "row";
        strokeWidthGroup.add("statictext", undefined, labelText("fieldLabel.strokeWidth"));
        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var strokeWidthField = strokeWidthGroup.add("group");
        strokeWidthField.orientation = "row";
        strokeWidthField.alignChildren = ["left", "center"];
        strokeWidthField.spacing = 0;
        strokeWidthField.margins = 0;
        var strokeWidthInput;
        var strokeWidthStepper = addStepper(strokeWidthField, function () { return strokeWidthInput; }, { min: 0 });
        strokeWidthInput = strokeWidthField.add("edittext", undefined, getDefaultStrokeWidthText(strokeUnitLabel));
        strokeWidthInput.helpTip = getLabel("tooltip.strokeWidth");
        strokeWidthInput.characters = 5;
        bindSteppedArrowKeys(strokeWidthInput, strokeWidthStepper); /* ↑↓キーも∧∨と同じ処理で増減 / arrow keys share the stepper's logic */
        strokeWidthGroup.add("statictext", undefined, strokeUnitLabel);

        var rulesK100Checkbox = addOptionCheckbox(stylePanel, "checkbox.rulesK100", "tooltip.rulesK100", true);

        var buttonRow = addButtonRow(mainDialog);
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);

        return {
            mainDialog: mainDialog,
            releaseMaskCheckbox: releaseMaskCheckbox,
            removeSmallCheckbox: removeSmallCheckbox,
            moveTextCheckbox: moveTextCheckbox,
            setK100Checkbox: setK100Checkbox,
            removeDuplicateCheckbox: removeDuplicateCheckbox,
            adjustCellBgCheckbox: adjustCellBgCheckbox,
            equalizeHeightsCheckbox: equalizeHeightsCheckbox,
            centerlineCheckbox: centerlineCheckbox,
            outerToRectCheckbox: outerToRectCheckbox,
            placementUniformForcedRadio: placementUniformForcedRadio,
            placementUniformMergedRadio: placementUniformMergedRadio,
            strokeWidthInput: strokeWidthInput,
            rulesK100Checkbox: rulesK100Checkbox,
            btnCancel: btnCancel,
            btnOK: btnOK
        };
    }

    /**
     * ダイアログの値を読み取る（線幅は pt に換算。不正な値は初期値に戻す）
     * @param {Object} dialogControls - buildMainDialog() の戻り値
     * @param {{code: number, label: string, pointsPerUnit: number}} strokeUnit - 線の単位（getUnitInfo("strokeUnits")）
     * @returns {Object} 整形オプション
     */
    function readMainDialogOptions(dialogControls, strokeUnit) {
        var strokeWidthText = String(dialogControls.strokeWidthInput.text).replace(/,/g, ".");
        var strokeWidthValue = parseFloat(strokeWidthText);
        if (isNaN(strokeWidthValue) || strokeWidthValue <= 0) {
            strokeWidthValue = parseFloat(getDefaultStrokeWidthText(strokeUnit.label));
        }
        /* 入れ子の三項演算子は ExtendScript で誤評価されるため if/else で書く / nested ternaries misevaluate in ExtendScript */
        var placementMode = "keepColumnWidths";
        if (dialogControls.placementUniformForcedRadio.value) {
            placementMode = "forced";
        } else if (dialogControls.placementUniformMergedRadio.value) {
            placementMode = "merged";
        }
        return {
            releaseMask: dialogControls.releaseMaskCheckbox.value,
            moveText: dialogControls.moveTextCheckbox.value,
            setK100: dialogControls.setK100Checkbox.value,
            removeDuplicate: dialogControls.removeDuplicateCheckbox.value,
            removeSmall: dialogControls.removeSmallCheckbox.value,
            adjustCellBg: dialogControls.adjustCellBgCheckbox.value,
            equalizeHeights: dialogControls.equalizeHeightsCheckbox.value,
            centerline: dialogControls.centerlineCheckbox.value,
            placementMode: placementMode,
            outerToRect: dialogControls.outerToRectCheckbox.value,
            strokeWidthPt: unitToPt(strokeWidthValue, strokeUnit),
            rulesK100: dialogControls.rulesK100Checkbox.value
        };
    }

    /**
     * 処理を実行し、列ごとの配置ダイアログでキャンセルされたら Undo で戻す
     * @param {Function} callback - 実行する処理
     * @returns {void}
     */
    function runWithUndoRollback(callback) {
        try {
            callback();
        } catch (e) {
            if (e === USER_CANCELLED_COLUMN_ALIGNMENT || (e && e.message === USER_CANCELLED_COLUMN_ALIGNMENT)) {
                safeCall(function () { app.undo(); });
                return;
            }
            throw e;
        }
    }

    /**
     * 選択オブジェクトに対して整形処理を順に実行する
     * @param {Object} normalizeOptions - readMainDialogOptions() の戻り値
     * @returns {void}
     */
    function executeRelease(normalizeOptions) {
        if (!app.documents.length || !app.activeDocument.selection.length) {
            alert(getLabel("alert.noSelection"));
            return;
        }

        var doc = app.activeDocument;
        var selectionItems = doc.selection;
        var ruleLayerExclusions = [TEXT_LAYER_NAME, PATH_LAYER_NAME];

        // 元の選択範囲の外形バウンズを保存（以後の処理で参照範囲をこれに限定する）
        // Snapshot original selection bounds so subsequent steps stay within the user's selection
        var initialSelectionBounds = computeUnionGeometricBounds(selectionItems);

        if (normalizeOptions.removeDuplicate) processClipGroupTexts(selectionItems);
        if (normalizeOptions.releaseMask) releaseClipGroups(selectionItems);
        if (normalizeOptions.removeSmall) removeSmallPathItems(doc);
        if (normalizeOptions.moveText) moveTextsToLayer(doc, TEXT_LAYER_NAME);
        if (normalizeOptions.setK100) applyK100ToAllTexts(doc);
        if (normalizeOptions.adjustCellBg) autoSelectAndMerge(PATH_LAYER_NAME, [TEXT_LAYER_NAME]);

        // セル背景のグループを強制解除（スナップ精度向上のため）/ Ungroup cell backgrounds for more accurate snapping
        ungroupAllInLayer(doc, PATH_LAYER_NAME);

        var finalItems = null;
        var centerlineApplied = false;
        if (normalizeOptions.centerline) {
            var centerLines = convertRectanglesToCenterLines(doc, ruleLayerExclusions);
            if (centerLines.length > 0) {
                centerLines = dedupeOverlappingLines(centerLines);
                applyPlacementMode(centerLines, normalizeOptions.placementMode, initialSelectionBounds);
                finalItems = dedupeOverlappingLines(centerLines);
                centerlineApplied = true;
            }
        }
        if (!finalItems) {
            finalItems = collectRuleLines(doc, ruleLayerExclusions);
        }
        if (finalItems.length > 0 && alignTextFramesByColumnDialog(doc, finalItems) === false) {
            throw new Error(USER_CANCELLED_COLUMN_ALIGNMENT);
        }

        // 外枠矩形化より前に、純粋な中心線群に対してセル背景をスナップする
        // Snap cell backgrounds while finalItems is still a homogeneous set of centerlines
        if (normalizeOptions.adjustCellBg && normalizeOptions.equalizeHeights && finalItems.length > 0) {
            snapCellBackgroundsAcrossLayers(doc, [TEXT_LAYER_NAME], finalItems, initialSelectionBounds);
        }

        // 外枠矩形化より前に線幅・色を確定させる
        // 新しい外枠矩形は referencePath（中心線）から strokeWidth/color を継承するため
        // Apply stroke styling before outerToRect so the new rectangle inherits the styled stroke
        applyUniformStrokeWidth(finalItems, normalizeOptions.strokeWidthPt);
        if (normalizeOptions.rulesK100) {
            applyK100ToLines(finalItems);
        }

        if (centerlineApplied && normalizeOptions.outerToRect && finalItems.length > 0) {
            convertOuterFrameToRectangle(finalItems);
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
    // クリップグループとテキストの整理 / Clip groups and text cleanup
    // =========================================

    /**
     * 選択中のクリップグループからマスクパスを削除し、グループを解除する
     * @param {PageItem[]} selectionItems - 選択中のアイテム
     * @returns {void}
     */
    function releaseClipGroups(selectionItems) {
        for (var i = 0; i < selectionItems.length; i++) {
            var selectedItem = selectionItems[i];
            if (selectedItem.typename !== "GroupItem" || selectedItem.clipped !== true) continue;
            for (var j = 0; j < selectedItem.pageItems.length; j++) {
                var childItem = selectedItem.pageItems[j];
                if (childItem.typename === "PathItem" && childItem.clipping) {
                    childItem.remove();
                    break;
                }
            }
            ungroup(selectedItem);
        }
    }

    /**
     * テキストの最小サイズの半分より小さいパス（幅・高さとも）を削除する
     * @param {Document} doc - 対象のドキュメント
     * @returns {void}
     */
    function removeSmallPathItems(doc) {
        var minimumTextSize = null;
        for (var textFrameIndex = 0; textFrameIndex < doc.textFrames.length; textFrameIndex++) {
            var textFrame = doc.textFrames[textFrameIndex];
            /* 文字サイズを読めないテキストは飛ばす / skip text whose size cannot be read */
            try {
                var textSize = textFrame.textRange.characterAttributes.size;
                if (typeof textSize === 'number' && textSize > 0) {
                    if (minimumTextSize === null || textSize < minimumTextSize) minimumTextSize = textSize;
                }
            } catch (e) { }
        }
        if (minimumTextSize === null || minimumTextSize <= 0) return;

        var removalThreshold = minimumTextSize / 2;
        var pathItemsToRemove = [];
        for (var pathItemIndex = 0; pathItemIndex < doc.pathItems.length; pathItemIndex++) {
            var pathItem = doc.pathItems[pathItemIndex];
            /* 属性を読めないパスは残す / keep paths whose properties cannot be read */
            try {
                if (pathItem.clipping) continue;
                if (pathItem.locked || (pathItem.layer && pathItem.layer.locked)) continue;
                var pathBounds = pathItem.geometricBounds;
                var pathWidth = pathBounds[2] - pathBounds[0];
                var pathHeight = pathBounds[1] - pathBounds[3];
                if (pathWidth < removalThreshold && pathHeight < removalThreshold) {
                    pathItemsToRemove.push(pathItem);
                }
            } catch (e) { }
        }
        removeItemsQuietly(pathItemsToRemove, 0);
    }

    /**
     * 選択中のクリップグループごとに、重複テキストを削除してから残りを1つに連結する
     * @param {PageItem[]} selectionItems - 選択中のアイテム
     * @returns {void}
     */
    function processClipGroupTexts(selectionItems) {
        for (var selectionIndex = 0; selectionIndex < selectionItems.length; selectionIndex++) {
            var selectedItem = selectionItems[selectionIndex];
            if (selectedItem.typename !== "GroupItem" || selectedItem.clipped !== true) continue;
            deduplicateTextsInGroup(selectedItem);
            concatenateTextsInGroup(selectedItem);
        }
    }

    /**
     * グループ内で同じ文字列のテキストを1つだけ残して削除する（後ろにあるものを残す）
     * @param {GroupItem} clipGroup - 対象のグループ
     * @returns {void}
     */
    function deduplicateTextsInGroup(clipGroup) {
        var textFrames = collectSelectionTextFrames(clipGroup.pageItems);
        if (textFrames.length < 2) return;
        var seenTextContents = {};
        var textFramesToRemove = [];
        for (var textIndex = textFrames.length - 1; textIndex >= 0; textIndex--) {
            var textKey = "k:" + textFrames[textIndex].contents;
            if (seenTextContents[textKey]) {
                textFramesToRemove.push(textFrames[textIndex]);
            } else {
                seenTextContents[textKey] = true;
            }
        }
        removeItemsQuietly(textFramesToRemove, 0);
    }

    /**
     * グループ内のテキストを読み順（上から下、左から右）に1つへ連結する
     * @param {GroupItem} clipGroup - 対象のグループ
     * @returns {void}
     */
    function concatenateTextsInGroup(clipGroup) {
        var textFrames = collectSelectionTextFrames(clipGroup.pageItems);
        if (textFrames.length < 2) return;
        textFrames.sort(function (textFrameA, textFrameB) {
            var yA, yB, xA, xB;
            /* 位置を読めないものは並べ替えない / leave unreadable positions in place */
            try {
                yA = textFrameA.position[1]; yB = textFrameB.position[1];
                xA = textFrameA.position[0]; xB = textFrameB.position[0];
            } catch (e) { return 0; }
            if (Math.abs(yA - yB) > 0.5) return yB - yA;
            return xA - xB;
        });
        var combinedText = "";
        for (var textIndex = 0; textIndex < textFrames.length; textIndex++) {
            combinedText += textFrames[textIndex].contents;
        }
        /* 書き込めなければ連結をやめる / give up when the text cannot be written */
        try {
            textFrames[0].contents = combinedText;
        } catch (e) { return; }
        removeItemsQuietly(textFrames, 1);
    }

    /**
     * テキストの内容を読む
     * @param {TextFrame} textFrame - 対象のテキスト
     * @returns {string|null} 内容。読めなければ null
     */
    function readTextContents(textFrame) {
        /* 内容を読めないテキストは null / null when the contents cannot be read */
        try {
            return textFrame.contents;
        } catch (e) {
            return null;
        }
    }

    // =========================================
    // 列ごとのテキスト配置 / Column text alignment
    // =========================================

    /**
     * 罫線から列を求め、列ごとの配置ダイアログで指定した揃え方でテキストを置き直す
     * 罫線から格子が作れないときは、数字のテキストを右端で揃えるだけにする
     * @param {Document} doc - 対象のドキュメント
     * @param {PathItem[]} ruleItems - 罫線
     * @returns {boolean} キャンセルされたら false
     */
    function alignTextFramesByColumnDialog(doc, ruleItems) {
        var grid = collectRuleCenterPositionsFromItems(ruleItems);
        if (grid.xPositions.length < 2 || grid.yPositions.length < 2) {
            alignNumericTextFramesRightByColumns(collectNumericTextFrames(doc));
            return true;
        }

        var textFramesByColumn = collectTextFramesByGridColumn(doc, grid);
        var columnCount = grid.xPositions.length - 1;

        var columnSamples = getColumnSamples(textFramesByColumn, columnCount);
        var columnAlignments = getDefaultColumnAlignments(textFramesByColumn, columnCount);
        var selectedAlignments = showColumnAlignmentDialog(columnSamples, columnAlignments);
        if (!selectedAlignments) return false;

        applyColumnTextAlignments(textFramesByColumn, grid, selectedAlignments, getTextAlignmentPadding(doc));
        return true;
    }

    /**
     * 数字（右揃えの対象）のテキストを集める
     * @param {Document} doc - 対象のドキュメント
     * @returns {TextFrame[]} 数字のテキスト
     */
    function collectNumericTextFrames(doc) {
        var numericTextFrames = [];
        for (var textFrameIndex = 0; textFrameIndex < doc.textFrames.length; textFrameIndex++) {
            var textFrame = doc.textFrames[textFrameIndex];
            if (isRightAlignNumericText(readTextContents(textFrame))) {
                numericTextFrames.push(textFrame);
            }
        }
        return numericTextFrames;
    }

    /**
     * 中心が格子の中にあるテキストを、列ごとに振り分ける
     * @param {Document} doc - 対象のドキュメント
     * @param {{xPositions: number[], yPositions: number[]}} grid - 罫線の格子
     * @returns {TextFrame[][]} 列ごとのテキスト
     */
    function collectTextFramesByGridColumn(doc, grid) {
        var textFramesByColumn = [];
        var columnCount = grid.xPositions.length - 1;
        for (var columnIndex = 0; columnIndex < columnCount; columnIndex++) {
            textFramesByColumn[columnIndex] = [];
        }

        for (var textFrameIndex = 0; textFrameIndex < doc.textFrames.length; textFrameIndex++) {
            var textFrame = doc.textFrames[textFrameIndex];
            var textCenter = getTextCenter(textFrame);
            if (!textCenter) continue;

            var textColumnIndex = findGridIntervalIndex(textCenter.x, grid.xPositions);
            var textRowIndex = findGridIntervalIndex(textCenter.y, grid.yPositions);
            if (textColumnIndex < 0 || textRowIndex < 0) continue;

            textFramesByColumn[textColumnIndex].push(textFrame);
        }
        return textFramesByColumn;
    }

    /**
     * 列ごとに、上から見て最初の空でないテキストをサンプルとして返す
     * @param {TextFrame[][]} textFramesByColumn - 列ごとのテキスト
     * @param {number} columnCount - 列の数
     * @returns {string[]} 列ごとのサンプル文字列
     */
    function getColumnSamples(textFramesByColumn, columnCount) {
        var columnSamples = [];
        for (var columnIndex = 0; columnIndex < columnCount; columnIndex++) {
            var columnTextFrames = (textFramesByColumn[columnIndex] || []).slice();
            sortTextFramesTopToBottom(columnTextFrames);

            var sampleText = "";
            for (var textIndex = 0; textIndex < columnTextFrames.length; textIndex++) {
                var normalizedContent = normalizeSampleText(readTextContents(columnTextFrames[textIndex]));
                if (normalizedContent !== "") {
                    sampleText = normalizedContent;
                    break;
                }
            }
            columnSamples.push(sampleText || getLabel("columnRow.noSample"));
        }
        return columnSamples;
    }

    /**
     * テキストを上から下、同じ高さなら左から右に並べる
     * @param {TextFrame[]} textFrames - 並べ替えるテキスト（その場で並べ替える）
     * @returns {void}
     */
    function sortTextFramesTopToBottom(textFrames) {
        textFrames.sort(function (textFrameA, textFrameB) {
            var boundsA = getTextBounds(textFrameA);
            var boundsB = getTextBounds(textFrameB);
            if (!boundsA || !boundsB) return 0;

            var topA = boundsA[1];
            var topB = boundsB[1];
            if (Math.abs(topA - topB) > 0.5) return topB - topA;

            var leftA = boundsA[0];
            var leftB = boundsB[0];
            return leftA - leftB;
        });
    }

    /**
     * サンプル文字列を1行に整え、16文字を超える分は「…」で省略する
     * @param {string|null} textContent - 元の文字列
     * @returns {string} 整えた文字列
     */
    function normalizeSampleText(textContent) {
        if (textContent === null || typeof textContent === "undefined") return "";
        var sampleText = String(textContent).replace(/[\r\n\t]+/g, " ").replace(/^\s+|\s+$/g, "");
        if (sampleText.length > 16) sampleText = sampleText.substring(0, 16) + "...";
        return sampleText;
    }

    /**
     * 列ごとの初期配置を判定する（数字が文字列以上に多い列は右、それ以外は左）
     * @param {TextFrame[][]} textFramesByColumn - 列ごとのテキスト
     * @param {number} columnCount - 列の数
     * @returns {string[]} 列ごとの "left" / "right"
     */
    function getDefaultColumnAlignments(textFramesByColumn, columnCount) {
        var columnAlignments = [];
        for (var columnIndex = 0; columnIndex < columnCount; columnIndex++) {
            var columnTextFrames = textFramesByColumn[columnIndex] || [];
            var numericCount = 0;
            var textCount = 0;
            for (var textIndex = 0; textIndex < columnTextFrames.length; textIndex++) {
                var textContents = readTextContents(columnTextFrames[textIndex]);
                if (isRightAlignNumericText(textContents)) {
                    numericCount++;
                } else if (normalizeSampleText(textContents) !== "") {
                    textCount++;
                }
            }
            columnAlignments.push(numericCount > 0 && numericCount >= textCount ? "right" : "left");
        }
        return columnAlignments;
    }

    /**
     * 列ごとの配置ダイアログに1列分の行を追加する
     * @param {Panel} rowsPanel - 追加先のパネル
     * @param {string} columnLabelText - 列番号の表示
     * @param {number} columnLabelChars - 列番号欄の幅（文字数）
     * @param {string} sampleLabelText - サンプルの表示
     * @returns {{left: RadioButton, center: RadioButton, right: RadioButton}} 左・中央・右のラジオ
     */
    function addColumnAlignmentRow(rowsPanel, columnLabelText, columnLabelChars, sampleLabelText) {
        var columnRow = rowsPanel.add("group");
        columnRow.orientation = "row";
        columnRow.alignChildren = "center";

        var columnLabel = columnRow.add("statictext", undefined, columnLabelText);
        columnLabel.characters = columnLabelChars;

        var leftRadio = addOptionRadio(columnRow, "radio.alignLeft", "tooltip.columnAlignment");
        var centerRadio = addOptionRadio(columnRow, "radio.alignCenter", "tooltip.columnAlignment");
        var rightRadio = addOptionRadio(columnRow, "radio.alignRight", "tooltip.columnAlignment");

        var sampleLabel = columnRow.add("statictext", undefined, sampleLabelText);
        sampleLabel.characters = SAMPLE_LABEL_CHARS;

        return { left: leftRadio, center: centerRadio, right: rightRadio };
    }

    /**
     * 列ごとの配置ダイアログを表示する
     * @param {string[]} columnSamples - 列ごとのサンプル文字列
     * @param {string[]} initialAlignments - 列ごとの初期配置
     * @returns {string[]|null} 列ごとの "left" / "center" / "right"。キャンセルなら null
     */
    function showColumnAlignmentDialog(columnSamples, initialAlignments) {
        var columnDialog = new Window('dialog', getLabel("dialog.columnAlignmentTitle"));
        setupWindow(columnDialog);

        var rowsPanel = columnDialog.add("panel", undefined, getLabel("dialog.columnAlignmentTitle"));
        setupPanel(rowsPanel, 6);
        rowsPanel.alignChildren = "fill";

        var columnLabelTexts = [];
        var sampleLabelTexts = [];
        var columnLabelChars = 0;
        for (var labelIndex = 0; labelIndex < columnSamples.length; labelIndex++) {
            var columnLabelText = getColumnAlignmentColumnLabel(labelIndex);
            var rawSample = columnSamples[labelIndex] || "";
            columnLabelTexts.push(columnLabelText);
            sampleLabelTexts.push(rawSample.replace(/^[\(（]/, "").replace(/[\)）]$/, ""));
            if (columnLabelText.length > columnLabelChars) columnLabelChars = columnLabelText.length;
        }
        if (columnLabelChars < 4) columnLabelChars = 4;

        var radioRows = [];
        for (var columnIndex = 0; columnIndex < columnSamples.length; columnIndex++) {
            radioRows.push(addColumnAlignmentRow(rowsPanel, columnLabelTexts[columnIndex], columnLabelChars, sampleLabelTexts[columnIndex]));
            setColumnAlignmentRadioValue(radioRows[columnIndex], initialAlignments[columnIndex] || "left");
        }

        var buttonRow = addButtonRow(columnDialog);

        // 左：自動判定 / Left: Auto
        var btnAuto = buttonRow.leftGroup.add("button", undefined, getLabel("button.autoAlignment"));
        btnAuto.helpTip = getLabel("tooltip.autoAlignment");

        // 右：キャンセル / OK / Right: Cancel / OK
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });

        btnAuto.onClick = function () {
            for (var i = 0; i < radioRows.length; i++) {
                setColumnAlignmentRadioValue(radioRows[i], initialAlignments[i] || "left");
            }
        };

        var selectedAlignments = null;
        btnOK.onClick = function () {
            selectedAlignments = [];
            for (var rowIndex = 0; rowIndex < radioRows.length; rowIndex++) {
                selectedAlignments.push(getColumnAlignmentRadioValue(radioRows[rowIndex]));
            }
            columnDialog.close();
        };
        btnCancel.onClick = function () {
            selectedAlignments = null;
            columnDialog.close();
        };

        alignRightOnlyButtonRow(buttonRow);
        addVersionFooter(columnDialog);
        prepareDialogWindow(columnDialog, SCRIPT_NAME + "_columnAlignment");
        columnDialog.show();
        return selectedAlignments;
    }

    /**
     * 列番号の表示を返す（日本語は「1列目」、英語は「Column 1」）
     * @param {number} columnIndex - 列の番号（0 始まり）
     * @returns {string} 列番号の表示
     */
    function getColumnAlignmentColumnLabel(columnIndex) {
        if (uiLang === "ja") {
            return String(columnIndex + 1) + getLabel("columnRow.columnNumber");
        }
        return getLabel("columnRow.columnNumber") + " " + String(columnIndex + 1);
    }

    /**
     * 配置のラジオを指定の値にする
     * @param {{left: RadioButton, center: RadioButton, right: RadioButton}} radioRow - 1列分のラジオ
     * @param {string} alignment - "left" / "center" / "right"
     * @returns {void}
     */
    function setColumnAlignmentRadioValue(radioRow, alignment) {
        radioRow.left.value = alignment === "left";
        radioRow.center.value = alignment === "center";
        radioRow.right.value = alignment === "right";
    }

    /**
     * 配置のラジオの値を読む
     * @param {{left: RadioButton, center: RadioButton, right: RadioButton}} radioRow - 1列分のラジオ
     * @returns {string} "left" / "center" / "right"
     */
    function getColumnAlignmentRadioValue(radioRow) {
        if (radioRow.center.value) return "center";
        if (radioRow.right.value) return "right";
        return "left";
    }

    /**
     * 昇順の座標の中で、値が入る区間の番号を返す
     * @param {number} value - 調べる値
     * @param {number[]} sortedPositions - 昇順の座標
     * @returns {number} 区間の番号。どこにも入らなければ -1
     */
    function findGridIntervalIndex(value, sortedPositions) {
        if (!sortedPositions || sortedPositions.length < 2) return -1;
        for (var positionIndex = 0; positionIndex < sortedPositions.length - 1; positionIndex++) {
            if (value >= sortedPositions[positionIndex] && value <= sortedPositions[positionIndex + 1]) {
                return positionIndex;
            }
        }
        return -1;
    }

    /**
     * テキストの中心座標を返す
     * @param {TextFrame} textFrame - 対象のテキスト
     * @returns {{x: number, y: number}|null} 中心座標。境界を読めなければ null
     */
    function getTextCenter(textFrame) {
        var textBounds = getTextBounds(textFrame);
        if (!textBounds) return null;
        return {
            x: (textBounds[0] + textBounds[2]) / 2,
            y: (textBounds[1] + textBounds[3]) / 2
        };
    }

    /**
     * テキストの境界を返す（visibleBounds、読めなければ geometricBounds）
     * @param {TextFrame} textFrame - 対象のテキスト
     * @returns {number[]|null} [left, top, right, bottom]。どちらも読めなければ null
     */
    function getTextBounds(textFrame) {
        try {
            return textFrame.visibleBounds;
        } catch (e) {
            try {
                return textFrame.geometricBounds;
            } catch (e2) {
                return null;
            }
        }
    }

    /**
     * テキストの右端を返す
     * @param {TextFrame} textFrame - 対象のテキスト
     * @returns {number|null} 右端の X。境界を読めなければ null
     */
    function getTextRight(textFrame) {
        var textBounds = getTextBounds(textFrame);
        return textBounds ? textBounds[2] : null;
    }

    /**
     * 列の端からテキストまでの余白を返す（最頻の文字サイズの 35%、求められなければ 2pt）
     * @param {Document} doc - 対象のドキュメント
     * @returns {number} 余白（pt）
     */
    function getTextAlignmentPadding(doc) {
        var modeTextSize = getModeTextSize(doc);
        if (modeTextSize && modeTextSize > 0) return modeTextSize * 0.35;
        return 2;
    }

    /**
     * 列ごとの配置をテキストに適用する
     * @param {TextFrame[][]} textFramesByColumn - 列ごとのテキスト
     * @param {{xPositions: number[], yPositions: number[]}} grid - 罫線の格子
     * @param {string[]} columnAlignments - 列ごとの配置
     * @param {number} padding - 列の端からの余白（pt）
     * @returns {void}
     */
    function applyColumnTextAlignments(textFramesByColumn, grid, columnAlignments, padding) {
        for (var columnIndex = 0; columnIndex < columnAlignments.length; columnIndex++) {
            var columnTextFrames = textFramesByColumn[columnIndex] || [];
            for (var textIndex = 0; textIndex < columnTextFrames.length; textIndex++) {
                alignTextFrameToGridColumn(columnTextFrames[textIndex], grid, columnIndex, columnAlignments[columnIndex], padding);
            }
        }
    }

    /**
     * テキストを列内の指定位置（左・中央・右）に置く
     * @param {TextFrame} textFrame - 対象のテキスト
     * @param {{xPositions: number[]}} grid - 罫線の格子
     * @param {number} columnIndex - 列の番号
     * @param {string} alignment - "left" / "center" / "right"
     * @param {number} padding - 列の端からの余白（pt）
     * @returns {void}
     */
    function alignTextFrameToGridColumn(textFrame, grid, columnIndex, alignment, padding) {
        if (columnIndex < 0 || columnIndex >= grid.xPositions.length - 1) return;

        var columnLeft = grid.xPositions[columnIndex];
        var columnRight = grid.xPositions[columnIndex + 1];
        if (alignment === "right") {
            alignToRightEdge(textFrame, columnRight - padding);
        } else if (alignment === "center") {
            alignToCenterX(textFrame, (columnLeft + columnRight) / 2);
        } else {
            alignToLeftEdge(textFrame, columnLeft + padding);
        }
    }

    /**
     * 行揃えを設定してから、境界の基準位置が targetX に来るよう横に動かす
     * @param {TextFrame} textFrame - 対象のテキスト
     * @param {string} justificationName - Justification の名前（"LEFT" / "CENTER" / "RIGHT"）
     * @param {Function} measureX - 境界から基準位置の X を求める関数
     * @param {number} targetX - 基準位置を合わせる X
     * @returns {void}
     */
    function alignTextFrameHorizontally(textFrame, justificationName, measureX, targetX) {
        if (!getTextBounds(textFrame)) return;

        safeCall(function () {
            textFrame.textRange.paragraphAttributes.justification = Justification[justificationName];
        });

        var textBounds = getTextBounds(textFrame);
        if (!textBounds) return;
        var dx = targetX - measureX(textBounds);
        if (Math.abs(dx) > 0.001) {
            safeCall(function () { textFrame.translate(dx, 0); });
        }
    }

    /**
     * 左揃えにして左端を合わせる
     * @param {TextFrame} textFrame - 対象のテキスト
     * @param {number} targetLeft - 左端の X
     * @returns {void}
     */
    function alignToLeftEdge(textFrame, targetLeft) {
        alignTextFrameHorizontally(textFrame, "LEFT", function (textBounds) { return textBounds[0]; }, targetLeft);
    }

    /**
     * 中央揃えにして中心を合わせる
     * @param {TextFrame} textFrame - 対象のテキスト
     * @param {number} targetCenterX - 中心の X
     * @returns {void}
     */
    function alignToCenterX(textFrame, targetCenterX) {
        alignTextFrameHorizontally(textFrame, "CENTER", function (textBounds) { return (textBounds[0] + textBounds[2]) / 2; }, targetCenterX);
    }

    /**
     * 右揃えにして右端を合わせる
     * @param {TextFrame} textFrame - 対象のテキスト
     * @param {number} targetRight - 右端の X
     * @returns {void}
     */
    function alignToRightEdge(textFrame, targetRight) {
        alignTextFrameHorizontally(textFrame, "RIGHT", function (textBounds) { return textBounds[2]; }, targetRight);
    }

    /**
     * 罫線の格子が作れないときの代わり：右端の近い数字テキストを列とみなし、列内の最も右に揃える
     * @param {TextFrame[]} numericTextFrames - 数字のテキスト
     * @returns {void}
     */
    function alignNumericTextFramesRightByColumns(numericTextFrames) {
        var rightEdgeColumns = [];
        var columnTolerance = 10;

        for (var textIndex = 0; textIndex < numericTextFrames.length; textIndex++) {
            var textFrame = numericTextFrames[textIndex];
            var textRight = getTextRight(textFrame);
            if (textRight === null) continue;

            var isAssigned = false;
            for (var columnIndex = 0; columnIndex < rightEdgeColumns.length; columnIndex++) {
                if (Math.abs(rightEdgeColumns[columnIndex].x - textRight) < columnTolerance) {
                    rightEdgeColumns[columnIndex].items.push(textFrame);
                    rightEdgeColumns[columnIndex].x = (rightEdgeColumns[columnIndex].x + textRight) / 2;
                    isAssigned = true;
                    break;
                }
            }

            if (!isAssigned) {
                rightEdgeColumns.push({ x: textRight, items: [textFrame] });
            }
        }

        for (var rightColumnIndex = 0; rightColumnIndex < rightEdgeColumns.length; rightColumnIndex++) {
            var columnTextFrames = rightEdgeColumns[rightColumnIndex].items;
            var maxRight = null;
            for (var measureIndex = 0; measureIndex < columnTextFrames.length; measureIndex++) {
                var itemRight = getTextRight(columnTextFrames[measureIndex]);
                if (itemRight === null) continue;
                if (maxRight === null || itemRight > maxRight) maxRight = itemRight;
            }
            if (maxRight === null) continue;
            for (var alignIndex = 0; alignIndex < columnTextFrames.length; alignIndex++) {
                alignToRightEdge(columnTextFrames[alignIndex], maxRight);
            }
        }
    }

    /**
     * 右揃えにする数字かどうかを判定する（空白・円記号・桁区切り・全角マイナス・▲を除いて数値になるもの）
     * @param {string|null} textContent - 文字列
     * @returns {boolean} 数字なら true
     */
    function isRightAlignNumericText(textContent) {
        if (textContent === null || typeof textContent === "undefined") return false;
        var normalizedText = String(textContent)
            .replace(/[\r\n\t ]+/g, "")
            .replace(/[￥¥]/g, "")
            .replace(/,/g, "")
            .replace(/，/g, "")
            .replace(/−/g, "-")
            .replace(/－/g, "-")
            .replace(/―/g, "-")
            .replace(/▲/g, "-");

        if (normalizedText === "") return false;
        return /^-?\d+(\.\d+)?$/.test(normalizedText);
    }

    // =========================================
    // テキストの色とレイヤー / Text color and layers
    // =========================================

    /**
     * すべてのテキストの文字色を K100 にする
     * @param {Document} doc - 対象のドキュメント
     * @returns {void}
     */
    function applyK100ToAllTexts(doc) {
        var blackColor = getK100Black();
        for (var textFrameIndex = 0; textFrameIndex < doc.textFrames.length; textFrameIndex++) {
            var textFrame = doc.textFrames[textFrameIndex];
            /* 色を変えられないテキストは飛ばす / skip text that cannot be recolored */
            try {
                textFrame.textRange.characterAttributes.fillColor = blackColor;
            } catch (e) { }
        }
    }

    /**
     * すべてのテキストを指定のレイヤーへ移す（レイヤーが無ければ作り、ロック解除・表示にする）
     * @param {Document} doc - 対象のドキュメント
     * @param {string} layerName - 移動先のレイヤー名
     * @returns {void}
     */
    function moveTextsToLayer(doc, layerName) {
        var targetLayer = findOrCreateLayer(doc, layerName);
        if (targetLayer.locked) targetLayer.locked = false;
        if (!targetLayer.visible) targetLayer.visible = true;

        var textFrames = [];
        for (var textFrameIndex = 0; textFrameIndex < doc.textFrames.length; textFrameIndex++) {
            textFrames.push(doc.textFrames[textFrameIndex]);
        }
        for (var moveIndex = 0; moveIndex < textFrames.length; moveIndex++) {
            var textFrame = textFrames[moveIndex];
            if (textFrame.parent === targetLayer) continue;
            safeCall(function () { textFrame.move(targetLayer, ElementPlacement.PLACEATBEGINNING); });
        }
    }

    /**
     * グループを解除する（中身を親の末尾へ移してからグループを削除）
     * @param {GroupItem} groupItem - 解除するグループ
     * @returns {void}
     */
    function ungroup(groupItem) {
        var parentContainer = groupItem.parent;
        while (groupItem.pageItems.length > 0) {
            groupItem.pageItems[0].move(parentContainer, ElementPlacement.PLACEATEND);
        }
        groupItem.remove();
    }

    /**
     * K100 の CMYK カラーを作る
     * @returns {CMYKColor} K100 の色
     */
    function getK100Black() {
        var cmykColor = new CMYKColor();
        cmykColor.cyan = 0;
        cmykColor.magenta = 0;
        cmykColor.yellow = 0;
        cmykColor.black = 100;
        return cmykColor;
    }

    // =========================================
    // 罫線の中心線化と配置 / Rule centerlines and placement
    // =========================================

    /**
     * 対象レイヤーの細長い長方形を中心線に置き換える
     * @param {Document} doc - 対象のドキュメント
     * @param {string[]} excludeLayerNames - 除外するレイヤー名
     * @returns {PathItem[]} 作成した中心線
     */
    function convertRectanglesToCenterLines(doc, excludeLayerNames) {
        var rectangleItems = [];
        var targetLayers = getTargetLayers(doc, excludeLayerNames);
        for (var layerIndex = 0; layerIndex < targetLayers.length; layerIndex++) {
            collectRectsForCenterline(targetLayers[layerIndex].pageItems, rectangleItems);
        }
        var centerLineItems = [];
        for (var rectangleIndex = 0; rectangleIndex < rectangleItems.length; rectangleIndex++) {
            /* 変換できない長方形は残す / leave rectangles that cannot be converted */
            try {
                var centerLine = convertRectToCenterLine(rectangleItems[rectangleIndex]);
                if (centerLine) centerLineItems.push(centerLine);
            } catch (e) { }
        }
        return centerLineItems;
    }

    /*
     目的:
     Excel由来の罫線は位置や本数が不揃いで、セルグリッドとして扱いにくい。
     この関数は線を水平／垂直に分類し、外接範囲から行列グリッドを再構築するための入口。
     配置モードに応じて、均等配置・結合セル対応・列幅保持のいずれかを適用する。

     Purpose:
     Lines imported from Excel are often inconsistent in position and count.
     This function classifies lines into horizontal/vertical and rebuilds a grid
     from their bounds, then delegates to a specific placement strategy.
    */
    /**
     * 配置モードに応じて罫線を並べ直す
     * @param {PathItem[]} lines - 2点の罫線
     * @param {string} placementMode - "forced" / "merged" / "keepColumnWidths"
     * @param {Object|null} outerBounds - 元の選択範囲の外形（left / top / right / bottom）
     * @returns {void}
     */
    function applyPlacementMode(lines, placementMode, outerBounds) {
        if (!lines || lines.length === 0) return;

        var horizontalLines = [];
        var verticalLines = [];
        for (var lineIndex = 0; lineIndex < lines.length; lineIndex++) {
            var lineInfo = getLineInfo(lines[lineIndex]);
            if (!lineInfo) continue;
            if (lineInfo.orient === "h") {
                horizontalLines.push({ path: lines[lineIndex], y: lineInfo.coord, minX: lineInfo.minSpan, maxX: lineInfo.maxSpan });
            } else {
                verticalLines.push({ path: lines[lineIndex], x: lineInfo.coord, minY: lineInfo.minSpan, maxY: lineInfo.maxSpan });
            }
        }
        if (horizontalLines.length === 0 || verticalLines.length === 0) return;

        var xRange = getValueRange(verticalLines, "x");
        var yRange = getValueRange(horizontalLines, "y");
        var lineBounds = { minX: xRange.min, maxX: xRange.max, minY: yRange.min, maxY: yRange.max };

        // 外周に罫線がない辺は、表全体の外形（セル背景＋罫線の合算バウンズ）まで拡張
        // For edges without rules, expand bounds to the full table outline (cell backgrounds + rules)
        if (outerBounds) {
            var edgeTolerance = 0.5;
            if (outerBounds.left < lineBounds.minX - edgeTolerance) lineBounds.minX = outerBounds.left;
            if (outerBounds.right > lineBounds.maxX + edgeTolerance) lineBounds.maxX = outerBounds.right;
            if (outerBounds.bottom < lineBounds.minY - edgeTolerance) lineBounds.minY = outerBounds.bottom;
            if (outerBounds.top > lineBounds.maxY + edgeTolerance) lineBounds.maxY = outerBounds.top;
        }

        if (placementMode === "forced") {
            alignLines(horizontalLines, verticalLines, lineBounds, true);
        } else if (placementMode === "merged") {
            alignLinesWithMergedCells(horizontalLines, verticalLines, lineBounds);
        } else if (placementMode === "keepColumnWidths") {
            alignLines(horizontalLines, verticalLines, lineBounds, false);
        }
    }

    /**
     * 線の記録から、指定プロパティの最小値と最大値を求める
     * @param {Object[]} lines - 線の記録（1本以上）
     * @param {string} propertyName - 調べるプロパティ名（x / y）
     * @returns {{min: number, max: number}} 最小値と最大値
     */
    function getValueRange(lines, propertyName) {
        var minValue = lines[0][propertyName];
        var maxValue = lines[0][propertyName];
        for (var lineIndex = 1; lineIndex < lines.length; lineIndex++) {
            if (lines[lineIndex][propertyName] < minValue) minValue = lines[lineIndex][propertyName];
            if (lines[lineIndex][propertyName] > maxValue) maxValue = lines[lineIndex][propertyName];
        }
        return { min: minValue, max: maxValue };
    }

    /**
     * 罫線を揃える：水平線は常に Y を等分。垂直線は evenColumns=true で X も等分、false で元の X を保持
     * @param {Object[]} horizontalLines - 水平線の記録
     * @param {Object[]} verticalLines - 垂直線の記録
     * @param {{minX: number, maxX: number, minY: number, maxY: number}} lineBounds - 表の外形
     * @param {boolean} evenColumns - 列も等分するかどうか
     * @returns {void}
     */
    function alignLines(horizontalLines, verticalLines, lineBounds, evenColumns) {
        var horizontalYPositions = distributePositions(horizontalLines, "y", lineBounds.minY, lineBounds.maxY);
        var verticalXPositions = evenColumns
            ? distributePositions(verticalLines, "x", lineBounds.minX, lineBounds.maxX)
            : null;

        var topY = Math.max(lineBounds.minY, lineBounds.maxY);
        var bottomY = Math.min(lineBounds.minY, lineBounds.maxY);

        for (var horizontalIndex = 0; horizontalIndex < horizontalLines.length; horizontalIndex++) {
            setLineEndpointsSafe(horizontalLines[horizontalIndex].path,
                [lineBounds.minX, horizontalYPositions[horizontalIndex]],
                [lineBounds.maxX, horizontalYPositions[horizontalIndex]]);
        }
        for (var verticalIndex = 0; verticalIndex < verticalLines.length; verticalIndex++) {
            var lineX = verticalXPositions ? verticalXPositions[verticalIndex] : verticalLines[verticalIndex].x;
            setLineEndpointsSafe(verticalLines[verticalIndex].path, [lineX, topY], [lineX, bottomY]);
        }
    }

    /**
     * 線を minValue..maxValue で等分した位置を返す（線は昇順に並べ替える）。1本以下なら元の値を返す
     * @param {Object[]} lines - 線の記録（その場で並べ替える）
     * @param {string} propertyName - 位置のプロパティ名
     * @param {number} minValue - 最小値
     * @param {number} maxValue - 最大値
     * @returns {number[]} 新しい位置
     */
    function distributePositions(lines, propertyName, minValue, maxValue) {
        var positions = [];
        if (lines.length >= 2) {
            lines.sort(function (lineA, lineB) { return lineA[propertyName] - lineB[propertyName]; });
            var step = (maxValue - minValue) / (lines.length - 1);
            for (var i = 0; i < lines.length; i++) {
                positions.push(minValue + step * i);
            }
        } else {
            for (var j = 0; j < lines.length; j++) {
                positions.push(lines[j][propertyName]);
            }
        }
        return positions;
    }

    /**
     * 2点の線の両端を設定する（方向ハンドルもアンカーに揃える。失敗しても続行）
     * @param {PathItem} linePath - 2点の線
     * @param {number[]} startPoint - 始点 [x, y]
     * @param {number[]} endPoint - 終点 [x, y]
     * @returns {void}
     */
    function setLineEndpointsSafe(linePath, startPoint, endPoint) {
        safeCall(function () {
            linePath.pathPoints[0].anchor = startPoint;
            linePath.pathPoints[0].leftDirection = startPoint;
            linePath.pathPoints[0].rightDirection = startPoint;
            linePath.pathPoints[1].anchor = endPoint;
            linePath.pathPoints[1].leftDirection = endPoint;
            linePath.pathPoints[1].rightDirection = endPoint;
        });
    }

    /*
     目的:
     結合セルがある表では、単純な等間隔配置では列境界と一致しない。
     近接座標で線をグルーピングし、実際の列／行境界にスナップさせることで、
     結合セルを壊さずにグリッドを再構築する。

     Purpose:
     With merged cells, uniform spacing breaks true column boundaries.
     This groups lines by nearby coordinates and snaps them to detected
     row/column edges, preserving merged-cell structure.
    */
    /**
     * 結合セルに対応して罫線を揃える（同じ座標の線を1行／1列とし、両端は最寄りの交点に合わせる）
     * @param {Object[]} horizontalLines - 水平線の記録
     * @param {Object[]} verticalLines - 垂直線の記録
     * @param {{minX: number, maxX: number, minY: number, maxY: number}} lineBounds - 表の外形
     * @returns {void}
     */
    function alignLinesWithMergedCells(horizontalLines, verticalLines, lineBounds) {
        var coordinateTolerance = 5.0;
        var horizontalGroups = groupLinesByCoordinate(horizontalLines, "y", coordinateTolerance);
        var verticalGroups = groupLinesByCoordinate(verticalLines, "x", coordinateTolerance);

        var horizontalYPositions = distributePositions(horizontalGroups, "coord", lineBounds.minY, lineBounds.maxY);
        var verticalXPositions = distributePositions(verticalGroups, "coord", lineBounds.minX, lineBounds.maxX);

        for (var rowGroupIndex = 0; rowGroupIndex < horizontalGroups.length; rowGroupIndex++) {
            var rowY = horizontalYPositions[rowGroupIndex];
            var rowLines = horizontalGroups[rowGroupIndex].lines;
            for (var rowLineIndex = 0; rowLineIndex < rowLines.length; rowLineIndex++) {
                var horizontalLine = rowLines[rowLineIndex];
                var leftColumnIndex = findClosestIndexByProperty(horizontalLine.minX, verticalGroups, "coord");
                var rightColumnIndex = findClosestIndexByProperty(horizontalLine.maxX, verticalGroups, "coord");
                setLineEndpointsSafe(horizontalLine.path, [verticalXPositions[leftColumnIndex], rowY], [verticalXPositions[rightColumnIndex], rowY]);
            }
        }
        for (var columnGroupIndex = 0; columnGroupIndex < verticalGroups.length; columnGroupIndex++) {
            var columnX = verticalXPositions[columnGroupIndex];
            var columnLines = verticalGroups[columnGroupIndex].lines;
            for (var columnLineIndex = 0; columnLineIndex < columnLines.length; columnLineIndex++) {
                var verticalLine = columnLines[columnLineIndex];
                var topRowIndex = findClosestIndexByProperty(verticalLine.maxY, horizontalGroups, "coord");
                var bottomRowIndex = findClosestIndexByProperty(verticalLine.minY, horizontalGroups, "coord");
                setLineEndpointsSafe(verticalLine.path, [columnX, horizontalYPositions[topRowIndex]], [columnX, horizontalYPositions[bottomRowIndex]]);
            }
        }
    }

    /**
     * 線を座標の近さでグループにまとめる（昇順、coord はグループ内の平均）
     * @param {Object[]} lines - 線の記録
     * @param {string} propertyName - まとめる基準のプロパティ名（x / y）
     * @param {number} tolerance - 同じ座標とみなす差
     * @returns {{coord: number, lines: Object[]}[]} 座標ごとのグループ
     */
    function groupLinesByCoordinate(lines, propertyName, tolerance) {
        var sortedLines = lines.slice();
        sortedLines.sort(function (lineA, lineB) { return lineA[propertyName] - lineB[propertyName]; });
        var coordinateGroups = [];
        for (var i = 0; i < sortedLines.length; i++) {
            var currentLine = sortedLines[i];
            var currentCoordinate = currentLine[propertyName];
            if (coordinateGroups.length === 0 || Math.abs(currentCoordinate - coordinateGroups[coordinateGroups.length - 1].coord) > tolerance) {
                coordinateGroups.push({ coord: currentCoordinate, lines: [currentLine] });
            } else {
                var lastGroup = coordinateGroups[coordinateGroups.length - 1];
                lastGroup.lines.push(currentLine);
                var coordinateSum = 0;
                for (var k = 0; k < lastGroup.lines.length; k++) coordinateSum += lastGroup.lines[k][propertyName];
                lastGroup.coord = coordinateSum / lastGroup.lines.length;
            }
        }
        return coordinateGroups;
    }

    /**
     * 指定プロパティが targetValue に最も近い要素のインデックスを返す
     * @param {number} targetValue - 基準の値
     * @param {Object[]} items - 候補（1件以上）
     * @param {string} propertyName - 比べるプロパティ名
     * @returns {number} 最も近い要素のインデックス
     */
    function findClosestIndexByProperty(targetValue, items, propertyName) {
        var closestIndex = 0;
        var closestDistance = Math.abs(targetValue - items[0][propertyName]);
        for (var i = 1; i < items.length; i++) {
            var currentDistance = Math.abs(targetValue - items[i][propertyName]);
            if (currentDistance < closestDistance) {
                closestIndex = i;
                closestDistance = currentDistance;
            }
        }
        return closestIndex;
    }

    /**
     * 同じ向き・同じ座標（0.5pt 以内）で重なる線を1本にまとめる（長さは和集合）
     * @param {PathItem[]} lines - 線
     * @returns {PathItem[]} まとめた後の線
     */
    function dedupeOverlappingLines(lines) {
        if (!lines || lines.length < 2) return lines || [];
        var coordinateTolerance = 0.5;
        var lineGroups = [];

        for (var i = 0; i < lines.length; i++) {
            var lineInfo = getLineInfo(lines[i]);
            if (!lineInfo) {
                lineGroups.push({ orient: null, coord: 0, items: [{ path: lines[i], minSpan: 0, maxSpan: 0 }] });
                continue;
            }
            var matchedGroup = null;
            for (var groupIndex = 0; groupIndex < lineGroups.length; groupIndex++) {
                var candidateGroup = lineGroups[groupIndex];
                if (candidateGroup.orient !== lineInfo.orient) continue;
                if (Math.abs(candidateGroup.coord - lineInfo.coord) > coordinateTolerance) continue;
                matchedGroup = candidateGroup;
                break;
            }
            var groupEntry = { path: lines[i], minSpan: lineInfo.minSpan, maxSpan: lineInfo.maxSpan };
            if (matchedGroup) {
                matchedGroup.items.push(groupEntry);
            } else {
                lineGroups.push({ orient: lineInfo.orient, coord: lineInfo.coord, items: [groupEntry] });
            }
        }

        var keptLines = [];
        for (var keptIndex = 0; keptIndex < lineGroups.length; keptIndex++) {
            var lineGroup = lineGroups[keptIndex];
            if (lineGroup.items.length === 1 || lineGroup.orient === null) {
                keptLines.push(lineGroup.items[0].path);
                continue;
            }
            var unionMin = lineGroup.items[0].minSpan;
            var unionMax = lineGroup.items[0].maxSpan;
            for (var itemIndex = 1; itemIndex < lineGroup.items.length; itemIndex++) {
                if (lineGroup.items[itemIndex].minSpan < unionMin) unionMin = lineGroup.items[itemIndex].minSpan;
                if (lineGroup.items[itemIndex].maxSpan > unionMax) unionMax = lineGroup.items[itemIndex].maxSpan;
            }
            var keeperPath = lineGroup.items[0].path;
            if (lineGroup.orient === "h") {
                setLineEndpointsSafe(keeperPath, [unionMin, lineGroup.coord], [unionMax, lineGroup.coord]);
            } else {
                setLineEndpointsSafe(keeperPath, [lineGroup.coord, unionMax], [lineGroup.coord, unionMin]);
            }
            for (var removeIndex = 1; removeIndex < lineGroup.items.length; removeIndex++) {
                var duplicatePath = lineGroup.items[removeIndex].path;
                safeCall(function () { duplicatePath.remove(); });
            }
            keptLines.push(keeperPath);
        }
        return keptLines;
    }

    /**
     * 2点の線の向きと位置を返す
     * @param {PathItem} linePath - 線
     * @returns {{orient: string, coord: number, minSpan: number, maxSpan: number}|null} 水平（"h"）なら coord は Y、垂直（"v"）なら X。2点の線でなければ null
     */
    function getLineInfo(linePath) {
        /* 点を読めない線は null / null when the points cannot be read */
        try {
            if (!linePath.pathPoints || linePath.pathPoints.length !== 2) return null;
            var startAnchor = linePath.pathPoints[0].anchor;
            var endAnchor = linePath.pathPoints[1].anchor;
            var horizontalDistance = Math.abs(startAnchor[0] - endAnchor[0]);
            var verticalDistance = Math.abs(startAnchor[1] - endAnchor[1]);
            if (horizontalDistance >= verticalDistance) {
                return {
                    orient: "h",
                    coord: (startAnchor[1] + endAnchor[1]) / 2,
                    minSpan: Math.min(startAnchor[0], endAnchor[0]),
                    maxSpan: Math.max(startAnchor[0], endAnchor[0])
                };
            }
            return {
                orient: "v",
                coord: (startAnchor[0] + endAnchor[0]) / 2,
                minSpan: Math.min(startAnchor[1], endAnchor[1]),
                maxSpan: Math.max(startAnchor[1], endAnchor[1])
            };
        } catch (e) { return null; }
    }

    /**
     * 外周4本の線を1つの長方形に置き換える
     * @param {PathItem[]} lines - 罫線
     * @returns {PathItem[]} 外周の線を除き、長方形を加えた罫線（置き換えられなければ lines のまま）
     */
    function convertOuterFrameToRectangle(lines) {
        if (!lines || lines.length < 4) return lines || [];

        var horizontalLines = [];
        var verticalLines = [];
        for (var lineIndex = 0; lineIndex < lines.length; lineIndex++) {
            var lineInfo = getLineInfo(lines[lineIndex]);
            if (!lineInfo) continue;
            if (lineInfo.orient === "h") {
                horizontalLines.push({ path: lines[lineIndex], y: lineInfo.coord });
            } else {
                verticalLines.push({ path: lines[lineIndex], x: lineInfo.coord });
            }
        }
        if (horizontalLines.length < 2 || verticalLines.length < 2) return lines;

        var topLine = horizontalLines[0], bottomLine = horizontalLines[0];
        for (var horizontalIndex = 1; horizontalIndex < horizontalLines.length; horizontalIndex++) {
            if (horizontalLines[horizontalIndex].y > topLine.y) topLine = horizontalLines[horizontalIndex];
            if (horizontalLines[horizontalIndex].y < bottomLine.y) bottomLine = horizontalLines[horizontalIndex];
        }
        var leftLine = verticalLines[0], rightLine = verticalLines[0];
        for (var verticalIndex = 1; verticalIndex < verticalLines.length; verticalIndex++) {
            if (verticalLines[verticalIndex].x < leftLine.x) leftLine = verticalLines[verticalIndex];
            if (verticalLines[verticalIndex].x > rightLine.x) rightLine = verticalLines[verticalIndex];
        }

        var outerCandidates = [topLine.path, bottomLine.path, leftLine.path, rightLine.path];
        var uniqueOuterLines = [];
        for (var candidateIndex = 0; candidateIndex < outerCandidates.length; candidateIndex++) {
            if (!containsItem(uniqueOuterLines, outerCandidates[candidateIndex])) uniqueOuterLines.push(outerCandidates[candidateIndex]);
        }

        var minX = leftLine.x, maxX = rightLine.x;
        var minY = bottomLine.y, maxY = topLine.y;

        var referencePath = topLine.path;
        var parentContainer = referencePath.parent;
        var rectanglePath;
        /* 長方形を作れなければ何もしない / do nothing when the rectangle cannot be created */
        try {
            rectanglePath = parentContainer.pathItems.rectangle(maxY, minX, maxX - minX, maxY - minY);
        } catch (e) {
            return lines;
        }
        rectanglePath.filled = false;
        rectanglePath.stroked = referencePath.stroked;
        if (referencePath.stroked) {
            safeCall(function () { rectanglePath.strokeColor = referencePath.strokeColor; });
            safeCall(function () { rectanglePath.strokeWidth = referencePath.strokeWidth; });
            safeCall(function () { rectanglePath.strokeCap = referencePath.strokeCap; });
        }
        safeCall(function () { rectanglePath.move(referencePath, ElementPlacement.PLACEAFTER); });

        removeItemsQuietly(uniqueOuterLines, 0);

        var remainingLines = [];
        for (var resultIndex = 0; resultIndex < lines.length; resultIndex++) {
            if (!containsItem(uniqueOuterLines, lines[resultIndex])) remainingLines.push(lines[resultIndex]);
        }
        remainingLines.push(rectanglePath);
        return remainingLines;
    }

    /**
     * 線幅をそろえる（線を有効にする）
     * @param {PageItem[]} items - 対象の線
     * @param {number} widthPt - 線幅（pt）
     * @returns {void}
     */
    function applyUniformStrokeWidth(items, widthPt) {
        if (!items || items.length === 0 || !widthPt || widthPt <= 0) return;
        for (var itemIndex = 0; itemIndex < items.length; itemIndex++) {
            var strokeItem = items[itemIndex];
            safeCall(function () {
                strokeItem.stroked = true;
                strokeItem.strokeWidth = widthPt;
            });
        }
    }

    /**
     * 線の色を K100 にする（線を有効にする）
     * @param {PageItem[]} items - 対象の線
     * @returns {void}
     */
    function applyK100ToLines(items) {
        if (!items || items.length === 0) return;
        var blackColor = getK100Black();
        for (var itemIndex = 0; itemIndex < items.length; itemIndex++) {
            var strokeItem = items[itemIndex];
            safeCall(function () {
                strokeItem.stroked = true;
                strokeItem.strokeColor = blackColor;
            });
        }
    }

    // =========================================
    // セル背景のスナップ / Snapping cell backgrounds
    // =========================================

    /**
     * レイヤー横断で、セル背景（塗りのあるクローズパス）を罫線の中心線にスナップする
     * @param {Document} doc - 対象のドキュメント
     * @param {string[]} excludeLayerNames - 除外するレイヤー名
     * @param {PathItem[]} ruleItems - 罫線
     * @param {Object|null} selectionBounds - 元の選択範囲の外形（これに収まるセル背景だけを対象にする）
     * @returns {number} スナップしたセル背景の数
     */
    function snapCellBackgroundsAcrossLayers(doc, excludeLayerNames, ruleItems, selectionBounds) {
        var ruleCenters = collectRuleCenterPositionsFromItems(ruleItems);
        if (ruleCenters.xPositions.length < 2 || ruleCenters.yPositions.length < 2) return 0;

        var rectangleItems = [];
        var targetLayers = getTargetLayers(doc, excludeLayerNames);
        for (var layerIndex = 0; layerIndex < targetLayers.length; layerIndex++) {
            collectCellBackgroundSnapTargetsInItems(targetLayers[layerIndex].pageItems, rectangleItems);
        }

        // 元の選択範囲外のセル背景は対象外にする
        // Limit cell backgrounds to those inside the original selection bounds
        if (selectionBounds) {
            rectangleItems = filterItemsWithinBounds(rectangleItems, selectionBounds, 1.0);
        }

        if (rectangleItems.length === 0) return 0;

        // 選択範囲の外周に罫線がない辺は、選択範囲の外形を仮想罫線として補う
        // For edges without rules, augment ruleCenters with virtual positions at the selection outline
        var virtualOuterBounds = selectionBounds || null;
        if (!virtualOuterBounds) {
            virtualOuterBounds = computeUnionGeometricBounds(ruleItems);
            virtualOuterBounds = mergeGeometricBounds(virtualOuterBounds, computeUnionGeometricBounds(rectangleItems));
        }
        augmentRuleCentersWithBounds(ruleCenters, virtualOuterBounds, 0.5);

        var snappedCount = 0;
        for (var rectangleIndex = 0; rectangleIndex < rectangleItems.length; rectangleIndex++) {
            /* 読めない・変形できない背景は飛ばす / skip backgrounds that cannot be read or reshaped */
            try {
                var rectangleItem = rectangleItems[rectangleIndex];
                var itemBounds = rectangleItem.geometricBounds;
                var snappedLeft = findNearestValue(itemBounds[0], ruleCenters.xPositions);
                var snappedTop = findNearestValue(itemBounds[1], ruleCenters.yPositions);
                var snappedRight = findNearestValue(itemBounds[2], ruleCenters.xPositions);
                var snappedBottom = findNearestValue(itemBounds[3], ruleCenters.yPositions);
                if (snappedLeft === null || snappedRight === null || snappedTop === null || snappedBottom === null) continue;
                if (snappedLeft >= snappedRight || snappedTop <= snappedBottom) continue;
                if (fitClosedPathToBounds(rectangleItem, snappedLeft, snappedTop, snappedRight, snappedBottom)) {
                    snappedCount++;
                }
            } catch (e) { }
        }
        return snappedCount;
    }

    /**
     * 任意のアンカー数のクローズパスを、目標の範囲へ比例して写す
     * @param {PathItem} pathItem - 対象のパス
     * @param {number} left - 範囲の左端
     * @param {number} top - 範囲の上端
     * @param {number} right - 範囲の右端
     * @param {number} bottom - 範囲の下端
     * @returns {boolean} 変形できたとき true
     */
    function fitClosedPathToBounds(pathItem, left, top, right, bottom) {
        if (!pathItem || !pathItem.pathPoints || pathItem.pathPoints.length < 2) return false;

        var sourceBounds = pathItem.geometricBounds;
        var sourceLeft = sourceBounds[0];
        var sourceTop = sourceBounds[1];
        var sourceWidth = sourceBounds[2] - sourceLeft;
        var sourceHeight = sourceTop - sourceBounds[3];
        var targetWidth = right - left;
        var targetHeight = top - bottom;

        if (sourceWidth <= 0.0001 || sourceHeight <= 0.0001) return false;
        if (targetWidth <= 0.0001 || targetHeight <= 0.0001) return false;

        var scaleX = targetWidth / sourceWidth;
        var scaleY = targetHeight / sourceHeight;

        /**
         * 元の範囲の座標を、目標の範囲の座標に写す
         * @param {number[]} pointArray - [x, y]
         * @returns {number[]} 写した [x, y]
         */
        function mapPoint(pointArray) {
            return [
                left + (pointArray[0] - sourceLeft) * scaleX,
                top - (sourceTop - pointArray[1]) * scaleY
            ];
        }

        /* アンカーの書き込みに失敗したら失敗扱い / treat a failed anchor write as failure */
        try {
            var pathPointList = pathItem.pathPoints;
            for (var i = 0; i < pathPointList.length; i++) {
                var pathPoint = pathPointList[i];
                pathPoint.anchor = mapPoint(pathPoint.anchor);
                pathPoint.leftDirection = mapPoint(pathPoint.leftDirection);
                pathPoint.rightDirection = mapPoint(pathPoint.rightDirection);
            }
        } catch (e) {
            return false;
        }
        return true;
    }

    /**
     * 指定レイヤー直下のグループを解除する（ロック中・非表示のレイヤーは何もしない）
     * @param {Document} doc - 対象のドキュメント
     * @param {string} layerName - レイヤー名
     * @returns {void}
     */
    function ungroupAllInLayer(doc, layerName) {
        for (var layerIndex = 0; layerIndex < doc.layers.length; layerIndex++) {
            var docLayer = doc.layers[layerIndex];
            if (docLayer.name !== layerName) continue;
            if (docLayer.locked || !docLayer.visible) return;
            ungroupGroupItems(docLayer.pageItems);
            break;
        }
    }

    /**
     * 並びの中のグループを後ろから解除する（入れ子のグループは解除しない）
     * @param {PageItem[]} pageItems - 対象の並び
     * @returns {void}
     */
    function ungroupGroupItems(pageItems) {
        for (var i = pageItems.length - 1; i >= 0; i--) {
            var pageItem = pageItems[i];
            /* 解除できないグループは残す / leave groups that cannot be released */
            try {
                if (pageItem.typename === "GroupItem") ungroup(pageItem);
            } catch (e) { }
        }
    }

    /**
     * セル背景としてスナップできるパスを再帰的に集める
     * @param {PageItem[]} pageItems - 走査するアイテム
     * @param {PathItem[]} collectedPathItems - 見つけたパスを追加する配列
     * @returns {void}
     */
    function collectCellBackgroundSnapTargetsInItems(pageItems, collectedPathItems) {
        for (var itemIndex = 0; itemIndex < pageItems.length; itemIndex++) {
            var pageItem = pageItems[itemIndex];
            /* 属性を読めないものは飛ばす / skip items whose properties cannot be read */
            try {
                if (!pageItem || pageItem.locked || pageItem.hidden) continue;
                if (pageItem.typename === "PathItem") {
                    if (isCellBackgroundSnapTarget(pageItem)) collectedPathItems.push(pageItem);
                } else if (pageItem.typename === "GroupItem") {
                    collectCellBackgroundSnapTargetsInItems(pageItem.pageItems, collectedPathItems);
                } else if (pageItem.typename === "CompoundPathItem") {
                    for (var pathIndex = 0; pathIndex < pageItem.pathItems.length; pathIndex++) {
                        var childPathItem = pageItem.pathItems[pathIndex];
                        if (isCellBackgroundSnapTarget(childPathItem)) collectedPathItems.push(childPathItem);
                    }
                }
            } catch (e) { }
        }
    }

    /**
     * セル背景としてスナップできるパス（塗りのあるクローズパスで、マスクではない）かどうか
     * @param {PathItem} pathItem - 判定するパス
     * @returns {boolean} 対象なら true
     */
    function isCellBackgroundSnapTarget(pathItem) {
        if (!pathItem || pathItem.typename !== "PathItem") return false;
        if (!pathItem.closed || pathItem.clipping) return false;
        if (!pathItem.pathPoints || pathItem.pathPoints.length < 2) return false;
        return !!pathItem.filled;
    }

    /**
     * 罫線から中心線の X・Y 座標を集め、近い値をまとめて昇順にする
     * @param {PageItem[]} ruleItems - 罫線
     * @returns {{xPositions: number[], yPositions: number[]}} 縦罫の X と横罫の Y
     */
    function collectRuleCenterPositionsFromItems(ruleItems) {
        var xPositions = [];
        var yPositions = [];
        for (var itemIndex = 0; itemIndex < ruleItems.length; itemIndex++) {
            collectRuleCenterPositionsFromItem(ruleItems[itemIndex], xPositions, yPositions);
        }
        return {
            xPositions: uniqueSortedValues(xPositions, 0.5),
            yPositions: uniqueSortedValues(yPositions, 0.5)
        };
    }

    /**
     * 1つのアイテムから罫線の中心座標を集める（2点の線は中心、4点の長方形は4辺）
     * @param {PageItem} pageItem - 対象のアイテム
     * @param {number[]} xPositions - X 座標を追加する配列
     * @param {number[]} yPositions - Y 座標を追加する配列
     * @returns {void}
     */
    function collectRuleCenterPositionsFromItem(pageItem, xPositions, yPositions) {
        /* 読めないアイテムは飛ばす / skip unreadable items */
        try {
            if (!pageItem || pageItem.locked || pageItem.hidden) return;
            if (pageItem.typename === "PathItem") {
                if (!pageItem.closed) {
                    var lineInfo = getLineInfo(pageItem);
                    if (lineInfo) (lineInfo.orient === "h" ? yPositions : xPositions).push(lineInfo.coord);
                } else if (pageItem.pathPoints && pageItem.pathPoints.length === 4) {
                    var itemBounds = pageItem.geometricBounds;
                    xPositions.push(itemBounds[0]);
                    xPositions.push(itemBounds[2]);
                    yPositions.push(itemBounds[1]);
                    yPositions.push(itemBounds[3]);
                }
            } else if (pageItem.typename === "GroupItem") {
                for (var childIndex = 0; childIndex < pageItem.pageItems.length; childIndex++) {
                    collectRuleCenterPositionsFromItem(pageItem.pageItems[childIndex], xPositions, yPositions);
                }
            } else if (pageItem.typename === "CompoundPathItem") {
                for (var pathIndex = 0; pathIndex < pageItem.pathItems.length; pathIndex++) {
                    collectRuleCenterPositionsFromItem(pageItem.pathItems[pathIndex], xPositions, yPositions);
                }
            }
        } catch (e) { }
    }

    /**
     * 罫線の中心座標に、外形の四辺を仮想の罫線として足す（すでに近くに線がある辺は足さない）
     * @param {{xPositions: number[], yPositions: number[]}} ruleCenters - 罫線の中心座標（その場で書き換える）
     * @param {Object|null} outerBounds - 外形（left / top / right / bottom）
     * @param {number} tolerance - 近いとみなす差
     * @returns {void}
     */
    function augmentRuleCentersWithBounds(ruleCenters, outerBounds, tolerance) {
        if (!outerBounds) return;
        var edgeTolerance = (typeof tolerance === "number" && tolerance > 0) ? tolerance : 0.5;
        var xPositions = ruleCenters.xPositions;
        var yPositions = ruleCenters.yPositions;

        if (xPositions.length === 0 || outerBounds.left < xPositions[0] - edgeTolerance) xPositions.unshift(outerBounds.left);
        if (xPositions.length === 0 || outerBounds.right > xPositions[xPositions.length - 1] + edgeTolerance) xPositions.push(outerBounds.right);
        if (yPositions.length === 0 || outerBounds.bottom < yPositions[0] - edgeTolerance) yPositions.unshift(outerBounds.bottom);
        if (yPositions.length === 0 || outerBounds.top > yPositions[yPositions.length - 1] + edgeTolerance) yPositions.push(outerBounds.top);
    }

    /**
     * 指定の範囲に収まるアイテムだけを残す
     * @param {PageItem[]} items - 対象のアイテム
     * @param {{left: number, top: number, right: number, bottom: number}} limitBounds - 範囲
     * @param {number} tolerance - はみ出しの許容量
     * @returns {PageItem[]} 範囲に収まるアイテム
     */
    function filterItemsWithinBounds(items, limitBounds, tolerance) {
        if (!items || items.length === 0 || !limitBounds) return items || [];
        var edgeTolerance = (typeof tolerance === "number" && tolerance >= 0) ? tolerance : 0;
        var itemsWithin = [];
        for (var i = 0; i < items.length; i++) {
            /* 境界を読めないものは外す / drop items whose bounds cannot be read */
            try {
                var pageItem = items[i];
                if (!pageItem) continue;
                var itemBounds = pageItem.geometricBounds;
                if (!itemBounds) continue;
                if (itemBounds[0] >= limitBounds.left - edgeTolerance &&
                    itemBounds[2] <= limitBounds.right + edgeTolerance &&
                    itemBounds[1] <= limitBounds.top + edgeTolerance &&
                    itemBounds[3] >= limitBounds.bottom - edgeTolerance) {
                    itemsWithin.push(pageItem);
                }
            } catch (e) { }
        }
        return itemsWithin;
    }

    /**
     * 複数アイテムの geometricBounds の和集合を返す（ロック中・非表示は除く）
     * @param {PageItem[]} items - 対象のアイテム
     * @returns {{left: number, top: number, right: number, bottom: number}|null} 和集合。対象が無ければ null
     */
    function computeUnionGeometricBounds(items) {
        if (!items || items.length === 0) return null;
        var unionBounds = null;
        for (var i = 0; i < items.length; i++) {
            /* 境界を読めないものは飛ばす / skip items whose bounds cannot be read */
            try {
                var pageItem = items[i];
                if (!pageItem || pageItem.locked || pageItem.hidden) continue;
                var itemBounds = pageItem.geometricBounds;
                if (!itemBounds) continue;
                if (!unionBounds) {
                    unionBounds = { left: itemBounds[0], top: itemBounds[1], right: itemBounds[2], bottom: itemBounds[3] };
                } else {
                    if (itemBounds[0] < unionBounds.left) unionBounds.left = itemBounds[0];
                    if (itemBounds[1] > unionBounds.top) unionBounds.top = itemBounds[1];
                    if (itemBounds[2] > unionBounds.right) unionBounds.right = itemBounds[2];
                    if (itemBounds[3] < unionBounds.bottom) unionBounds.bottom = itemBounds[3];
                }
            } catch (e) { }
        }
        return unionBounds;
    }

    /**
     * 2つの範囲の和集合を返す（片方が null ならもう片方）
     * @param {Object|null} firstBounds - 範囲（left / top / right / bottom）
     * @param {Object|null} secondBounds - 範囲（left / top / right / bottom）
     * @returns {Object|null} 和集合
     */
    function mergeGeometricBounds(firstBounds, secondBounds) {
        if (!firstBounds) return secondBounds;
        if (!secondBounds) return firstBounds;
        return {
            left: Math.min(firstBounds.left, secondBounds.left),
            top: Math.max(firstBounds.top, secondBounds.top),
            right: Math.max(firstBounds.right, secondBounds.right),
            bottom: Math.min(firstBounds.bottom, secondBounds.bottom)
        };
    }

    /**
     * 近い値（tolerance 以内）をまとめて昇順にする
     * @param {number[]} values - 値
     * @param {number} tolerance - 同じとみなす差
     * @returns {number[]} まとめた昇順の値
     */
    function uniqueSortedValues(values, tolerance) {
        var sortedValues = values.slice();
        sortedValues.sort(function (valueA, valueB) { return valueA - valueB; });
        var mergedValues = [];
        for (var valueIndex = 0; valueIndex < sortedValues.length; valueIndex++) {
            var currentValue = sortedValues[valueIndex];
            if (mergedValues.length === 0 || Math.abs(currentValue - mergedValues[mergedValues.length - 1]) > tolerance) {
                mergedValues.push(currentValue);
            } else {
                mergedValues[mergedValues.length - 1] = (mergedValues[mergedValues.length - 1] + currentValue) / 2;
            }
        }
        return mergedValues;
    }

    /**
     * 最も近い値を返す
     * @param {number} targetValue - 基準の値
     * @param {number[]} values - 候補
     * @returns {number|null} 最も近い値。候補が無ければ null
     */
    function findNearestValue(targetValue, values) {
        if (!values || values.length === 0) return null;
        var nearestValue = values[0];
        var nearestDistance = Math.abs(targetValue - nearestValue);
        for (var valueIndex = 1; valueIndex < values.length; valueIndex++) {
            var distance = Math.abs(targetValue - values[valueIndex]);
            if (distance < nearestDistance) {
                nearestValue = values[valueIndex];
                nearestDistance = distance;
            }
        }
        return nearestValue;
    }

    // =========================================
    // 罫線の収集 / Collecting rules
    // =========================================

    /**
     * 中心線にする候補（4点のクローズパス）を再帰的に集める
     * @param {PageItem[]} pageItems - 走査するアイテム
     * @param {PathItem[]} collectedPathItems - 見つけたパスを追加する配列
     * @returns {void}
     */
    function collectRectsForCenterline(pageItems, collectedPathItems) {
        for (var itemIndex = 0; itemIndex < pageItems.length; itemIndex++) {
            var pageItem = pageItems[itemIndex];
            /* 読めないものは飛ばす / skip unreadable items */
            try {
                if (pageItem.locked || pageItem.hidden) continue;
                if (pageItem.typename === "PathItem") {
                    if (pageItem.closed && pageItem.pathPoints.length === 4) collectedPathItems.push(pageItem);
                } else if (pageItem.typename === "GroupItem") {
                    collectRectsForCenterline(pageItem.pageItems, collectedPathItems);
                } else if (pageItem.typename === "CompoundPathItem") {
                    if (pageItem.pathItems.length === 1) {
                        var childPathItem = pageItem.pathItems[0];
                        if (childPathItem.closed && childPathItem.pathPoints.length === 4) collectedPathItems.push(childPathItem);
                    }
                }
            } catch (e) { }
        }
    }

    /**
     * 対象レイヤーから罫線（開いた2点のパス）を集める
     * @param {Document} doc - 対象のドキュメント
     * @param {string[]} excludeLayerNames - 除外するレイヤー名
     * @returns {PathItem[]} 罫線
     */
    function collectRuleLines(doc, excludeLayerNames) {
        var ruleLines = [];
        var targetLayers = getTargetLayers(doc, excludeLayerNames);
        for (var layerIndex = 0; layerIndex < targetLayers.length; layerIndex++) {
            collectRuleLinesInItems(targetLayers[layerIndex].pageItems, ruleLines);
        }
        return ruleLines;
    }

    /**
     * 罫線（開いた2点のパス）を再帰的に集める
     * @param {PageItem[]} pageItems - 走査するアイテム
     * @param {PathItem[]} collectedLines - 見つけた線を追加する配列
     * @returns {void}
     */
    function collectRuleLinesInItems(pageItems, collectedLines) {
        for (var i = 0; i < pageItems.length; i++) {
            var pageItem = pageItems[i];
            /* 読めないものは飛ばす / skip unreadable items */
            try {
                if (pageItem.locked || pageItem.hidden) continue;
                if (pageItem.typename === "PathItem") {
                    if (!pageItem.closed && pageItem.pathPoints && pageItem.pathPoints.length === 2) {
                        collectedLines.push(pageItem);
                    }
                } else if (pageItem.typename === "GroupItem") {
                    collectRuleLinesInItems(pageItem.pageItems, collectedLines);
                } else if (pageItem.typename === "CompoundPathItem") {
                    for (var childIndex = 0; childIndex < pageItem.pathItems.length; childIndex++) {
                        var childPathItem = pageItem.pathItems[childIndex];
                        if (!childPathItem.closed && childPathItem.pathPoints && childPathItem.pathPoints.length === 2) {
                            collectedLines.push(childPathItem);
                        }
                    }
                }
            } catch (e) { }
        }
    }

    /**
     * 細長い長方形を、中心を通る線（線幅＝短辺）に置き換える（10度以内の傾きは先に補正）
     * @param {PathItem} rectPath - 4点のクローズパス
     * @returns {PathItem|null} 作成した中心線。細長くなければ null（元の長方形は残す）
     */
    function convertRectToCenterLine(rectPath) {
        var firstAnchor = rectPath.pathPoints[0].anchor;
        var secondAnchor = rectPath.pathPoints[1].anchor;
        var angleDeg = Math.atan2(secondAnchor[1] - firstAnchor[1], secondAnchor[0] - firstAnchor[0]) * 180 / Math.PI;
        if (angleDeg < 0) angleDeg += 360;
        var deviationDeg = angleDeg - Math.round(angleDeg / 90) * 90;
        var absDeviationDeg = Math.abs(deviationDeg);
        if (absDeviationDeg >= 0.5 && absDeviationDeg <= 10) {
            safeCall(function () { rectPath.rotate(-deviationDeg); });
        }

        var rectBounds = rectPath.geometricBounds;
        var left = rectBounds[0], top = rectBounds[1], right = rectBounds[2], bottom = rectBounds[3];
        var rectWidth = right - left;
        var rectHeight = top - bottom;

        var diffRatio = Math.abs(rectWidth - rectHeight) / Math.max(rectWidth, rectHeight);
        if (diffRatio < 0.05) return null;
        var shortSide = Math.min(rectWidth, rectHeight);
        var longSide = Math.max(rectWidth, rectHeight);
        if (shortSide * 1.5 > longSide) return null;

        var parentLayer = rectPath.layer;
        if (!parentLayer) return null;

        var centerLine = parentLayer.pathItems.add();
        centerLine.stroked = true;
        centerLine.filled = false;
        safeCall(function () { centerLine.strokeColor = rectPath.fillColor; });

        var startPoint = centerLine.pathPoints.add();
        var endPoint = centerLine.pathPoints.add();

        if (rectHeight <= rectWidth) {
            var centerY = (top + bottom) / 2;
            startPoint.anchor = [left, centerY];
            endPoint.anchor = [right, centerY];
        } else {
            var centerX = (left + right) / 2;
            startPoint.anchor = [centerX, top];
            endPoint.anchor = [centerX, bottom];
        }

        centerLine.strokeWidth = (rectHeight <= rectWidth) ? rectHeight : rectWidth;

        startPoint.leftDirection = startPoint.anchor;
        startPoint.rightDirection = startPoint.anchor;
        endPoint.leftDirection = endPoint.anchor;
        endPoint.rightDirection = endPoint.anchor;

        safeCall(function () { rectPath.remove(); });
        return centerLine;
    }

    // =========================================
    // セル背景の抽出と集約 / Extracting and merging cell backgrounds
    // =========================================

    /**
     * 最も多く使われている文字サイズを返す
     * @param {Document} doc - 対象のドキュメント
     * @returns {number} 最頻の文字サイズ（テキストが無ければ 0）
     */
    function getModeTextSize(doc) {
        var sizeCounts = {};
        for (var textFrameIndex = 0; textFrameIndex < doc.textFrames.length; textFrameIndex++) {
            /* 読めないテキストは飛ばす / skip unreadable text */
            try {
                var textCharacters = doc.textFrames[textFrameIndex].characters;
                for (var charIndex = 0; charIndex < textCharacters.length; charIndex++) {
                    var sizeKey = Math.round(textCharacters[charIndex].size * 10) / 10;
                    sizeCounts[sizeKey] = (sizeCounts[sizeKey] || 0) + 1;
                }
            } catch (e) { }
        }
        var modeSize = 0, modeCount = 0;
        for (var sizeText in sizeCounts) {
            if (sizeCounts.hasOwnProperty(sizeText) && sizeCounts[sizeText] > modeCount) {
                modeCount = sizeCounts[sizeText];
                modeSize = parseFloat(sizeText);
            }
        }
        return modeSize;
    }

    /**
     * 4点のクローズパス（長方形とみなすもの）かどうか
     * @param {PageItem} pageItem - 判定するアイテム
     * @returns {boolean} 長方形とみなせるとき true
     */
    function isRectangleLike(pageItem) {
        if (!pageItem || pageItem.typename !== "PathItem") return false;
        if (!pageItem.closed) return false;
        return pageItem.pathPoints.length === 4;
    }

    /**
     * 対象レイヤーから、短辺が shortSideMin より大きい長方形を集める
     * @param {Document} doc - 対象のドキュメント
     * @param {string[]} excludeLayerNames - 除外するレイヤー名
     * @param {number} shortSideMin - 短辺の下限（これより大きいものだけ）
     * @returns {PathItem[]} 長方形
     */
    function collectRectangles(doc, excludeLayerNames, shortSideMin) {
        var rectangles = [];
        var targetLayers = getTargetLayers(doc, excludeLayerNames);
        for (var layerIndex = 0; layerIndex < targetLayers.length; layerIndex++) {
            collectRectanglesInItems(targetLayers[layerIndex].pageItems, shortSideMin, rectangles);
        }
        return rectangles;
    }

    /**
     * 短辺が shortSideMin より大きい長方形を再帰的に集める
     * @param {PageItem[]} pageItems - 走査するアイテム
     * @param {number} shortSideMin - 短辺の下限
     * @param {PathItem[]} collectedRectangles - 見つけた長方形を追加する配列
     * @returns {void}
     */
    function collectRectanglesInItems(pageItems, shortSideMin, collectedRectangles) {
        for (var itemIndex = 0; itemIndex < pageItems.length; itemIndex++) {
            var pageItem = pageItems[itemIndex];
            /* 読めないものは飛ばす / skip unreadable items */
            try {
                if (pageItem.typename === "GroupItem") {
                    collectRectanglesInItems(pageItem.pageItems, shortSideMin, collectedRectangles);
                } else if (isRectangleLike(pageItem)) {
                    var itemWidth = pageItem.width;
                    var itemHeight = pageItem.height;
                    var shortSide = (itemWidth < itemHeight) ? itemWidth : itemHeight;
                    if (shortSide > shortSideMin) collectedRectangles.push(pageItem);
                }
            } catch (e) { }
        }
    }

    /**
     * レイヤーを用意して最背面に送る
     * @param {Document} doc - 対象のドキュメント
     * @param {string} layerName - レイヤー名
     * @returns {Layer} 用意したレイヤー
     */
    function ensureBackLayer(doc, layerName) {
        var backLayer = findOrCreateLayer(doc, layerName);
        safeCall(function () { backLayer.zOrder(ZOrderMethod.SENDTOBACK); });
        return backLayer;
    }

    /**
     * 各アイテムと同じアピアランスのオブジェクトを「共通 > アピアランス」で選択し、まとめて返す
     * @param {Document} doc - 対象のドキュメント
     * @param {PageItem[]} items - 基準のアイテム
     * @returns {PageItem[]} 見つかったアイテム（重複なし）
     */
    function expandByAppearance(doc, items) {
        var foundItems = [];
        for (var itemIndex = 0; itemIndex < items.length; itemIndex++) {
            /* メニューコマンドが使えない状態なら飛ばす / skip when the menu command is unavailable */
            try {
                doc.selection = null;
                items[itemIndex].selected = true;
                app.executeMenuCommand('Find Appearance menu item');
                for (var j = 0; j < doc.selection.length; j++) {
                    if (!containsItem(foundItems, doc.selection[j])) {
                        foundItems.push(doc.selection[j]);
                    }
                }
            } catch (e) { }
        }
        return foundItems;
    }

    /**
     * アイテムをレイヤーの先頭へ移す（後ろから順に。移せないものは飛ばす）
     * @param {PageItem[]} items - 移すアイテム
     * @param {Layer} targetLayer - 移動先のレイヤー
     * @returns {void}
     */
    function moveItemsToLayer(items, targetLayer) {
        for (var itemIndex = items.length - 1; itemIndex >= 0; itemIndex--) {
            var movingItem = items[itemIndex];
            safeCall(function () { movingItem.move(targetLayer, ElementPlacement.PLACEATBEGINNING); });
        }
    }

    /**
     * 選択を解除してから、指定のアイテムを選択する
     * @param {Document} doc - 対象のドキュメント
     * @param {PageItem[]} items - 選択するアイテム
     * @returns {void}
     */
    function setSelection(doc, items) {
        doc.selection = null;
        for (var itemIndex = 0; itemIndex < items.length; itemIndex++) {
            var selectingItem = items[itemIndex];
            safeCall(function () { selectingItem.selected = true; });
        }
    }

    /*
     目的:
     セル背景（矩形）は分割・重複・見た目効果（アピアランス）で散在している。
     対象矩形を抽出→同一レイヤーへ集約→グループ化することで、
     後続処理（罫線スナップなど）が扱いやすい状態に正規化する。

     Purpose:
     Cell backgrounds are fragmented and affected by appearances.
     This collects target rectangles, moves them to a single layer, and groups
     them so downstream steps (rule snapping, etc.) can work with them cleanly.
    */
    /**
     * セル背景（短辺が最頻の文字サイズより大きい長方形）を集め、同じアピアランスのものも含めて1つのレイヤーにまとめてグループ化する
     * @param {string} layerName - まとめる先のレイヤー名
     * @param {string[]} extraExcludeLayerNames - ほかに除外するレイヤー名
     * @returns {void}
     */
    function autoSelectAndMerge(layerName, extraExcludeLayerNames) {
        var doc = app.activeDocument;

        var minShortSide = getModeTextSize(doc);
        if (!minShortSide || minShortSide <= 0) return;

        var rectangles = collectRectangles(doc, [layerName].concat(extraExcludeLayerNames), minShortSide);
        if (rectangles.length === 0) return;

        setSelection(doc, rectangles);

        var cellBackgroundItems = expandByAppearance(doc, rectangles);
        if (cellBackgroundItems.length === 0) return;

        var targetLayer = ensureBackLayer(doc, layerName);
        moveItemsToLayer(cellBackgroundItems, targetLayer);
        setSelection(doc, cellBackgroundItems);

        safeCall(function () { app.executeMenuCommand('group'); });
    }

    main();
})();
