#target illustrator
#targetengine "CenterLineConnectorFromRectEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.CenterLineConnectorFromRect
Meta-Default-language=ja
Name=貼り付けた長方形から罫線を自動生成
Name[en]=Build rules automatically from pasted rectangles
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.8.6
Release-Date=2025-06-12
Tags=path,パス
X-com.swwwitch-Script-Name=CenterLineConnectorFromRect
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CenterLineConnectorFromRect.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/CenterLineConnectorFromRect.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n0a1c70def387
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/path/CenterLineConnectorFromRect.jsx
Description-BEGIN
[ja]
Excelなどからコピー＆ペーストした長方形から、罫線（グリッド・枠線）を自動生成します。
線同士の関係に応じて、格子化・結合・統合まで実行し、仕上がりはプレビューで確認できます。
[en]
Generates table rules — a grid and a border — from rectangles pasted in from Excel or similar.
Depending on how the lines relate to each other, it also lattices, joins and merges them, with a preview of the result.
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
    "Version": "1.8.6",
    "Name": "貼り付けた長方形から罫線を自動生成",
    "X-com.swwwitch-Script-Name": "CenterLineConnectorFromRect",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CenterLineConnectorFromRect.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/CenterLineConnectorFromRect.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n0a1c70def387",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/path/CenterLineConnectorFromRect.jsx"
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
    // バージョンとローカライズ / Version & Localization
    // =========================================

    var DEFAULT_STROKE_WIDTH_PT = 0.25;

    // =========================================
    // レイヤー設定 / Layer Settings
    // =========================================

    var GENERATED_WORK_LAYER_NAME = "__generated_center_line__";
    var EXCLUSION_PREVIEW_LAYER_NAME = "__center_line_preview__";
    var RESULT_PREVIEW_LAYER_NAME = "__center_line_result_preview__";

    /* 生成物を置くレイヤー名。結果のプレビュー中だけ RESULT_PREVIEW_LAYER_NAME に切り替える
       Layer that receives generated items; switched to RESULT_PREVIEW_LAYER_NAME only while previewing */
    var generatedLayerName = GENERATED_WORK_LAYER_NAME;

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
        dialogTitle: { ja: "長方形を線に変換・連結", en: "Convert Rectangles to Lines & Connect" },
        lblShortSideLength: { ja: "短辺が", en: "Short side is" },
        lblGreaterEqual: { ja: "以上の長方形は対象外", en: "below threshold — skip" },
        pnlCenterLineConversion: { ja: "中心線化", en: "Center Line Conversion" },
        chkAngleCorrect: { ja: "角度補正", en: "Correct rotation" },
        pnlOption: { ja: "線の連結・調整", en: "Line connection & adjustment" },
        pnlRule: { ja: "罫線", en: "Rule" },
        chkConnectAll: { ja: "連結", en: "Connect" },
        rdoConnectNone: { ja: "なし", en: "None" },
        rdoConnectGrid: { ja: "格子化", en: "Grid" },
        chkOuterRect: { ja: "外枠を長方形に", en: "Outer frame as rectangle" },
        chkPrintBlack: { ja: "印刷用の「黒」（K100）にする", en: "Use print black (K100)" },
        lblStrokePref: { ja: "線幅", en: "Stroke Width" },
        chkCommonStroke: { ja: "線幅を共通にする", en: "Make stroke widths common" },
        chkGroup: { ja: "グループ化", en: "Group result" },
        chkPreview: { ja: "プレビュー", en: "Preview" },
        chkReturnToOriginal: { ja: "元のレイヤーに戻す", en: "Return to the original layer" },
        tipCenterLine: { ja: "細長い長方形を、その中心を通る1本の線に置き換えます。", en: "Replaces each long thin rectangle with a single line down its middle." },
        tipAngleCorrect: { ja: "わずかに傾いた線を、水平・垂直にそろえ直します。", en: "Straightens lines that are only slightly off horizontal or vertical." },
        tipMinShortSide: { ja: "短辺がこの値以下の長方形だけを線に置き換えます。", en: "Only rectangles whose short side is at most this value become lines." },
        tipConnectNone: { ja: "線どうしはつなぎません。", en: "Leaves the lines unconnected." },
        tipConnectAll: { ja: "交差しうる線をすべて延長してつなぎます。", en: "Extends every line that could meet another and joins them." },
        tipConnectGrid: { ja: "格子状に並んでいる線だけをつなぎます。", en: "Joins only the lines that form a grid." },
        tipOuterRect: { ja: "外周を囲む長方形も描きます。", en: "Also draws the rectangle that frames the whole set." },
        tipPrintBlack: { ja: "線の色をスミ100%（K100）にします。", en: "Sets the line color to 100% black (K100)." },
        tipStrokeMax: { ja: "元の長方形の短辺のうち、いちばん太いものに線幅をそろえます。", en: "Uses the thickest of the original short sides as the stroke weight." },
        tipStrokeMin: { ja: "元の長方形の短辺のうち、いちばん細いものに線幅をそろえます。", en: "Uses the thinnest of the original short sides as the stroke weight." },
        tipStrokeAvg: { ja: "元の長方形の短辺の平均を線幅にします。", en: "Uses the average of the original short sides as the stroke weight." },
        tipStrokeCustom: { ja: "線幅を数値で指定します。", en: "Sets the stroke weight to a value you type." },
        tipCommonStroke: { ja: "すべての線を同じ太さにそろえます。オフだと元の太さを保ちます。", en: "Gives every line the same weight. Off keeps their original weights." },
        tipPreview: { ja: "仕上がりをアートボード上に表示します。線の数が多いと時間がかかります。", en: "Shows the result on the artboard. Takes a while with many lines." },
        tipGroup: { ja: "作った線を1つのグループにまとめます。", en: "Groups the resulting lines together." },
        tipReturnToOriginal: { ja: "作った線を、元の長方形があったレイヤーへ戻します。", en: "Moves the new lines back onto the layer the rectangles came from." },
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
            stepDownInteger: { ja: "値を減らす（shift＋クリックで10の倍数へ）", en: "Decrease (Shift-click to snap to 10s)" }
        },
        strokeMax: { ja: "最大", en: "Max" },
        strokeMin: { ja: "最小", en: "Min" },
        strokeAvg: { ja: "平均", en: "Average" },
        strokeCustom: { ja: "指定", en: "Custom" },
        btnOutlineOn: { ja: "アウトライン表示", en: "Outline View" },
        btnOutlineOff: { ja: "プレビュー表示", en: "Preview View" },
        btnOk: { ja: "OK", en: "OK" },
        btnCancel: { ja: "キャンセル", en: "Cancel" },
        alertNoSelection: { ja: "長方形を1つ以上選択してください。", en: "Please select at least one rectangle." },
        alertError: { ja: "エラーが発生しました", en: "An error occurred" }
    };

    // =========================================
    // 安全操作ヘルパー / Safe Operation Helpers
    // =========================================

    /* ロック／非表示なら true / True when item is locked or hidden */
    function isLockedOrHidden(pageItem) {
        try {
            return !!(pageItem.locked || pageItem.hidden);
        } catch (e) {
            return false;
        }
    }

    /* PageItem を安全に削除 / Safely remove a PageItem */
    function removePageItemSafely(pageItem) {
        try { pageItem.remove(); } catch (e) { }
    }

    /* PageItem を安全に移動 / Safely move a PageItem */
    function movePageItemSafely(pageItem, destination, placement) {
        try { pageItem.move(destination, placement); } catch (e) { }
    }

    /* 線端形状を安全に設定 / Safely set stroke cap */
    function setStrokeCapSafely(pathItem, strokeCap) {
        try { pathItem.strokeCap = strokeCap; } catch (e) { }
    }

    /* 選択を安全に復元 / Safely restore document selection */
    function restoreSelectionSafely(selectionItems) {
        try { app.activeDocument.selection = selectionItems; } catch (e) { }
    }

    // =========================================
    // 単位変換 / Unit Conversion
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

    function createExclusionMarkerColor() {
        var markerColor = new CMYKColor();
        markerColor.cyan = 0; markerColor.magenta = 100; markerColor.yellow = 100; markerColor.black = 0;
        return markerColor;
    }

    function createPrintBlackColor() {
        var blackColor = new CMYKColor();
        blackColor.cyan = 0;
        blackColor.magenta = 0;
        blackColor.yellow = 0;
        blackColor.black = 100;
        return blackColor;
    }

    function ensureExclusionPreviewLayer() {
        var doc = app.activeDocument;
        var layer;
        try {
            layer = doc.layers.getByName(EXCLUSION_PREVIEW_LAYER_NAME);
        } catch (e) {
            layer = addLayerSafely(EXCLUSION_PREVIEW_LAYER_NAME);
        }
        layer.locked = false;
        layer.visible = true;
        return layer;
    }

    /* レイヤー作成時に最前面レイヤーがロック／非表示でも失敗しないよう一時解除
       Temporarily unlock/show the top layer so a new layer can be created safely */
    function addLayerSafely(layerName) {
        var doc = app.activeDocument;
        var previousActiveLayer = null;
        var topLayer = null;
        var topWasLocked = false;
        var topWasHidden = false;
        var newLayer = null;

        try { previousActiveLayer = doc.activeLayer; } catch (eA) { }
        try {
            topLayer = doc.layers[0];
            topWasLocked = topLayer.locked;
            topWasHidden = !topLayer.visible;
            if (topWasLocked) topLayer.locked = false;
            if (topWasHidden) topLayer.visible = true;
        } catch (eB) { }

        try {
            newLayer = doc.layers.add();
            newLayer.name = layerName;
        } finally {
            try {
                if (topLayer) {
                    if (topWasLocked) topLayer.locked = true;
                    if (topWasHidden) topLayer.visible = false;
                }
            } catch (eC) { }
            if (previousActiveLayer) {
                try { doc.activeLayer = previousActiveLayer; } catch (eD) { }
            }
        }

        return newLayer;
    }

    /* 生成専用の安全な作業レイヤーを取得／作成
       Get or create a writable layer dedicated to generated results */
    function ensureGeneratedWorkLayer() {
        var doc = app.activeDocument;
        var layer;
        try {
            layer = doc.layers.getByName(generatedLayerName);
        } catch (e) {
            layer = addLayerSafely(generatedLayerName);
        }
        layer.locked = false;
        layer.visible = true;
        return layer;
    }

    /* activeLayer や最前面レイヤーに依存せず、安全な生成専用レイヤーに PathItem を作成
       Create a PathItem on the dedicated writable layer instead of relying on active/top layer state */
    function createGeneratedPathItem() {
        return ensureGeneratedWorkLayer().pathItems.add();
    }

    /* 生成結果をまとめる安全なグループを作成
       Create a safe group for generated results */
    function createGeneratedGroup() {
        return ensureGeneratedWorkLayer().groupItems.add();
    }

    function clearExclusionPreviewLayer() {
        try {
            var layer = app.activeDocument.layers.getByName(EXCLUSION_PREVIEW_LAYER_NAME);
            layer.remove();
        } catch (e) { }
    }

    /* グループを再帰的に展開して2点パス（線分）を収集
       Recursively walk groups and collect 2-point paths (line segments) */
    function collectLinesRecursive(items, results) {
        for (var itemIndex = 0; itemIndex < items.length; itemIndex++) {
            var pageItem = items[itemIndex];
            if (isLockedOrHidden(pageItem)) continue;
            if (pageItem.typename === "PathItem") {
                if (pageItem.pathPoints.length === 2) results.push(pageItem);
            } else if (pageItem.typename === "GroupItem") {
                collectLinesRecursive(pageItem.pageItems, results);
            }
        }
    }

    /* グループを再帰的に展開して4点閉じ長方形を収集
       Recursively walk groups and collect 4-point closed rectangles */
    function collectRectsRecursive(items, results) {
        for (var itemIndex = 0; itemIndex < items.length; itemIndex++) {
            var pageItem = items[itemIndex];
            if (isLockedOrHidden(pageItem)) continue;
            if (pageItem.typename === "PathItem") {
                if (pageItem.closed && pageItem.pathPoints.length === 4) results.push(pageItem);
            } else if (pageItem.typename === "CompoundPathItem") {
                if (pageItem.pathItems.length === 1) {
                    var compoundSubPath = pageItem.pathItems[0];
                    if (compoundSubPath.closed && compoundSubPath.pathPoints.length === 4) results.push(compoundSubPath);
                }
            } else if (pageItem.typename === "GroupItem") {
                collectRectsRecursive(pageItem.pageItems, results);
            }
        }
    }

    /* convertRectToCenterLine と同じ除外条件を判定 / Same exclusion criteria as convertRectToCenterLine */

    function isExcludedRect(rect, minShortSidePt) {
        var bounds = rect.geometricBounds;
        var rectWidth = bounds[2] - bounds[0];
        var rectHeight = bounds[1] - bounds[3];
        var diffRatio = Math.abs(rectWidth - rectHeight) / Math.max(rectWidth, rectHeight);
        if (diffRatio < 0.05) return true;
        var shortSide = Math.min(rectWidth, rectHeight);
        var longSide = Math.max(rectWidth, rectHeight);
        if (shortSide * 1.5 > longSide) return true;
        if (shortSide < minShortSidePt) return true;
        return false;
    }

    /* 選択中の長方形から、短辺の最大値を指定単位で取得
       Get the largest short side among selected rectangles in the given unit */
    function getMaxShortSideInUnitFromItems(items, unit) {
        var rectangleItems = [];
        collectRectsRecursive(items, rectangleItems);
        var maxShortSidePt = 0;

        for (var rectIndex = 0; rectIndex < rectangleItems.length; rectIndex++) {
            try {
                var bounds = rectangleItems[rectIndex].geometricBounds;
                var rectWidth = Math.abs(bounds[2] - bounds[0]);
                var rectHeight = Math.abs(bounds[1] - bounds[3]);
                var shortSide = Math.min(rectWidth, rectHeight);
                if (shortSide > maxShortSidePt) maxShortSidePt = shortSide;
            } catch (e) { }
        }

        return Math.round(ptToUnit(maxShortSidePt, unit) * 10) / 10;
    }

    /* 対象外オブジェクトを M100Y100・半透明で複製してマーカー表示
       Duplicate excluded objects as M100Y100 semi-transparent markers */
    function refreshExclusionPreview(items, minShortSidePt) {
        clearExclusionPreviewLayer();
        if (!items || items.length === 0) { app.redraw(); return; }
        var layer = ensureExclusionPreviewLayer();
        var markerColor = createExclusionMarkerColor();

        var rectangleItems = [];
        collectRectsRecursive(items, rectangleItems);

        for (var rectangleIndex = 0; rectangleIndex < rectangleItems.length; rectangleIndex++) {
            if (!isExcludedRect(rectangleItems[rectangleIndex], minShortSidePt)) continue;
            try {
                var markerRect = rectangleItems[rectangleIndex].duplicate(layer, ElementPlacement.PLACEATBEGINNING);
                markerRect.filled = true;
                markerRect.fillColor = markerColor;
                markerRect.stroked = false;
                markerRect.opacity = 50;
            } catch (e) { }
        }
        app.redraw();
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
    // ダイアログ / Dialog
    // =========================================

    /* 中心線パネルを構築 / Build center-line panel */
    function buildCenterLinePanel(parent, rulerUnit, rulerUnitLabel) {
        var panel = parent.add("panel", undefined, getLabel('pnlCenterLineConversion'));
        setupPanel(panel, 6);
        panel.alignChildren = ["left", "top"];

        var initialRectsForDetect = [];
        collectRectsRecursive(app.activeDocument.selection, initialRectsForDetect);
        var hasRectsInSelection = initialRectsForDetect.length > 0;

        var cbCenterLine = panel.add("checkbox", undefined, getLabel('pnlCenterLineConversion'));
        cbCenterLine.helpTip = getLabel('tipCenterLine');
        cbCenterLine.value = hasRectsInSelection;

        var cbAngleCorrect = panel.add("checkbox", undefined, getLabel('chkAngleCorrect'));
        cbAngleCorrect.helpTip = getLabel('tipAngleCorrect');
        cbAngleCorrect.value = true;

        var SHORT_MIN = 0;
        var SHORT_MAX = getMaxShortSideInUnitFromItems(app.activeDocument.selection, rulerUnit);
        if (SHORT_MAX <= 0) SHORT_MAX = 10;
        var SHORT_DEFAULT = Math.min(10, SHORT_MAX);

        var minShortSideGroup = panel.add("group");
        minShortSideGroup.orientation = "row";
        minShortSideGroup.alignChildren = "center";
        minShortSideGroup.spacing = 4;

        var cbMinShortSide = minShortSideGroup.add("checkbox", undefined, "");
        cbMinShortSide.helpTip = getLabel('tipMinShortSide');
        cbMinShortSide.value = false;
        minShortSideGroup.add("statictext", undefined, getLabel('lblShortSideLength'));

        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var minShortSideStepperRow = minShortSideGroup.add("group");
        minShortSideStepperRow.orientation = "row";
        minShortSideStepperRow.alignChildren = ["left", "center"];
        minShortSideStepperRow.spacing = 0;
        minShortSideStepperRow.margins = 0;

        var minShortSideInput;
        /* 範囲（SHORT_MIN〜SHORT_MAX）・丸め・スライダー連動・プレビューは既存の onChange に任せる / reuse the existing onChange */
        var minShortSideStepper = addStepper(minShortSideStepperRow, function () { return minShortSideInput; }, {
            onStep: function (numberInput) { if (numberInput.onChange) numberInput.onChange(); }
        });
        minShortSideInput = minShortSideStepperRow.add("edittext", undefined, SHORT_DEFAULT.toFixed(1));
        minShortSideInput.helpTip = getLabel('tipMinShortSide');
        minShortSideInput.characters = 5;
        bindSteppedArrowKeys(minShortSideInput, minShortSideStepper);

        minShortSideGroup.add("statictext", undefined, rulerUnitLabel + getLabel('lblGreaterEqual'));

        var minShortSideSlider = panel.add("slider", undefined, SHORT_DEFAULT, SHORT_MIN, SHORT_MAX);
        minShortSideSlider.helpTip = getLabel('tipMinShortSide');
        minShortSideSlider.alignment = ["center", "center"];
        minShortSideSlider.preferredSize.width = 247;

        return {
            panel: panel,
            cbCenterLine: cbCenterLine,
            cbAngleCorrect: cbAngleCorrect,
            SHORT_MIN: SHORT_MIN,
            SHORT_MAX: SHORT_MAX,
            SHORT_DEFAULT: SHORT_DEFAULT,
            cbMinShortSide: cbMinShortSide,
            minShortSideInput: minShortSideInput,
            minShortSideStepper: minShortSideStepper,
            minShortSideSlider: minShortSideSlider
        };
    }

    /* 連結オプションパネルを構築 / Build connect options panel */
    function buildConnectOptionsPanel(parent) {
        var panel = parent.add("panel", undefined, getLabel('pnlOption'));
        setupPanel(panel, 6);

        var radioRow = panel.add("group");
        radioRow.orientation = "row";
        radioRow.alignChildren = "center";
        radioRow.spacing = 12;

        var rbConnectNone = radioRow.add("radiobutton", undefined, getLabel('rdoConnectNone'));
        rbConnectNone.helpTip = getLabel('tipConnectNone');
        var rbConnectAll = radioRow.add("radiobutton", undefined, getLabel('chkConnectAll'));
        rbConnectAll.helpTip = getLabel('tipConnectAll');
        var rbConnectGrid = radioRow.add("radiobutton", undefined, getLabel('rdoConnectGrid'));
        rbConnectGrid.helpTip = getLabel('tipConnectGrid');

        var cbOuterRect = radioRow.add("checkbox", undefined, getLabel('chkOuterRect'));
        cbOuterRect.helpTip = getLabel('tipOuterRect');
        cbOuterRect.value = false;
        rbConnectGrid.value = true;

        return {
            panel: panel,
            rbConnectNone: rbConnectNone,
            rbConnectAll: rbConnectAll,
            rbConnectGrid: rbConnectGrid,
            cbOuterRect: cbOuterRect,
            connectRadios: [rbConnectNone, rbConnectAll, rbConnectGrid]
        };
    }

    /**
     * 線幅の既定値（pt）を線の単位にして、小数3桁に丸める
     * @param {{pointsPerUnit: number}} strokeUnit - 線の単位（getUnitInfo("strokeUnits") の戻り値）
     * @returns {number} 線の単位での既定値
     */
    function getDefaultStrokeWidthInUnit(strokeUnit) {
        return Math.round(ptToUnit(DEFAULT_STROKE_WIDTH_PT, strokeUnit) * 1000) / 1000;
    }

    /* 罫線パネルを構築（線幅の欄は線の単位）/ Build rule panel (the stroke width field uses the stroke unit) */
    function buildRulePanel(parent, strokeUnit) {
        var panel = parent.add("panel", undefined, getLabel('pnlRule'));
        setupPanel(panel, 6);

        var cbPrintBlack = panel.add("checkbox", undefined, getLabel('chkPrintBlack'));
        cbPrintBlack.helpTip = getLabel('tipPrintBlack');
        cbPrintBlack.value = false;

        var strokeWidthPanel = panel.add("panel", undefined, getLabel('lblStrokePref'));
        setupPanel(strokeWidthPanel, 6);
        strokeWidthPanel.alignChildren = ["left", "top"];

        var strokeRadioGroup = strokeWidthPanel.add("group");
        strokeRadioGroup.orientation = "row";
        strokeRadioGroup.alignChildren = "center";
        strokeRadioGroup.spacing = 8;

        var rbStrokeMax = strokeRadioGroup.add("radiobutton", undefined, getLabel('strokeMax'));
        rbStrokeMax.helpTip = getLabel('tipStrokeMax');
        var rbStrokeMin = strokeRadioGroup.add("radiobutton", undefined, getLabel('strokeMin'));
        rbStrokeMin.helpTip = getLabel('tipStrokeMin');
        var rbStrokeAvg = strokeRadioGroup.add("radiobutton", undefined, getLabel('strokeAvg'));
        rbStrokeAvg.helpTip = getLabel('tipStrokeAvg');
        var rbStrokeCustom = strokeRadioGroup.add("radiobutton", undefined, getLabel('strokeCustom'));
        rbStrokeCustom.helpTip = getLabel('tipStrokeCustom');

        rbStrokeCustom.value = true;

        /* ∧∨と入力欄は別 group に入れる。ラジオは strokeRadioGroup に並んだままなので排他は崩れない
           the stepper and field get their own group; the radios stay together in strokeRadioGroup */
        var customStrokeStepperRow = strokeRadioGroup.add("group");
        customStrokeStepperRow.orientation = "row";
        customStrokeStepperRow.alignChildren = ["left", "center"];
        customStrokeStepperRow.spacing = 0;
        customStrokeStepperRow.margins = 0;

        var customStrokeInput;
        /* 0以下は実行時に既定値へ戻されるため、下限を置く / keep above zero (non-positive values fall back to the default) */
        var customStrokeStepper = addStepper(customStrokeStepperRow, function () { return customStrokeInput; }, { min: 0.01 });
        customStrokeInput = customStrokeStepperRow.add("edittext", undefined, String(getDefaultStrokeWidthInUnit(strokeUnit)));
        customStrokeInput.helpTip = getLabel('tipStrokeCustom');
        customStrokeInput.characters = 4;
        bindSteppedArrowKeys(customStrokeInput, customStrokeStepper);

        strokeRadioGroup.add("statictext", undefined, strokeUnit.label);

        var cbCommonStroke = strokeWidthPanel.add("checkbox", undefined, getLabel('chkCommonStroke'));
        cbCommonStroke.helpTip = getLabel('tipCommonStroke');
        cbCommonStroke.value = true;

        return {
            panel: panel,
            cbPrintBlack: cbPrintBlack,
            rbStrokeMax: rbStrokeMax,
            rbStrokeMin: rbStrokeMin,
            rbStrokeAvg: rbStrokeAvg,
            rbStrokeCustom: rbStrokeCustom,
            customStrokeInput: customStrokeInput,
            customStrokeStepper: customStrokeStepper,
            cbCommonStroke: cbCommonStroke
        };
    }

    /* 事後処理パネルを構築 / Build post-process panel */
    function buildPostProcessPanel(parent) {
        var panel = parent.add("panel", undefined, "事後処理");
        setupPanel(panel, 6);
        panel.alignChildren = ["left", "top"];

        var row = panel.add("group");
        row.orientation = "row";
        row.alignChildren = ["left", "center"];
        row.spacing = 12;

        var cbGroup = row.add("checkbox", undefined, getLabel('chkGroup'));
        cbGroup.helpTip = getLabel('tipGroup');
        cbGroup.value = true;

        var cbReturnToOriginal = row.add("checkbox", undefined, getLabel('chkReturnToOriginal'));
        cbReturnToOriginal.helpTip = getLabel('tipReturnToOriginal');
        cbReturnToOriginal.value = false;

        return {
            panel: panel,
            cbGroup: cbGroup,
            cbReturnToOriginal: cbReturnToOriginal
        };
    }

    /* ダイアログUI構築 / Build dialog UI */
    function buildOptionDialogUI(dialog) {
        var strokeUnit = getUnitInfo("strokeUnits");
        var rulerUnit = getUnitInfo("rulerType");
        var rulerUnitLabel = rulerUnit.label;

        var panelColumn = dialog.add("group");
        panelColumn.orientation = "column";
        panelColumn.alignChildren = "fill";
        panelColumn.spacing = 12;

        var center = buildCenterLinePanel(panelColumn, rulerUnit, rulerUnitLabel);
        var connect = buildConnectOptionsPanel(panelColumn);
        var rule = buildRulePanel(panelColumn, strokeUnit);
        var post = buildPostProcessPanel(panelColumn);
        /* ボタン行（左：アウトライン切替／右：キャンセル・OK）/ Button row: outline toggle on the left, Cancel/OK on the right */
        var buttonRow = addButtonRow(dialog);
        var cbPreview = buttonRow.leftGroup.add("checkbox", undefined, getLabel('chkPreview'));
        cbPreview.helpTip = getLabel('tipPreview');
        cbPreview.value = true;
        var btnOutlineToggle = buttonRow.leftGroup.add("button", undefined, getLabel('btnOutlineOn'));
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel('btnCancel'), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel('btnOk'), { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);

        var snapshotSelection = [];
        for (var ssi = 0; ssi < app.activeDocument.selection.length; ssi++) {
            snapshotSelection.push(app.activeDocument.selection[ssi]);
        }

        return {
            strokeUnit: strokeUnit,
            rulerUnit: rulerUnit,

            cbCenterLine: center.cbCenterLine,
            cbAngleCorrect: center.cbAngleCorrect,
            SHORT_MIN: center.SHORT_MIN,
            SHORT_MAX: center.SHORT_MAX,
            SHORT_DEFAULT: center.SHORT_DEFAULT,
            cbMinShortSide: center.cbMinShortSide,
            minShortSideInput: center.minShortSideInput,
            minShortSideStepper: center.minShortSideStepper,
            minShortSideSlider: center.minShortSideSlider,

            snapshotSelection: snapshotSelection,

            rbConnectNone: connect.rbConnectNone,
            rbConnectAll: connect.rbConnectAll,
            rbConnectGrid: connect.rbConnectGrid,
            cbOuterRect: connect.cbOuterRect,
            connectRadios: connect.connectRadios,
            cbReturnToOriginal: post.cbReturnToOriginal,

            cbPrintBlack: rule.cbPrintBlack,
            rbStrokeMax: rule.rbStrokeMax,
            rbStrokeMin: rule.rbStrokeMin,
            rbStrokeAvg: rule.rbStrokeAvg,
            rbStrokeCustom: rule.rbStrokeCustom,
            customStrokeInput: rule.customStrokeInput,
            customStrokeStepper: rule.customStrokeStepper,
            cbCommonStroke: rule.cbCommonStroke,
            cbGroup: post.cbGroup,

            cbPreview: cbPreview,
            hiddenOriginals: [], /* 結果のプレビュー中に隠した元のオブジェクト / originals hidden during the result preview */

            btnOutlineToggle: btnOutlineToggle,
            isOutlineMode: false
        };
    }

    /* UIから値を読み取る / Read values from UI */
    function readOptionDialogValues(ui) {
        var strokeStrategy;
        if (ui.rbStrokeCustom.value) strokeStrategy = "custom";
        else if (ui.rbStrokeMin.value) strokeStrategy = "min";
        else if (ui.rbStrokeAvg.value) strokeStrategy = "avg";
        else strokeStrategy = "max";

        /* 欄の値は線の単位なので pt にする。不正な値は既定値（pt）に戻す / the field is in the stroke unit; invalid values fall back to the default (pt) */
        var customStrokeWidth = parseFloat(ui.customStrokeInput.text);
        var customStrokeWidthPt = (isNaN(customStrokeWidth) || customStrokeWidth <= 0) ? DEFAULT_STROKE_WIDTH_PT : unitToPt(customStrokeWidth, ui.strokeUnit);

        // Strengthen NaN handling for minShortSideInput
        var minShortSideValue = parseFloat(ui.minShortSideInput.text);
        if (isNaN(minShortSideValue)) minShortSideValue = ui.SHORT_DEFAULT;
        if (minShortSideValue < ui.SHORT_MIN) minShortSideValue = ui.SHORT_MIN;
        if (minShortSideValue > ui.SHORT_MAX) minShortSideValue = ui.SHORT_MAX;

        var connectMode = ui.rbConnectGrid.value ? "grid" : (ui.rbConnectAll.value ? "connect" : "none");

        return {
            correctRotation: ui.cbAngleCorrect.value,
            enableCenterLine: ui.cbCenterLine.value,
            minShortSidePt: ui.cbMinShortSide.value ? unitToPt(minShortSideValue, ui.rulerUnit) : 0,
            connectMode: connectMode,
            outerRect: ui.cbOuterRect.value,
            printBlack: ui.cbPrintBlack.value,
            commonStroke: ui.cbCommonStroke.value,
            strokeStrategy: strokeStrategy,
            customStrokeWidth: customStrokeWidthPt,
            groupResult: ui.cbGroup.value,
            returnToOriginal: ui.cbReturnToOriginal.value
        };
    }

    /* UI状態をまとめて同期 / Synchronize all UI enabled states */
    function syncUIState(ui) {
        var centerLineActive = ui.cbCenterLine.value;
        var minShortSideActive = centerLineActive && ui.cbMinShortSide.value;
        var gridActive = ui.rbConnectGrid.value;

        ui.cbMinShortSide.enabled = centerLineActive;
        ui.cbAngleCorrect.enabled = centerLineActive;
        ui.minShortSideInput.enabled = minShortSideActive;
        ui.minShortSideStepper.enabled = minShortSideActive;
        ui.minShortSideSlider.enabled = minShortSideActive;

        ui.cbOuterRect.enabled = gridActive;
        if (ui.cbGroup) ui.cbGroup.enabled = gridActive;

        ui.customStrokeInput.enabled = ui.rbStrokeCustom.value;
        ui.customStrokeStepper.enabled = ui.rbStrokeCustom.value;

        /* ∧∨は自作描画なので、有効／無効の切替後に描き直す / redraw the custom-drawn steppers */
        redrawSteppersIn(ui.minShortSideStepper);
        redrawSteppersIn(ui.customStrokeStepper);
    }

    /* ダイアログ表示前の初期状態を同期 / Initialize dialog state before showing */
    function initializeOptionDialogState(ui) {
        syncUIState(ui);
        refreshDialogPreview(ui);
    }

    /**
     * 対象外マーカーと結果のプレビューを作り直す。
     * 対象外の判定は元のオブジェクトで行うため、結果のプレビューを消して元を表示に戻してから作る
     * @param {Object} ui - buildOptionDialogUI() の戻り値
     * @returns {void}
     */
    function refreshDialogPreview(ui) {
        clearResultPreview(ui);
        updateExclusionPreviewFromUIState(ui);
        if (ui.cbPreview.value) showResultPreview(ui);
    }

    /**
     * 選択を一時レイヤーへ複製して元を隠し、複製に本処理と同じ変換・連結・仕上げを掛ける
     * （グループ化と元のレイヤーへ戻す処理は見た目が変わらないので省く）
     * @param {Object} ui - buildOptionDialogUI() の戻り値
     * @returns {void}
     */
    function showResultPreview(ui) {
        var options = readOptionDialogValues(ui);
        generatedLayerName = RESULT_PREVIEW_LAYER_NAME;
        try {
            var previewLayer = ensureGeneratedWorkLayer();
            /* 対象外マーカーは結果の上に見せる / keep the exclusion markers above the result */
            try { app.activeDocument.layers.getByName(EXCLUSION_PREVIEW_LAYER_NAME).zOrder(ZOrderMethod.BRINGTOFRONT); } catch (eZ) { }

            /* 複製は hidden を引き継ぐので、隠す前に作る。前面から順に末尾へ置き、重なり順を保つ
               duplicates inherit hidden, so copy before hiding; front-first to the end keeps the stacking order */
            var previewItems = [];
            for (var i = 0; i < ui.snapshotSelection.length; i++) {
                try { previewItems.push(ui.snapshotSelection[i].duplicate(previewLayer, ElementPlacement.PLACEATEND)); } catch (eD) { }
            }
            for (var j = 0; j < ui.snapshotSelection.length; j++) {
                try {
                    ui.snapshotSelection[j].hidden = true;
                    ui.hiddenOriginals.push(ui.snapshotSelection[j]);
                } catch (eH) { }
            }

            var previewLines = buildTargetCenterLines(previewItems, options);
            if (previewLines.length > 0) {
                previewLines = processCenterLineClusters(previewLines, options);
                applyFinishingOptions(previewLines, options);
            }
        } catch (e) {
        } finally {
            generatedLayerName = GENERATED_WORK_LAYER_NAME;
        }
        try { app.activeDocument.selection = null; } catch (eS) { }
        app.redraw();
    }

    /**
     * 結果のプレビューを消し、隠した元のオブジェクトを表示に戻す
     * @param {Object} ui - buildOptionDialogUI() の戻り値
     * @returns {void}
     */
    function clearResultPreview(ui) {
        try { app.activeDocument.layers.getByName(RESULT_PREVIEW_LAYER_NAME).remove(); } catch (e) { }
        for (var i = 0; i < ui.hiddenOriginals.length; i++) {
            try { ui.hiddenOriginals[i].hidden = false; } catch (eH) { }
        }
        ui.hiddenOriginals = [];
    }

    /* UI状態からプレビューを更新 / Update preview from UI state */
    function updateExclusionPreviewFromUIState(ui) {
        if (!ui.cbCenterLine.value) {
            clearExclusionPreviewLayer();
            app.redraw();
            return;
        }

        var minShortSidePt = 0;
        if (ui.cbMinShortSide.value) {
            var minShortSideValue = parseFloat(ui.minShortSideInput.text);
            if (isNaN(minShortSideValue)) minShortSideValue = ui.SHORT_DEFAULT;
            minShortSidePt = unitToPt(minShortSideValue, ui.rulerUnit);
        }

        refreshExclusionPreview(ui.snapshotSelection, minShortSidePt);
    }

    /* ダイアログイベントを配線 / Bind dialog events */
    function bindOptionDialogEvents(ui) {

        function roundTo1(value) {
            return Math.round(value * 10) / 10;
        }

        function selectConnectRadio(selected) {
            for (var radioIndex = 0; radioIndex < ui.connectRadios.length; radioIndex++) {
                ui.connectRadios[radioIndex].value = (ui.connectRadios[radioIndex] === selected);
            }
        }

        ui.cbMinShortSide.onClick = function () {
            syncUIState(ui);
            refreshDialogPreview(ui);
        };

        ui.cbCenterLine.onClick = function () {
            syncUIState(ui);
            refreshDialogPreview(ui);
        };

        ui.minShortSideSlider.onChanging = function () {
            ui.minShortSideInput.text = roundTo1(ui.minShortSideSlider.value).toFixed(1);
            /* 結果のプレビューはドラッグ中は重いので、離したとき（onChange）に作る / build the heavy result preview on release */
            if (!ui.cbPreview.value) refreshDialogPreview(ui);
        };

        ui.minShortSideSlider.onChange = function () {
            if (ui.cbPreview.value) refreshDialogPreview(ui);
        };

        ui.minShortSideInput.onChange = function () {
            var minShortSideValue = parseFloat(ui.minShortSideInput.text);
            if (isNaN(minShortSideValue)) minShortSideValue = ui.minShortSideSlider.value;
            if (minShortSideValue < ui.SHORT_MIN) minShortSideValue = ui.SHORT_MIN;
            if (minShortSideValue > ui.SHORT_MAX) minShortSideValue = ui.SHORT_MAX;
            ui.minShortSideSlider.value = minShortSideValue;
            ui.minShortSideInput.text = roundTo1(minShortSideValue).toFixed(1);
            refreshDialogPreview(ui);
        };

        ui.rbConnectNone.onClick = function () {
            selectConnectRadio(ui.rbConnectNone);
            syncUIState(ui);
            refreshDialogPreview(ui);
        };

        ui.rbConnectAll.onClick = function () {
            selectConnectRadio(ui.rbConnectAll);
            syncUIState(ui);

            // 連結処理時は線幅を「最小」に強制
            ui.rbStrokeMin.value = true;
            ui.rbStrokeMax.value = false;
            ui.rbStrokeAvg.value = false;
            ui.rbStrokeCustom.value = false;
            refreshDialogPreview(ui);
        };

        ui.rbConnectGrid.onClick = function () {
            selectConnectRadio(ui.rbConnectGrid);
            syncUIState(ui);
            ui.rbStrokeCustom.value = true;
            syncUIState(ui);
            ui.cbCommonStroke.value = true;
            refreshDialogPreview(ui);
        };

        ui.rbStrokeMax.onClick = function () { syncUIState(ui); refreshDialogPreview(ui); };
        ui.rbStrokeMin.onClick = function () { syncUIState(ui); refreshDialogPreview(ui); };
        ui.rbStrokeAvg.onClick = function () { syncUIState(ui); refreshDialogPreview(ui); };
        ui.rbStrokeCustom.onClick = function () {
            syncUIState(ui);
            ui.cbCommonStroke.value = true;
            refreshDialogPreview(ui);
        };

        /* 見た目が変わる設定は、結果のプレビュー中なら作り直す（グループ化・元のレイヤーへ戻すは見た目が変わらない）
           settings that change the result refresh the preview while it is on */
        function refreshResultPreviewIfOn() {
            if (ui.cbPreview.value) refreshDialogPreview(ui);
        }
        ui.cbAngleCorrect.onClick = refreshResultPreviewIfOn;
        ui.cbOuterRect.onClick = refreshResultPreviewIfOn;
        ui.cbPrintBlack.onClick = refreshResultPreviewIfOn;
        ui.cbCommonStroke.onClick = refreshResultPreviewIfOn;
        ui.customStrokeInput.onChange = refreshResultPreviewIfOn;
        ui.customStrokeStepper.stepOptions.onStep = refreshResultPreviewIfOn;

        ui.cbPreview.onClick = function () { refreshDialogPreview(ui); };

        ui.btnOutlineToggle.onClick = function () {
            try {
                app.executeMenuCommand('preview');
                ui.isOutlineMode = !ui.isOutlineMode;
                ui.btnOutlineToggle.text = ui.isOutlineMode ? getLabel('btnOutlineOff') : getLabel('btnOutlineOn');
            } catch (e) { }
        };
    }

    /* オプション設定用ダイアログを表示 / Show options dialog */
    function showOptionDialog() {
        var dialog = new Window('dialog', getLabel('dialogTitle'));
        setupWindow(dialog);

        var ui = buildOptionDialogUI(dialog);

        /* イベント配線 / Bind dialog events */
        bindOptionDialogEvents(ui);

        /* 初期状態の同期 / Synchronize initial UI state */
        initializeOptionDialogState(ui);

        addVersionFooter(dialog);
        prepareDialogWindow(dialog, SCRIPT_NAME);
        var dialogResult = dialog.show();

        /* プレビューを片付けて選択を戻す（隠した元を先に表示に戻さないと選択できない）
           clean up the previews and restore the selection (hidden originals cannot be selected) */
        clearResultPreview(ui);
        clearExclusionPreviewLayer();
        restoreSelectionSafely(ui.snapshotSelection);
        app.redraw();

        if (dialogResult !== 1) return null;

        return readOptionDialogValues(ui);
    }

    // =========================================
    // 中心線描画処理 / Center Line Drawing
    // =========================================

    /* 長方形を中心線に変換し、元の長方形を削除 / Convert rectangle into a center line and remove original */
    function convertRectToCenterLine(rect, correctRotation, minShortSidePt) {
        /* 回転補正：最初の辺の角度を測り、最寄りの 90° 軸（水平 0/180、垂直 90/270）から
           0.5°〜10° 以内のずれなら、その軸にスナップする
           Rotation correction: measure first-edge angle and, if it deviates 0.5°–10° from
           the nearest 90° axis (horizontal 0/180, vertical 90/270), snap to that axis */
        if (correctRotation && rect.pathPoints.length === 4) {
            var firstAnchor = rect.pathPoints[0].anchor;
            var secondAnchor = rect.pathPoints[1].anchor;

            var deltaX = secondAnchor[0] - firstAnchor[0];
            var deltaY = secondAnchor[1] - firstAnchor[1];
            var angleRad = Math.atan2(deltaY, deltaX);
            var angleDeg = angleRad * 180 / Math.PI;
            if (angleDeg < 0) angleDeg += 360;

            var nearestAxisDeg = Math.round(angleDeg / 90) * 90;
            var deviationDeg = angleDeg - nearestAxisDeg;
            var absDeviationDeg = Math.abs(deviationDeg);

            if (absDeviationDeg >= 0.5 && absDeviationDeg <= 10) {
                rect.rotate(-deviationDeg);
            }
        }

        /* 補正後にバウンディングボックスを取得 / Get bounding box after correction */
        var bounds = rect.geometricBounds;
        var left = bounds[0], top = bounds[1], right = bounds[2], bottom = bounds[3];
        var rectWidth = right - left;
        var rectHeight = top - bottom;

        /* 正方形に近い場合は除外（5%未満の差）/ Skip near-square shapes (<5% diff) */
        var diffRatio = Math.abs(rectWidth - rectHeight) / Math.max(rectWidth, rectHeight);
        if (diffRatio < 0.05) return null;
        /* 短辺×1.5 ＞ 長辺の場合は除外 / Skip when short × 1.5 > long */
        var shortSide = Math.min(rectWidth, rectHeight);
        var longSide = Math.max(rectWidth, rectHeight);
        if (shortSide * 1.5 > longSide) return null;
        /* 短辺が指定値未満の場合は除外（指定値以降のみ直線化） / Skip when short side is below the threshold (only linearize at/above) */
        if (typeof minShortSidePt === "number" && shortSide < minShortSidePt) return null;

        /* 中心線を生成 / Create center line */
        var centerLine = createGeneratedPathItem();
        centerLine.stroked = true;
        centerLine.filled = false;
        centerLine.strokeColor = rect.fillColor;

        var startPoint = centerLine.pathPoints.add();
        var endPoint = centerLine.pathPoints.add();

        if (rectHeight <= rectWidth) {
            /* 横長：中央に水平線 / Horizontal: draw horizontal line at center */
            var centerY = (top + bottom) / 2;
            startPoint.anchor = [left, centerY];
            endPoint.anchor = [right, centerY];
        } else {
            /* 縦長：中央に垂直線 / Vertical: draw vertical line at center */
            var centerX = (left + right) / 2;
            startPoint.anchor = [centerX, top];
            endPoint.anchor = [centerX, bottom];
        }

        centerLine.strokeWidth = (rectHeight <= rectWidth) ? rectHeight : rectWidth;

        startPoint.leftDirection = startPoint.anchor;
        startPoint.rightDirection = startPoint.anchor;
        endPoint.leftDirection = endPoint.anchor;
        endPoint.rightDirection = endPoint.anchor;

        removePageItemSafely(rect);
        return centerLine;
    }

    /* 太さが混在するときの代表値を取得（"custom" 指定時は customWidth を返す）
       Pick a representative stroke width when widths differ ("custom" returns customWidth) */
    function getRepresentativeStrokeWidth(lines, strategy, customWidth) {
        if (strategy === "custom" && typeof customWidth === "number" && customWidth > 0) {
            return customWidth;
        }
        var initialStrokeWidth = lines[0].strokeWidth;
        if (strategy === "min") {
            var minimumStrokeWidth = initialStrokeWidth;
            for (var lineIndex = 1; lineIndex < lines.length; lineIndex++) {
                if (lines[lineIndex].strokeWidth < minimumStrokeWidth) minimumStrokeWidth = lines[lineIndex].strokeWidth;
            }
            return minimumStrokeWidth;
        } else if (strategy === "avg") {
            var sum = 0;
            for (var averageLineIndex = 0; averageLineIndex < lines.length; averageLineIndex++) {
                sum += lines[averageLineIndex].strokeWidth;
            }
            return sum / lines.length;
        }
        /* default: max */
        var maximumStrokeWidth = initialStrokeWidth;
        for (var maximumLineIndex = 1; maximumLineIndex < lines.length; maximumLineIndex++) {
            if (lines[maximumLineIndex].strokeWidth > maximumStrokeWidth) maximumStrokeWidth = lines[maximumLineIndex].strokeWidth;
        }
        return maximumStrokeWidth;
    }

    /* 生成結果の線幅を共通化（コンパウンド／グループ内のサブパスも対象）
       Make stroke width common across generated results (recurses into compounds and groups) */

    function applyCommonStrokeWidth(items, strategy, customWidth) {
        if (!items || items.length === 0) return;

        var strokeItems = [];
        function collectStrokedRecursive(item) {
            try {
                if (item.typename === 'PathItem') {
                    if (item.stroked) strokeItems.push(item);
                } else if (item.typename === 'CompoundPathItem') {
                    for (var compoundPathIndex = 0; compoundPathIndex < item.pathItems.length; compoundPathIndex++) {
                        collectStrokedRecursive(item.pathItems[compoundPathIndex]);
                    }
                } else if (item.typename === 'GroupItem') {
                    for (var groupPageItemIndex = 0; groupPageItemIndex < item.pageItems.length; groupPageItemIndex++) {
                        collectStrokedRecursive(item.pageItems[groupPageItemIndex]);
                    }
                }
            } catch (e) { }
        }
        for (var itemIndex = 0; itemIndex < items.length; itemIndex++) {
            if (items[itemIndex]) collectStrokedRecursive(items[itemIndex]);
        }
        if (strokeItems.length === 0) return;

        var commonWidth = getRepresentativeStrokeWidth(strokeItems, strategy, customWidth);
        for (var strokeItemIndex = 0; strokeItemIndex < strokeItems.length; strokeItemIndex++) {
            try { strokeItems[strokeItemIndex].strokeWidth = commonWidth; } catch (e) { }
        }
    }

    /* 生成結果の線色を印刷用の黒（C0 M0 Y0 K100）に統一
       Apply print black (C0 M0 Y0 K100) to generated result strokes */
    function applyPrintBlackStroke(items) {
        if (!items || items.length === 0) return;

        var printBlackColor = createPrintBlackColor();

        function applyBlackRecursive(item) {
            try {
                if (item.typename === 'PathItem') {
                    item.stroked = true;
                    item.strokeColor = printBlackColor;
                } else if (item.typename === 'CompoundPathItem') {
                    for (var compoundPathIndex = 0; compoundPathIndex < item.pathItems.length; compoundPathIndex++) {
                        applyBlackRecursive(item.pathItems[compoundPathIndex]);
                    }
                } else if (item.typename === 'GroupItem') {
                    for (var groupItemIndex = 0; groupItemIndex < item.pageItems.length; groupItemIndex++) {
                        applyBlackRecursive(item.pageItems[groupItemIndex]);
                    }
                }
            } catch (e) { }
        }

        for (var itemIndex = 0; itemIndex < items.length; itemIndex++) {
            if (items[itemIndex]) applyBlackRecursive(items[itemIndex]);
        }
    }

    /* 4本の中心線が「#」状に交差していれば、交点を頂点とする長方形に変換
       If 4 center lines form a "#" shape, convert into a rectangle whose corners are the intersections */
    function tryConnectFourLinesIntoRect(lines, strokeStrategy, customWidth) {
        if (!lines || lines.length !== 4) return null;

        var EPS = 0.01;
        var horizontalLineInfos = [];
        var verticalLineInfos = [];

        for (var lineIndex = 0; lineIndex < 4; lineIndex++) {
            var lineItem = lines[lineIndex];
            if (!lineItem.pathPoints || lineItem.pathPoints.length !== 2) return null;
            var startAnchor = lineItem.pathPoints[0].anchor;
            var endAnchor = lineItem.pathPoints[1].anchor;
            if (Math.abs(startAnchor[1] - endAnchor[1]) < EPS) {
                horizontalLineInfos.push({
                    y: (startAnchor[1] + endAnchor[1]) / 2,
                    xMin: Math.min(startAnchor[0], endAnchor[0]),
                    xMax: Math.max(startAnchor[0], endAnchor[0]),
                    line: lineItem
                });
            } else if (Math.abs(startAnchor[0] - endAnchor[0]) < EPS) {
                verticalLineInfos.push({
                    x: (startAnchor[0] + endAnchor[0]) / 2,
                    yMin: Math.min(startAnchor[1], endAnchor[1]),
                    yMax: Math.max(startAnchor[1], endAnchor[1]),
                    line: lineItem
                });
            } else {
                return null;
            }
        }

        if (horizontalLineInfos.length !== 2 || verticalLineInfos.length !== 2) return null;

        /* 各 H が両 V の x を内包し、各 V が両 H の y を内包しているか
           Each H must span across both Vs in x; each V across both Hs in y */
        var firstVerticalX = verticalLineInfos[0].x;
        var secondVerticalX = verticalLineInfos[1].x;
        var firstHorizontalY = horizontalLineInfos[0].y;
        var secondHorizontalY = horizontalLineInfos[1].y;
        var xMin = Math.min(firstVerticalX, secondVerticalX);
        var xMax = Math.max(firstVerticalX, secondVerticalX);
        var yMin = Math.min(firstHorizontalY, secondHorizontalY);
        var yMax = Math.max(firstHorizontalY, secondHorizontalY);

        for (var horizontalIndex = 0; horizontalIndex < 2; horizontalIndex++) {
            if (horizontalLineInfos[horizontalIndex].xMin > xMin + EPS || horizontalLineInfos[horizontalIndex].xMax < xMax - EPS) return null;
        }
        for (var verticalIndex = 0; verticalIndex < 2; verticalIndex++) {
            if (verticalLineInfos[verticalIndex].yMin > yMin + EPS || verticalLineInfos[verticalIndex].yMax < yMax - EPS) return null;
        }

        /* 交点を頂点とする閉じた長方形を生成 / Create closed rectangle through intersections */
        var rectanglePath = createGeneratedPathItem();
        rectanglePath.closed = true;
        rectanglePath.stroked = lines[0].stroked;
        rectanglePath.strokeColor = lines[0].strokeColor;
        rectanglePath.strokeWidth = getRepresentativeStrokeWidth(lines, strokeStrategy, customWidth);
        rectanglePath.filled = false;

        var corners = [
            [xMin, yMax],
            [xMax, yMax],
            [xMax, yMin],
            [xMin, yMin]
        ];
        for (var cornerIndex = 0; cornerIndex < 4; cornerIndex++) {
            var cornerPoint = rectanglePath.pathPoints.add();
            cornerPoint.anchor = corners[cornerIndex];
            cornerPoint.leftDirection = corners[cornerIndex];
            cornerPoint.rightDirection = corners[cornerIndex];
        }

        for (var removeLineIndex = 0; removeLineIndex < lines.length; removeLineIndex++) {
            removePageItemSafely(lines[removeLineIndex]);
        }

        return rectanglePath;
    }

    /* 3本（2H+1V または 1H+2V）の中心線をコの字型の開いたパスに変換
       Convert 3 lines (2H+1V or 1H+2V) into an open U-shape path */
    function tryConnectThreeLinesIntoUShape(lines, strokeStrategy, customWidth) {
        if (!lines || lines.length !== 3) return null;

        var EPS = 0.01;
        var horizontalLineInfos = [], verticalLineInfos = [];

        for (var lineIndex = 0; lineIndex < 3; lineIndex++) {
            var lineItem = lines[lineIndex];
            if (!lineItem.pathPoints || lineItem.pathPoints.length !== 2) return null;
            var startAnchor = lineItem.pathPoints[0].anchor;
            var endAnchor = lineItem.pathPoints[1].anchor;
            if (Math.abs(startAnchor[1] - endAnchor[1]) < EPS) {
                horizontalLineInfos.push({ y: (startAnchor[1] + endAnchor[1]) / 2, xMin: Math.min(startAnchor[0], endAnchor[0]), xMax: Math.max(startAnchor[0], endAnchor[0]) });
            } else if (Math.abs(startAnchor[0] - endAnchor[0]) < EPS) {
                verticalLineInfos.push({ x: (startAnchor[0] + endAnchor[0]) / 2, yMin: Math.min(startAnchor[1], endAnchor[1]), yMax: Math.max(startAnchor[1], endAnchor[1]) });
            } else {
                return null;
            }
        }

        var anchors = null;

        if (horizontalLineInfos.length === 2 && verticalLineInfos.length === 1) {
            /* 2H + 1V：V は両 H に交差し、両 H の x 範囲の片端付近にある
               V crosses both Hs and sits near one extreme of the H x-range */
            var verticalLineInfo = verticalLineInfos[0];
            var firstHorizontalY = horizontalLineInfos[0].y;
            var secondHorizontalY = horizontalLineInfos[1].y;
            var yMin = Math.min(firstHorizontalY, secondHorizontalY);
            var yMax = Math.max(firstHorizontalY, secondHorizontalY);
            if (verticalLineInfo.yMin > yMin + EPS || verticalLineInfo.yMax < yMax - EPS) return null;
            for (var horizontalIndex = 0; horizontalIndex < 2; horizontalIndex++) {
                if (horizontalLineInfos[horizontalIndex].xMin > verticalLineInfo.x + EPS || horizontalLineInfos[horizontalIndex].xMax < verticalLineInfo.x - EPS) return null;
            }
            var horizontalXMin = Math.min(horizontalLineInfos[0].xMin, horizontalLineInfos[1].xMin);
            var horizontalXMax = Math.max(horizontalLineInfos[0].xMax, horizontalLineInfos[1].xMax);
            var openEndX = (Math.abs(verticalLineInfo.x - horizontalXMin) < Math.abs(verticalLineInfo.x - horizontalXMax)) ? horizontalXMax : horizontalXMin;
            anchors = [
                [openEndX, firstHorizontalY],
                [verticalLineInfo.x, firstHorizontalY],
                [verticalLineInfo.x, secondHorizontalY],
                [openEndX, secondHorizontalY]
            ];
        } else if (horizontalLineInfos.length === 1 && verticalLineInfos.length === 2) {
            /* 1H + 2V：H は両 V に交差し、両 V の y 範囲の片端付近にある
               H crosses both Vs and sits near one extreme of the V y-range */
            var horizontalLineInfo = horizontalLineInfos[0];
            var firstVerticalX = verticalLineInfos[0].x;
            var secondVerticalX = verticalLineInfos[1].x;
            var xMin = Math.min(firstVerticalX, secondVerticalX);
            var xMax = Math.max(firstVerticalX, secondVerticalX);
            if (horizontalLineInfo.xMin > xMin + EPS || horizontalLineInfo.xMax < xMax - EPS) return null;
            for (var verticalIndex = 0; verticalIndex < 2; verticalIndex++) {
                if (verticalLineInfos[verticalIndex].yMin > horizontalLineInfo.y + EPS || verticalLineInfos[verticalIndex].yMax < horizontalLineInfo.y - EPS) return null;
            }
            var verticalYMin = Math.min(verticalLineInfos[0].yMin, verticalLineInfos[1].yMin);
            var verticalYMax = Math.max(verticalLineInfos[0].yMax, verticalLineInfos[1].yMax);
            var openEndY = (Math.abs(horizontalLineInfo.y - verticalYMin) < Math.abs(horizontalLineInfo.y - verticalYMax)) ? verticalYMax : verticalYMin;
            anchors = [
                [firstVerticalX, openEndY],
                [firstVerticalX, horizontalLineInfo.y],
                [secondVerticalX, horizontalLineInfo.y],
                [secondVerticalX, openEndY]
            ];
        } else {
            return null;
        }

        var path = createGeneratedPathItem();
        path.closed = false;
        path.stroked = lines[0].stroked;
        path.strokeColor = lines[0].strokeColor;
        path.strokeWidth = getRepresentativeStrokeWidth(lines, strokeStrategy, customWidth);
        path.filled = false;

        for (var anchorIndex = 0; anchorIndex < anchors.length; anchorIndex++) {
            var pathPoint = path.pathPoints.add();
            pathPoint.anchor = anchors[anchorIndex];
            pathPoint.leftDirection = anchors[anchorIndex];
            pathPoint.rightDirection = anchors[anchorIndex];
        }

        for (var removeIndex = 0; removeIndex < lines.length; removeIndex++) {
            removePageItemSafely(lines[removeIndex]);
        }

        return path;
    }

    /* 2本（1H+1V）の中心線をL字型の開いたパスに変換
       Convert 2 lines (1H+1V) into an open L-shape path */
    function tryConnectTwoLinesIntoLShape(lines, strokeStrategy, customWidth) {
        if (!lines || lines.length !== 2) return null;

        var EPS = 0.01;
        var horizontalLineInfos = [], verticalLineInfos = [];

        for (var lineIndex = 0; lineIndex < 2; lineIndex++) {
            var lineItem = lines[lineIndex];
            if (!lineItem.pathPoints || lineItem.pathPoints.length !== 2) return null;
            var startAnchor = lineItem.pathPoints[0].anchor;
            var endAnchor = lineItem.pathPoints[1].anchor;
            if (Math.abs(startAnchor[1] - endAnchor[1]) < EPS) {
                horizontalLineInfos.push({ y: (startAnchor[1] + endAnchor[1]) / 2, xMin: Math.min(startAnchor[0], endAnchor[0]), xMax: Math.max(startAnchor[0], endAnchor[0]) });
            } else if (Math.abs(startAnchor[0] - endAnchor[0]) < EPS) {
                verticalLineInfos.push({ x: (startAnchor[0] + endAnchor[0]) / 2, yMin: Math.min(startAnchor[1], endAnchor[1]), yMax: Math.max(startAnchor[1], endAnchor[1]) });
            } else {
                return null;
            }
        }

        if (horizontalLineInfos.length !== 1 || verticalLineInfos.length !== 1) return null;

        var horizontalLineInfo = horizontalLineInfos[0];
        var verticalLineInfo = verticalLineInfos[0];

        /* 交差していること / Must intersect */
        if (horizontalLineInfo.xMin > verticalLineInfo.x + EPS || horizontalLineInfo.xMax < verticalLineInfo.x - EPS) return null;
        if (verticalLineInfo.yMin > horizontalLineInfo.y + EPS || verticalLineInfo.yMax < horizontalLineInfo.y - EPS) return null;

        var farEndY = (Math.abs(horizontalLineInfo.y - verticalLineInfo.yMin) < Math.abs(horizontalLineInfo.y - verticalLineInfo.yMax)) ? verticalLineInfo.yMax : verticalLineInfo.yMin;
        var farEndX = (Math.abs(verticalLineInfo.x - horizontalLineInfo.xMin) < Math.abs(verticalLineInfo.x - horizontalLineInfo.xMax)) ? horizontalLineInfo.xMax : horizontalLineInfo.xMin;

        var anchors = [
            [verticalLineInfo.x, farEndY],
            [verticalLineInfo.x, horizontalLineInfo.y],
            [farEndX, horizontalLineInfo.y]
        ];

        var path = createGeneratedPathItem();
        path.closed = false;
        path.stroked = lines[0].stroked;
        path.strokeColor = lines[0].strokeColor;
        path.strokeWidth = getRepresentativeStrokeWidth(lines, strokeStrategy, customWidth);
        path.filled = false;

        for (var anchorIndex = 0; anchorIndex < anchors.length; anchorIndex++) {
            var pathPoint = path.pathPoints.add();
            pathPoint.anchor = anchors[anchorIndex];
            pathPoint.leftDirection = anchors[anchorIndex];
            pathPoint.rightDirection = anchors[anchorIndex];
        }

        for (var removeIndex = 0; removeIndex < lines.length; removeIndex++) {
            removePageItemSafely(lines[removeIndex]);
        }

        return path;
    }

    /* Pathfinder Divide の Live Effect を XML で適用するヘルパー
       Helper to apply a Pathfinder Divide Live Effect via XML */
    function applyPathfinderDivideEffect(item, removeUnpainted, expandAppearance) {
        var shouldRemoveUnpainted = (removeUnpainted !== false);
        var shouldExpandAppearance = (expandAppearance === true);
        var values = [
            5,                         /* Command: Divide */
            1,                         /* ConvertCustom */
            shouldRemoveUnpainted ? 1 : 0,
            0.5,                       /* Mix */
            10,                        /* Precision */
            1,                         /* RemovePoints */
            'Divide'
        ];
        var xml = ('<LiveEffect name="Adobe Pathfinder" isPre="1"><Dict data="I Command #1 B ConvertCustom #2 B ExtractUnpainted #3 R Mix #4 R Precision #5 B RemovePoints #6"><Entry name="DisplayString" value="#7" valueType="S"/></Dict></LiveEffect>')
            .replace(/#(\d+)/g, function (_, n) { return values[parseInt(n, 10) - 1]; });

        item.applyEffect(xml);
        if (shouldExpandAppearance) app.executeMenuCommand("expandStyle");
    }

    /* PageItem 内のすべての PathItem に再帰的に処理を適用
       Recursively apply a callback to every PathItem inside a PageItem */
    function walkPathItemsRecursive(item, callback) {
        try {
            if (item.typename === 'PathItem') {
                callback(item);
            } else if (item.typename === 'CompoundPathItem') {
                for (var compoundPathIndex = 0; compoundPathIndex < item.pathItems.length; compoundPathIndex++) {
                    callback(item.pathItems[compoundPathIndex]);
                }
            } else if (item.typename === 'GroupItem') {
                for (var groupItemIndex = 0; groupItemIndex < item.pageItems.length; groupItemIndex++) {
                    walkPathItemsRecursive(item.pageItems[groupItemIndex], callback);
                }
            }
        } catch (e) { }
    }

    /* 現在の選択内のすべてのパスを塗りなし・線ありに整える
       Restore no-fill / stroked appearance for all paths in the current selection */
    function restoreNoFillStrokeToCurrentSelection(strokeColor, strokeWidth) {
        for (var selectionIndex = 0; selectionIndex < app.selection.length; selectionIndex++) {
            walkPathItemsRecursive(app.selection[selectionIndex], function (pathItem) {
                pathItem.filled = false;
                pathItem.stroked = true;
                if (strokeColor) {
                    try { pathItem.strokeColor = strokeColor; } catch (e) { }
                }
                if (strokeWidth !== null && strokeWidth !== undefined) {
                    pathItem.strokeWidth = strokeWidth;
                }
            });
        }
    }

    /* 選択中のアピアランスをアウトライン統合し、塗りなし・線ありに戻す
       Union the selected appearance into outlines, then restore no-fill / stroked paths */
    function outlineUnionCurrentSelection(strokeColor, strokeWidth) {
        app.executeMenuCommand('Adobe New Fill Shortcut');
        app.executeMenuCommand('expandStyle');
        app.executeMenuCommand('Live Pathfinder Add');
        app.executeMenuCommand('expandStyle');

        restoreNoFillStrokeToCurrentSelection(strokeColor, strokeWidth);
    }

    /* 5本以上の中心線をグループ化し、Pathfinder Divide で分割後、
       新規塗り・展開・Pathfinder Add・再展開を経てアウトラインに統合する。
       展開後の選択結果に対して、塗りなし・線ありを再設定する。
       Group 5+ center lines, split them with Pathfinder Divide,
       then unify the outline through new fill, expand, Pathfinder Add, and expand again.
       Restore no-fill / stroked appearance on the expanded selection result. */
    function tryConnectManyLinesIntoOutline(lines, strokeStrategy, commonStrokeWidth, customWidth) {
        if (!lines || lines.length < 5) return null;

        var doc = app.activeDocument;
        var representativeStrokeWidth = (commonStrokeWidth !== null && commonStrokeWidth !== undefined)
            ? commonStrokeWidth
            : getRepresentativeStrokeWidth(lines, strokeStrategy, customWidth);
        var representativeStrokeColor = lines[0].strokeColor;

        /* 生成専用レイヤー上でグループ化し、ロックされた親レイヤー／activeLayer に依存しない
           Group on the dedicated generated layer to avoid relying on locked parent layers or activeLayer */
        var groupParent = ensureGeneratedWorkLayer();

        /* 1. 線をすべて1つのグループに集める / Move all lines into a single group */
        var group = createGeneratedGroup();
        for (var lineIndex = lines.length - 1; lineIndex >= 0; lineIndex--) {
            movePageItemSafely(lines[lineIndex], group, ElementPlacement.PLACEATBEGINNING);
        }

        /* 2. Live Effect の Pathfinder Divide を適用（交差点で分割）
           Apply Pathfinder Divide as a Live Effect to split at intersections */
        applyPathfinderDivideEffect(group, false, false);

        /* 3. グループを選択状態にする / Make the group the current selection */
        app.selection = null;
        group.selected = true;
        app.redraw();

        /* 4. アウトライン統合し、現在の選択結果に対して塗りなし・線ありを再設定
           Union outlines, then clear fills and restore strokes on the current selection result */
        outlineUnionCurrentSelection(representativeStrokeColor, representativeStrokeWidth);

        /* 5. グループ内が単一要素なら親に昇格、複数要素なら包むグループのまま返す
           If the group contains a single child, promote it; otherwise return the group */
        var result = group;
        try {
            if (group.pageItems.length === 1) {
                result = group.pageItems[0];
                movePageItemSafely(result, groupParent, ElementPlacement.PLACEATEND);
                removePageItemSafely(group);
            }
        } catch (e) { }

        return result;
    }

    /* クラスタを格子状に整列：水平線は X レンジ全体、垂直線は Y レンジ全体に伸ばし、線端は突出端で揃える
       Align a cluster into a grid: extend H lines to full X range, V lines to full Y range, with projecting end caps */
    function tryAlignClusterAsGrid(lines) {
        if (!lines || lines.length < 4) return null;

        var horizontalInfos = [];
        var verticalInfos = [];
        for (var lineIndex = 0; lineIndex < lines.length; lineIndex++) {
            var lineItem = lines[lineIndex];
            if (!lineItem.pathPoints || lineItem.pathPoints.length !== 2) continue;
            var startAnchor = lineItem.pathPoints[0].anchor;
            var endAnchor = lineItem.pathPoints[1].anchor;
            var deltaX = Math.abs(startAnchor[0] - endAnchor[0]);
            var deltaY = Math.abs(startAnchor[1] - endAnchor[1]);
            if (deltaX >= deltaY) {
                horizontalInfos.push({ path: lineItem, y: (startAnchor[1] + endAnchor[1]) / 2 });
            } else {
                verticalInfos.push({ path: lineItem, x: (startAnchor[0] + endAnchor[0]) / 2 });
            }
        }
        if (horizontalInfos.length < 2 || verticalInfos.length < 2) return null;

        var minX = verticalInfos[0].x, maxX = verticalInfos[0].x;
        for (var verticalInfoIndex = 1; verticalInfoIndex < verticalInfos.length; verticalInfoIndex++) {
            if (verticalInfos[verticalInfoIndex].x < minX) minX = verticalInfos[verticalInfoIndex].x;
            if (verticalInfos[verticalInfoIndex].x > maxX) maxX = verticalInfos[verticalInfoIndex].x;
        }
        var minY = horizontalInfos[0].y, maxY = horizontalInfos[0].y;
        for (var horizontalInfoIndex = 1; horizontalInfoIndex < horizontalInfos.length; horizontalInfoIndex++) {
            if (horizontalInfos[horizontalInfoIndex].y < minY) minY = horizontalInfos[horizontalInfoIndex].y;
            if (horizontalInfos[horizontalInfoIndex].y > maxY) maxY = horizontalInfos[horizontalInfoIndex].y;
        }

        function setLineEndpoints(pathItem, anchorA, anchorB) {
            pathItem.pathPoints[0].anchor = anchorA;
            pathItem.pathPoints[0].leftDirection = anchorA;
            pathItem.pathPoints[0].rightDirection = anchorA;
            pathItem.pathPoints[1].anchor = anchorB;
            pathItem.pathPoints[1].leftDirection = anchorB;
            pathItem.pathPoints[1].rightDirection = anchorB;
        }

        for (var horizontalLineIndex = 0; horizontalLineIndex < horizontalInfos.length; horizontalLineIndex++) {
            var horizontalPath = horizontalInfos[horizontalLineIndex].path;
            setStrokeCapSafely(horizontalPath, StrokeCap.PROJECTINGENDCAP);
            setLineEndpoints(horizontalPath, [minX, horizontalInfos[horizontalLineIndex].y], [maxX, horizontalInfos[horizontalLineIndex].y]);
        }
        /* Illustrator は Y 上方向が正 / Illustrator Y axis points up */
        var topY = Math.max(minY, maxY);
        var bottomY = Math.min(minY, maxY);
        for (var verticalLineIndex = 0; verticalLineIndex < verticalInfos.length; verticalLineIndex++) {
            var verticalPath = verticalInfos[verticalLineIndex].path;
            setStrokeCapSafely(verticalPath, StrokeCap.PROJECTINGENDCAP);
            setLineEndpoints(verticalPath, [verticalInfos[verticalLineIndex].x, topY], [verticalInfos[verticalLineIndex].x, bottomY]);
        }

        return lines;
    }

    /* 整列済みクラスタの最外周4本（top/bottom H と left/right V）を長方形に置換し、内側の線はそのまま残す
       Replace the outermost 4 lines (top/bottom H, left/right V) of an aligned cluster with a rectangle, keeping the inner lines */
    function convertOuterFrameToRect(lines, strokeStrategy, customWidth) {
        if (!lines || lines.length < 4) return null;

        var horizontalInfos = [];
        var verticalInfos = [];
        for (var lineIndex = 0; lineIndex < lines.length; lineIndex++) {
            var lineItem = lines[lineIndex];
            if (!lineItem || !lineItem.pathPoints || lineItem.pathPoints.length !== 2) continue;
            var startAnchor = lineItem.pathPoints[0].anchor;
            var endAnchor = lineItem.pathPoints[1].anchor;
            var deltaX = Math.abs(startAnchor[0] - endAnchor[0]);
            var deltaY = Math.abs(startAnchor[1] - endAnchor[1]);
            if (deltaX >= deltaY) {
                horizontalInfos.push({ path: lineItem, y: (startAnchor[1] + endAnchor[1]) / 2 });
            } else {
                verticalInfos.push({ path: lineItem, x: (startAnchor[0] + endAnchor[0]) / 2 });
            }
        }
        if (horizontalInfos.length < 2 || verticalInfos.length < 2) return null;

        var topHorizontalInfo = horizontalInfos[0];
        var bottomHorizontalInfo = horizontalInfos[0];
        for (var horizontalInfoIndex = 1; horizontalInfoIndex < horizontalInfos.length; horizontalInfoIndex++) {
            if (horizontalInfos[horizontalInfoIndex].y > topHorizontalInfo.y) topHorizontalInfo = horizontalInfos[horizontalInfoIndex];
            if (horizontalInfos[horizontalInfoIndex].y < bottomHorizontalInfo.y) bottomHorizontalInfo = horizontalInfos[horizontalInfoIndex];
        }
        var leftVerticalInfo = verticalInfos[0];
        var rightVerticalInfo = verticalInfos[0];
        for (var verticalInfoIndex = 1; verticalInfoIndex < verticalInfos.length; verticalInfoIndex++) {
            if (verticalInfos[verticalInfoIndex].x < leftVerticalInfo.x) leftVerticalInfo = verticalInfos[verticalInfoIndex];
            if (verticalInfos[verticalInfoIndex].x > rightVerticalInfo.x) rightVerticalInfo = verticalInfos[verticalInfoIndex];
        }

        var outerLines = [topHorizontalInfo.path, bottomHorizontalInfo.path, leftVerticalInfo.path, rightVerticalInfo.path];

        var minX = leftVerticalInfo.x;
        var maxX = rightVerticalInfo.x;
        var minY = bottomHorizontalInfo.y;
        var maxY = topHorizontalInfo.y;

        var rectanglePath = createGeneratedPathItem();
        rectanglePath.closed = true;
        rectanglePath.stroked = topHorizontalInfo.path.stroked;
        rectanglePath.strokeColor = topHorizontalInfo.path.strokeColor;
        rectanglePath.strokeWidth = getRepresentativeStrokeWidth(outerLines, strokeStrategy, customWidth);
        rectanglePath.filled = false;

        var corners = [
            [minX, maxY],
            [maxX, maxY],
            [maxX, minY],
            [minX, minY]
        ];
        for (var cornerIndex = 0; cornerIndex < 4; cornerIndex++) {
            var cornerPoint = rectanglePath.pathPoints.add();
            cornerPoint.anchor = corners[cornerIndex];
            cornerPoint.leftDirection = corners[cornerIndex];
            cornerPoint.rightDirection = corners[cornerIndex];
        }

        /* 内側線のみ残す（参照比較で外周4本を除外） / Keep only inner lines (exclude outer 4 by reference) */
        var remainingLines = [rectanglePath];
        for (var remainingLineIndex = 0; remainingLineIndex < lines.length; remainingLineIndex++) {
            var isOuterLine = false;
            for (var outerLineIndex = 0; outerLineIndex < outerLines.length; outerLineIndex++) {
                if (lines[remainingLineIndex] === outerLines[outerLineIndex]) { isOuterLine = true; break; }
            }
            if (!isOuterLine) remainingLines.push(lines[remainingLineIndex]);
        }

        for (var removeOuterLineIndex = 0; removeOuterLineIndex < outerLines.length; removeOuterLineIndex++) {
            removePageItemSafely(outerLines[removeOuterLineIndex]);
        }

        return remainingLines;
    }

    /* 軸並行な2線分が交差するか判定（端点接触も許容、tolerance で「少し届かない線」も交差扱い）
       Test whether 2 axis-aligned segments intersect (endpoint touch allowed; tolerance lets near-misses count as intersecting) */
    function intersectsAxisAligned(lnA, lnB, tolerance) {
        var EPS = (typeof tolerance === "number" && tolerance > 0) ? tolerance : 0.01;
        var firstLineStartAnchor = lnA.pathPoints[0].anchor;
        var firstLineEndAnchor = lnA.pathPoints[1].anchor;
        var secondLineStartAnchor = lnB.pathPoints[0].anchor;
        var secondLineEndAnchor = lnB.pathPoints[1].anchor;
        var isFirstLineHorizontal = Math.abs(firstLineStartAnchor[1] - firstLineEndAnchor[1]) < EPS;
        var isSecondLineHorizontal = Math.abs(secondLineStartAnchor[1] - secondLineEndAnchor[1]) < EPS;
        if (isFirstLineHorizontal === isSecondLineHorizontal) return false; /* 平行は非交差 / Parallel: not intersecting */
        var horizontalStartAnchor = isFirstLineHorizontal ? firstLineStartAnchor : secondLineStartAnchor;
        var horizontalEndAnchor = isFirstLineHorizontal ? firstLineEndAnchor : secondLineEndAnchor;
        var verticalStartAnchor = isFirstLineHorizontal ? secondLineStartAnchor : firstLineStartAnchor;
        var verticalEndAnchor = isFirstLineHorizontal ? secondLineEndAnchor : firstLineEndAnchor;
        var horizontalY = (horizontalStartAnchor[1] + horizontalEndAnchor[1]) / 2;
        var verticalX = (verticalStartAnchor[0] + verticalEndAnchor[0]) / 2;
        var horizontalXMin = Math.min(horizontalStartAnchor[0], horizontalEndAnchor[0]);
        var horizontalXMax = Math.max(horizontalStartAnchor[0], horizontalEndAnchor[0]);
        var verticalYMin = Math.min(verticalStartAnchor[1], verticalEndAnchor[1]);
        var verticalYMax = Math.max(verticalStartAnchor[1], verticalEndAnchor[1]);
        return (verticalX >= horizontalXMin - EPS && verticalX <= horizontalXMax + EPS &&
            horizontalY >= verticalYMin - EPS && horizontalY <= verticalYMax + EPS);
    }

    /* 中心線を交差連結成分でクラスタ分け（tolerance で許容幅を指定可）
       Cluster lines by intersection-connected components (optional tolerance for near-miss tolerance) */
    function clusterLinesByIntersection(lines, tolerance) {
        var lineCount = lines.length;
        var visited = [];
        for (var visitedIndex = 0; visitedIndex < lineCount; visitedIndex++) visited.push(false);
        var clusters = [];
        for (var startIndex = 0; startIndex < lineCount; startIndex++) {
            if (visited[startIndex]) continue;
            var cluster = [];
            var stack = [startIndex];
            visited[startIndex] = true;
            while (stack.length > 0) {
                var currentLineIndex = stack.pop();
                cluster.push(lines[currentLineIndex]);
                for (var compareLineIndex = 0; compareLineIndex < lineCount; compareLineIndex++) {
                    if (!visited[compareLineIndex] && intersectsAxisAligned(lines[currentLineIndex], lines[compareLineIndex], tolerance)) {
                        visited[compareLineIndex] = true;
                        stack.push(compareLineIndex);
                    }
                }
            }
            clusters.push(cluster);
        }
        return clusters;
    }

    /* 格子モード用のクラスタ許容幅：最大ストローク幅の3倍（最低5pt）。
       thin な線も拾えるよう floor を持たせる
       Grid-mode cluster tolerance: max stroke width × 3, floored at 5pt so thin lines still get coverage */
    function computeGridClusterTolerance(lines) {
        if (!lines || lines.length === 0) return 0;
        var maxStrokeWidth = 0;
        for (var lineIndex = 0; lineIndex < lines.length; lineIndex++) {
            try {
                if (lines[lineIndex].strokeWidth > maxStrokeWidth) maxStrokeWidth = lines[lineIndex].strokeWidth;
            } catch (e) { }
        }
        var tolerance = maxStrokeWidth * 3;
        if (tolerance < 5) tolerance = 5;
        return tolerance;
    }

    // =========================================
    // 実行フロー補助 / Execution Flow Helpers
    // =========================================

    /* 選択内容から処理対象の中心線を生成または収集
       Create or collect target center lines from the current selection */
    function buildTargetCenterLines(selectedItems, options) {
        var generatedCenterLines = [];

        if (options.enableCenterLine) {
            generatedCenterLines = convertSelectedRectanglesToCenterLines(selectedItems, options);
        } else {
            collectLinesRecursive(selectedItems, generatedCenterLines);
        }

        return generatedCenterLines;
    }

    /* 選択中の長方形を中心線化して返す
       Convert selected rectangles to center lines and return them */
    function convertSelectedRectanglesToCenterLines(selectedItems, options) {
        var generatedCenterLines = [];
        var rectangleItemsToProcess = [];
        collectRectsRecursive(selectedItems, rectangleItemsToProcess);

        for (var rectangleIndex = 0; rectangleIndex < rectangleItemsToProcess.length; rectangleIndex++) {
            var rectangleItem = rectangleItemsToProcess[rectangleIndex];
            var newLine = convertRectToCenterLine(rectangleItem, options.correctRotation, options.minShortSidePt);

            if (newLine) {
                // 生成レイヤーに統一（元レイヤーには戻さない）
                generatedCenterLines.push(newLine);
            }
        }

        return generatedCenterLines;
    }

    /* 生成済み中心線を連結モードに応じてクラスタ単位で処理
       Process generated center lines cluster-by-cluster according to connect mode */
    function processCenterLineClusters(generatedCenterLines, options) {
        if (!generatedCenterLines || generatedCenterLines.length === 0) return generatedCenterLines;

        var commonStrokeWidth = options.commonStroke
            ? getRepresentativeStrokeWidth(generatedCenterLines, options.strokeStrategy, options.customStrokeWidth)
            : null;
        var clusterTolerance = (options.connectMode === "grid")
            ? computeGridClusterTolerance(generatedCenterLines)
            : 0;
        var clusters = clusterLinesByIntersection(generatedCenterLines, clusterTolerance);
        var resultLines = [];

        for (var clusterIndex = 0; clusterIndex < clusters.length; clusterIndex++) {
            appendProcessedCluster(resultLines, clusters[clusterIndex], options, commonStrokeWidth);
        }

        return resultLines;
    }

    /* 1つのクラスタを処理し、結果配列へ追加
       Process one cluster and append its result to the output array */
    function appendProcessedCluster(resultLines, cluster, options, commonStrokeWidth) {
        var combined = null;
        var gridAligned = null;

        if (options.connectMode === "connect") {
            combined = connectClusterByLineCount(cluster, options, commonStrokeWidth);
        } else if (options.connectMode === "grid") {
            gridAligned = alignClusterAsGridResult(cluster, options);
        }

        if (combined) {
            resultLines.push(combined);
        } else if (gridAligned) {
            for (var gridLineIndex = 0; gridLineIndex < gridAligned.length; gridLineIndex++) {
                resultLines.push(gridAligned[gridLineIndex]);
            }
        } else {
            for (var clusterLineIndex = 0; clusterLineIndex < cluster.length; clusterLineIndex++) {
                resultLines.push(cluster[clusterLineIndex]);
            }
        }
    }

    /* 本数に応じてクラスタを結合
       Connect a cluster according to its line count */
    function connectClusterByLineCount(cluster, options, commonStrokeWidth) {
        if (cluster.length === 4) {
            return tryConnectFourLinesIntoRect(cluster, options.strokeStrategy, options.customStrokeWidth);
        }
        if (cluster.length === 3) {
            return tryConnectThreeLinesIntoUShape(cluster, options.strokeStrategy, options.customStrokeWidth);
        }
        if (cluster.length === 2) {
            return tryConnectTwoLinesIntoLShape(cluster, options.strokeStrategy, options.customStrokeWidth);
        }
        if (cluster.length >= 5) {
            return tryConnectManyLinesIntoOutline(cluster, options.strokeStrategy, commonStrokeWidth, options.customStrokeWidth);
        }
        return null;
    }

    /* クラスタを格子化し、必要に応じて外枠を長方形化
       Align a cluster as a grid and optionally convert its outer frame to a rectangle */
    function alignClusterAsGridResult(cluster, options) {
        var gridAligned = tryAlignClusterAsGrid(cluster);
        if (gridAligned && options.outerRect) {
            var withFrame = convertOuterFrameToRect(gridAligned, options.strokeStrategy, options.customStrokeWidth);
            if (withFrame) {
                gridAligned = withFrame;

                // 外枠長方形化後に「Convert to Shape」を適用
                try {
                    app.activeDocument.selection = gridAligned;
                    app.executeMenuCommand('Convert to Shape');
                } catch (e) { }
            }
        }
        return gridAligned;
    }

    /* 線幅・色などの仕上げ処理を適用
       Apply finishing options such as stroke width and print black */
    function applyFinishingOptions(generatedCenterLines, options) {
        if (options.commonStroke || options.strokeStrategy === "custom") {
            applyCommonStrokeWidth(generatedCenterLines, options.strokeStrategy, options.customStrokeWidth);
        }
        if (options.printBlack) {
            applyPrintBlackStroke(generatedCenterLines);
        }
    }

    /* 結果を選択状態にし、必要に応じて1つのグループにまとめる
       Select results and optionally wrap them into one group (and move all to generated layer) */
    function selectOrGroupResults(generatedCenterLines, options) {
        if (!generatedCenterLines || generatedCenterLines.length === 0) return;

        // すでに生成レイヤーに集約されている前提で、そのまま扱う
        if (options.groupResult && options.connectMode === "grid") {
            var resultGroup = groupGeneratedCenterLines(generatedCenterLines);
            app.activeDocument.selection = [resultGroup];
        } else {
            app.activeDocument.selection = generatedCenterLines;
        }
    }

    /* 生成結果を1つのグループへまとめる
       Wrap generated results into one group */
    function groupGeneratedCenterLines(generatedCenterLines) {
        var groupParent = getGeneratedResultGroupParent(generatedCenterLines);
        var resultGroup = createGeneratedGroup();

        for (var groupItemIndex = generatedCenterLines.length - 1; groupItemIndex >= 0; groupItemIndex--) {
            movePageItemSafely(generatedCenterLines[groupItemIndex], resultGroup, ElementPlacement.PLACEATBEGINNING);
        }

        return resultGroup;
    }

    /* 生成結果をまとめる親レイヤー／親グループを決定
       Determine parent layer/group for wrapping generated results */
    function getGeneratedResultGroupParent(generatedCenterLines) {
        return ensureGeneratedWorkLayer();
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    function main() {
        var savedActiveLayer = null;
        var savedActiveLayerLocked = false;
        var savedActiveLayerHidden = false;
        var savedTopLayer = null;
        var savedTopLayerLocked = false;
        var savedTopLayerHidden = false;
        try {
            if (app.documents.length === 0 || app.activeDocument.selection.length === 0) {
                alert(getLabel('alertNoSelection'));
                return;
            }

            /* activeLayer または最前面レイヤーがロック／非表示だと pathItems.add() 等で
               "Target layer cannot be modified" になることがあるため一時解除 */
            try {
                savedActiveLayer = app.activeDocument.activeLayer;
                savedActiveLayerLocked = savedActiveLayer.locked;
                savedActiveLayerHidden = !savedActiveLayer.visible;
                if (savedActiveLayerLocked) savedActiveLayer.locked = false;
                if (savedActiveLayerHidden) savedActiveLayer.visible = true;
            } catch (e) { }

            try {
                savedTopLayer = app.activeDocument.layers[0];
                if (savedTopLayer && savedTopLayer !== savedActiveLayer) {
                    savedTopLayerLocked = savedTopLayer.locked;
                    savedTopLayerHidden = !savedTopLayer.visible;
                    if (savedTopLayerLocked) savedTopLayer.locked = false;
                    if (savedTopLayerHidden) savedTopLayer.visible = true;
                }
            } catch (e) { }

            var originalLayer = app.activeDocument.activeLayer;

            var options = showOptionDialog();
            if (options === null) return;

            var selectedItems = app.activeDocument.selection;
            var generatedCenterLines = buildTargetCenterLines(selectedItems, options);

            if (generatedCenterLines.length > 0) {
                generatedCenterLines = processCenterLineClusters(generatedCenterLines, options);
                applyFinishingOptions(generatedCenterLines, options);
                selectOrGroupResults(generatedCenterLines, options);
                if (options.returnToOriginal && originalLayer) {
                    try {
                        var genLayer = app.activeDocument.layers.getByName(GENERATED_WORK_LAYER_NAME);
                        for (var i = genLayer.pageItems.length - 1; i >= 0; i--) {
                            movePageItemSafely(genLayer.pageItems[i], originalLayer, ElementPlacement.PLACEATEND);
                        }
                        genLayer.remove();
                    } catch (e) { }
                }
            }
        } catch (e) {
            alert(labelText('alertError') + "\n" + e);
        } finally {
            try {
                if (savedTopLayer && savedTopLayer !== savedActiveLayer) {
                    if (savedTopLayerLocked) savedTopLayer.locked = true;
                    if (savedTopLayerHidden) savedTopLayer.visible = false;
                }
            } catch (e) { }

            try {
                if (savedActiveLayer) {
                    if (savedActiveLayerLocked) savedActiveLayer.locked = true;
                    if (savedActiveLayerHidden) savedActiveLayer.visible = false;
                }
            } catch (e) { }
        }
    }

    main();
})();
