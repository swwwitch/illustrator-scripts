#target illustrator
#targetengine "RectangularGridReverseToolEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.RectangularGridReverseTool
Meta-Default-language=ja
Name=水平線・垂直線を長方形グリッドとして再構成
Name[en]=Rebuild horizontal and vertical lines into a grid
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.4.6
Release-Date=2026-04-27
Tags=table,表
X-com.swwwitch-Script-Name=RectangularGridReverseTool
X-com.swwwitch-Updated=2027-01-02
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RectangularGridReverseTool.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RectangularGridReverseTool.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n4f290b420561
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/table/RectangularGridReverseTool.jsx
Description-BEGIN
[ja]
選択した水平線・垂直線（外枠の長方形を含む）を解析し、長方形グリッドとして組み直します。
罫線の端を交点にそろえ、行・列の間隔を均等にして、結合セルを含む表も整った格子にします。
[en]
Analyzes the selected horizontal and vertical lines (including an outer-frame rectangle) and rebuilds them into a rectangular grid.
Line ends are snapped to the intersections and rows and columns are evenly spaced, so even tables with merged cells become a regular lattice.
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
    "Version": "1.4.6",
    "Name": "水平線・垂直線を長方形グリッドとして再構成",
    "X-com.swwwitch-Script-Name": "RectangularGridReverseTool",
    "X-com.swwwitch-Updated": "2027-01-02",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RectangularGridReverseTool.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RectangularGridReverseTool.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n4f290b420561",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/table/RectangularGridReverseTool.jsx"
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
        簡易モードの［長さを揃える］の初期値 / Initial value of "Match rule lengths" in Simple mode
        true  : 縦罫の上下、横罫の左右を外枠に合わせる
                Snap rule endpoints to the outer rectangle.
        false : 罫線の長さは変えず、位置だけ均等にする
                Keep rule lengths; redistribute positions only.
    */
    var MATCH_LINES_TO_RECT = true;

    /* 簡易モードで罫線を判定する許容値（pt） / Tolerance for detecting rules in Simple mode (pt) */
    var RULE_TOLERANCE = 0.5;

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

    /* 日英ラベル定義 / Japanese-English label definitions */
    var LABELS = {
        dialog: {
            title: { ja: "グリッド再構築", en: "Rebuild Grid" }
        },
        panel: {
            target: { ja: "対象", en: "Target" },
            preprocessing: { ja: "前処理", en: "Pre-processing" },
            distribution: { ja: "配置モード", en: "Distribution Mode" },
            equalize: { ja: "均等配置の対象", en: "Equalize Targets" },
            line: { ja: "線", en: "Lines" },
            strokeWidth: { ja: "線幅", en: "Stroke Width" },
            postProcessing: { ja: "後処理", en: "Post-processing" }
        },
        radio: {
            modeSimple: { ja: "簡易", en: "Simple" },
            modeDetailed: { ja: "詳細", en: "Advanced" },
            distributionNone: { ja: "均等配置しない", en: "Do not distribute evenly" },
            distributionEven: { ja: "均等に（強制）", en: "Evenly (force)" },
            distributionEvenMergedCell: { ja: "均等＋結合セル対応", en: "Evenly + merged cells" },
            strokeWidthMax: { ja: "最大", en: "Maximum" },
            strokeWidthMin: { ja: "最小", en: "Minimum" },
            strokeWidthAverage: { ja: "平均", en: "Average" },
            strokeWidthSpecified: { ja: "指定", en: "Specified" }
        },
        checkbox: {
            averageHorizontal: { ja: "横罫を平均化", en: "Distribute horizontal rules" },
            averageVertical: { ja: "縦罫を平均化", en: "Distribute vertical rules" },
            matchRuleLengths: { ja: "長さを揃える", en: "Match rule lengths" },
            splitFrameToFourSides: { ja: "外枠を四辺に分割", en: "Split outer frame into four sides" },
            equalizeVertical: { ja: "縦罫", en: "Vertical lines" },
            equalizeHorizontal: { ja: "横罫", en: "Horizontal lines" },
            lockFirstColumn: { ja: "1列目を固定", en: "Lock first column" },
            lockFirstRow: { ja: "1行目を固定", en: "Lock first row" },
            projectingCap: { ja: "突出線端にする", en: "Projecting cap" },
            convertDashedToSolid: { ja: "破線を実線にする", en: "Convert dashed lines to solid" },
            frameToRect: { ja: "外枠を長方形に変換", en: "Convert outer frame to rectangle" },
            centerPointTextVertically: { ja: "ポイント文字をセル内で上下中央", en: "Center point text vertically in cells" },
            grouping: { ja: "グループ化", en: "Group" },
            preview: { ja: "プレビュー", en: "Preview" }
        },
        tooltip: {
            modeSimple: {
                ja: "外枠の長方形の中にある罫線を均等に並べます。外枠と罫線の形はそのまま残します。",
                en: "Evenly spaces the rules inside the outer rectangle, leaving the frame and the rules themselves as they are."
            },
            modeDetailed: {
                ja: "線を解析して格子に組み直します。線幅・破線・後処理も指定できます。",
                en: "Analyzes the lines and rebuilds them into a grid, with options for stroke width, dashes, and post-processing."
            },
            modeUnavailable: {
                ja: "今の選択では使えません。",
                en: "Not available for the current selection."
            },
            averageHorizontal: {
                ja: "長方形の中にある横罫の間隔を均等にします。option＋クリックで縦罫も同じ状態にします。",
                en: "Evens out the spacing of the horizontal rules inside the rectangle. Option-click to set the vertical rules the same way."
            },
            averageVertical: {
                ja: "長方形の中にある縦罫の間隔を均等にします。option＋クリックで横罫も同じ状態にします。",
                en: "Evens out the spacing of the vertical rules inside the rectangle. Option-click to set the horizontal rules the same way."
            },
            matchRuleLengths: {
                ja: "罫の長さを長方形の辺にそろえます。オフのときは長さを変えずに位置だけ動かします。",
                en: "Matches the length of the rules to the sides of the rectangle. When off, only the positions change."
            },
            splitFrameToFourSides: {
                ja: "外枠の長方形を、上下左右4本の線に分割します。",
                en: "Splits the outer rectangle into four separate lines."
            },
            distributionNone: { ja: "行・列の間隔は変えません。", en: "Leaves the row and column spacing alone." },
            distributionEven: { ja: "行・列の間隔を均等にそろえます。", en: "Evens out the row and column spacing." },
            distributionEvenMergedCell: {
                ja: "結合セルを考慮しながら、行・列の間隔を均等にそろえます。",
                en: "Evens out the spacing while respecting merged cells."
            },
            equalizeVertical: {
                ja: "列の幅をそろえます。option＋クリックで横罫も同じ状態にします。",
                en: "Gives the columns the same width. Option-click to set Horizontal lines the same way."
            },
            lockFirstColumn: {
                ja: "1列目の幅は変えずに、残りをそろえます。",
                en: "Keeps the first column as it is and evens out the rest."
            },
            equalizeHorizontal: {
                ja: "行の高さをそろえます。option＋クリックで縦罫も同じ状態にします。",
                en: "Gives the rows the same height. Option-click to set Vertical lines the same way."
            },
            lockFirstRow: {
                ja: "1行目の高さは変えずに、残りをそろえます。",
                en: "Keeps the first row as it is and evens out the rest."
            },
            projectingCap: {
                ja: "線の端を太さの半分だけ延ばして、角の隙間をなくします。",
                en: "Extends the line ends by half the weight so the corners close up."
            },
            convertDashedToSolid: { ja: "点線・破線を実線に変えます。", en: "Turns dashed lines into solid ones." },
            strokeWidthMax: { ja: "いちばん太い線に合わせます。", en: "Matches the thickest line." },
            strokeWidthMin: { ja: "いちばん細い線に合わせます。", en: "Matches the thinnest line." },
            strokeWidthAverage: { ja: "線幅の平均に合わせます。", en: "Matches the average line weight." },
            strokeWidthSpecified: { ja: "線幅を数値で指定します。", en: "Sets the line weight to a value you type." },
            frameToRect: {
                ja: "外周の4本の線を1つの長方形にまとめます。",
                en: "Merges the four outer lines back into a single rectangle."
            },
            centerPointTextVertically: {
                ja: "ポイント文字をセルの天地中央に置き直します。",
                en: "Re-centers point text vertically within its cell."
            },
            grouping: { ja: "できあがった表を1つのグループにまとめます。", en: "Groups the finished table together." },
            preview: {
                ja: "結果を画面で確認します。キャンセルすると元に戻ります。",
                en: "Shows the result on the canvas. Cancel restores the original layout."
            },
            stepUp: {
                ja: "値を増やす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Increase (Shift-click to snap to 10s, Option-click by 0.1)"
            },
            stepDown: {
                ja: "値を減らす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Decrease (Shift-click to snap to 10s, Option-click by 0.1)"
            },
            stepUpInteger:   { ja: "値を増やす（shift＋クリックで10の倍数へ）", en: "Increase (Shift-click to snap to 10s)" },
            stepDownInteger: { ja: "値を減らす（shift＋クリックで10の倍数へ）", en: "Decrease (Shift-click to snap to 10s)" }
        },
        button: {
            cancel: { ja: "キャンセル", en: "Cancel" },
            ok: { ja: "OK", en: "OK" }
        },
        alert: {
            noSelection: { ja: "水平線と垂直線を選択してください。", en: "Select horizontal and vertical lines." },
            noTarget: {
                ja: "外枠の長方形と罫線、または水平線と垂直線を2本ずつ以上選択してください。",
                en: "Select an outer rectangle with rules, or at least two horizontal lines and two vertical lines."
            }
        }
    };

    // =========================================
    // 単位ユーティリティ / Unit utilities
    // =========================================

    /**
     * Illustrator 単位ユーティリティ関数群 / Illustrator unit utility functions
     *
     * 設定キーの意味 / Preference keys:
     * - "rulerType"         ：一般（定規の単位）/ General ruler unit
     * - "strokeUnits"       ：線 / Stroke unit
     * - "text/units"        ：文字 / Text unit
     * - "text/asianunits"   ：東アジア言語のオプション / East Asian text unit
     */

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

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 選択から簡易・詳細モードの対象を調べ、ダイアログの設定で罫線を並べ直す（または格子に組み直す）
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) return;

        var selectedItems = app.activeDocument.selection;
        if (!selectedItems || selectedItems.length === 0) {
            alert(getLabel("alert.noSelection"));
            return;
        }

        // 簡易モード：外枠の長方形と、その中の罫線 / Simple mode: the outer rectangle and the rules inside it
        var simpleTarget = findSimpleTarget(collectSelectionPathItems(selectedItems, { skipLocked: true, skipHidden: true }));

        // 詳細モード：グループ等を再帰展開し、塗りのあるパスを除く / Advanced mode: flatten groups, excluding filled paths
        var detailedSourceItems = excludeFilledPaths(collectSelectionPathItems(selectedItems));
        var canUseDetailedMode = hasEnoughGridLines(detailedSourceItems);

        if (!simpleTarget && !canUseDetailedMode) {
            alert(getLabel("alert.noTarget"));
            return;
        }

        var modeSession = {
            simpleTarget: simpleTarget,
            detailedSourceItems: detailedSourceItems,
            canUseDetailedMode: canUseDetailedMode,
            hasRectangles: containsAxisAlignedRectangle(detailedSourceItems),
            detailedState: null
        };
        var dialogOptions = showOptionDialog(modeSession, getUnitInfo("strokeUnits"));
        if (!dialogOptions) return;

        $.global[MODE_STORAGE_KEY] = dialogOptions.mode;
        if (dialogOptions.mode === MODE_SIMPLE) {
            applySimpleSettings(simpleTarget, dialogOptions);
            return;
        }
        rebuildGrid(openDetailedState(modeSession), dialogOptions);
    }

    /**
     * 詳細モードの確定処理：分解した外枠を確定し、線を格子に組み直して後処理まで行う
     * @param {{expansions: Object[], classified: Object, gridBounds: Object, originalLineStates: Object[]}} detailedState - openDetailedState() の戻り値
     * @param {Object} dialogOptions - ダイアログの設定
     * @returns {void}
     */
    function rebuildGrid(detailedState, dialogOptions) {
        var classified = detailedState.classified;
        var gridBounds = detailedState.gridBounds;

        // 前処理：外枠を四辺に分割しない場合は分解を取り消して終了 / If split is disabled, undo expansion and exit
        if (isGridRebuildSkipped(dialogOptions, detailedState.expansions.length > 0)) {
            restoreRectangleExpansions(detailedState.expansions);
            return;
        }
        var backgroundRectangles = removeExpandedRectangles(detailedState.expansions);

        restoreLineStates(detailedState.originalLineStates);
        applyLineOptions(classified, gridBounds, dialogOptions);

        // ポイント文字をセル内で上下中央に配置 / Center point text vertically within cells
        if (dialogOptions.centerPointTextVertically) {
            centerPointTextVerticallyInCells(classified.horizontalLines, gridBounds);
        }

        // 外枠を長方形に変換 → 残存パス＋長方形をグループ化 / Convert outer frame to rectangle, then group remaining paths and rectangle
        var groupTargets = collectLinePaths(classified.horizontalLines.concat(classified.verticalLines));
        if (dialogOptions.frameToRect) {
            groupTargets = replaceOuterLinesWithRectangle(classified, gridBounds, groupTargets);
        }

        if (dialogOptions.group && groupTargets.length > 1) {
            groupProcessedItems(groupTargets.concat(backgroundRectangles));
        }
    }

    // =========================================
    // モードの切り替え / Switching modes
    // =========================================

    var MODE_SIMPLE = "simple";
    var MODE_DETAILED = "detailed";
    var MODE_STORAGE_KEY = "__" + SCRIPT_NAME + "_Mode"; /* 最後に使ったモード（Illustrator を終了するまで）/ last used mode, kept until Illustrator quits */

    /**
     * 開いたときのモードを決める。前回のモードが今の選択で使えればそれ、なければ簡易、簡易が使えなければ詳細
     * @param {Object} modeSession - main() で作るモードの状態
     * @returns {string} MODE_SIMPLE / MODE_DETAILED
     */
    function resolveInitialMode(modeSession) {
        var lastMode = $.global[MODE_STORAGE_KEY];
        if (lastMode === MODE_DETAILED && modeSession.canUseDetailedMode) return MODE_DETAILED;
        if (modeSession.simpleTarget) return MODE_SIMPLE;
        return MODE_DETAILED;
    }

    /**
     * 詳細モードの準備：外枠の長方形を4本の線に分解し、線を分類して元の状態を記録する（準備済みならそれを返す）
     * @param {Object} modeSession - main() で作るモードの状態
     * @returns {{expansions: Object[], classified: Object, gridBounds: Object, originalLineStates: Object[]}} 詳細モードの状態
     */
    function openDetailedState(modeSession) {
        if (modeSession.detailedState) return modeSession.detailedState;
        var expansionResult = expandRectanglesInSelection(modeSession.detailedSourceItems);
        var classified = classifySelectedStraightLines(expansionResult.items);
        modeSession.detailedState = {
            expansions: expansionResult.expansions,
            classified: classified,
            gridBounds: getGridBounds(classified.horizontalLines, classified.verticalLines),
            originalLineStates: captureLineStates(classified.horizontalLines, classified.verticalLines)
        };
        return modeSession.detailedState;
    }

    /**
     * 両モードのプレビューを取り消して元の状態に戻す。keepDetailedState が true なら、詳細モードの分解は残す
     * @param {Object} modeSession - main() で作るモードの状態
     * @param {boolean} keepDetailedState - 分解した外枠を残すかどうか
     * @returns {void}
     */
    function resetModePreviews(modeSession, keepDetailedState) {
        var detailedState = modeSession.detailedState;
        if (detailedState) {
            restoreLineStates(detailedState.originalLineStates);
            if (!keepDetailedState) {
                restoreRectangleExpansions(detailedState.expansions);
                modeSession.detailedState = null;
            }
        }
        if (modeSession.simpleTarget) restorePathState(modeSession.simpleTarget.originalPathStates);
    }

    /**
     * 詳細モードで格子を組めるだけの線（水平・垂直それぞれ2本以上）があるか。長方形は4本の線として数える（ドキュメントは変えない）
     * @param {PathItem[]} pathItems - 塗りのないパス
     * @returns {boolean} 組めるなら true
     */
    function hasEnoughGridLines(pathItems) {
        var straightItems = [];
        var rectangleCount = 0;
        for (var itemIndex = 0; itemIndex < pathItems.length; itemIndex++) {
            if (isAxisAlignedRectangle(pathItems[itemIndex])) {
                rectangleCount++;
            } else {
                straightItems.push(pathItems[itemIndex]);
            }
        }
        var classified = classifySelectedStraightLines(straightItems);
        return classified.horizontalLines.length + rectangleCount * 2 >= 2 &&
            classified.verticalLines.length + rectangleCount * 2 >= 2;
    }

    /**
     * 軸に平行な長方形が含まれるか
     * @param {PathItem[]} pathItems - 対象のパス
     * @returns {boolean} 含まれるなら true
     */
    function containsAxisAlignedRectangle(pathItems) {
        for (var itemIndex = 0; itemIndex < pathItems.length; itemIndex++) {
            if (isAxisAlignedRectangle(pathItems[itemIndex])) return true;
        }
        return false;
    }

    // =========================================
    // 簡易モード / Simple mode
    // =========================================

    /**
     * 簡易モードの対象（外枠の長方形と、その中の縦罫・横罫）を探す
     * @param {PathItem[]} pathItems - 選択から集めたパス（ロック中・非表示を除く）
     * @returns {{outerRect: PathItem, rectBounds: Object, verticalRules: PathItem[], horizontalRules: PathItem[], originalPathStates: Object[]}|null} 外枠か罫線が無ければ null
     */
    function findSimpleTarget(pathItems) {
        var outerRect = findOuterRectangle(pathItems);
        if (!outerRect) return null;
        var rectBounds = getRectBounds(outerRect);
        var rules = classifyRules(pathItems, outerRect, rectBounds);
        if (rules.vertical.length === 0 && rules.horizontal.length === 0) return null;
        return {
            outerRect: outerRect,
            rectBounds: rectBounds,
            verticalRules: rules.vertical,
            horizontalRules: rules.horizontal,
            originalPathStates: savePathState(rules.vertical.concat(rules.horizontal))
        };
    }

    /**
     * 簡易モードの設定どおりに罫線を並べ直す（呼ぶ前に元の座標へ戻しておく）
     * @param {Object} simpleTarget - findSimpleTarget() の戻り値
     * @param {{averageHorizontal: boolean, averageVertical: boolean, matchRuleLengths: boolean}} simpleSettings - 簡易モードの設定
     * @returns {void}
     */
    function applySimpleSettings(simpleTarget, simpleSettings) {
        if (simpleSettings.averageVertical) {
            redistributeVerticalRules(simpleTarget.verticalRules, simpleTarget.rectBounds, simpleSettings.matchRuleLengths);
        }
        if (simpleSettings.averageHorizontal) {
            redistributeHorizontalRules(simpleTarget.horizontalRules, simpleTarget.rectBounds, simpleSettings.matchRuleLengths);
        }
    }

    /**
     * 閉じたパスのうち、外接矩形の面積が最大のものを外枠とみなす（塗りの有無は問わない）
     * @param {PathItem[]} candidatePathItems - 候補のパス
     * @returns {PathItem|null} 外枠のパス。閉じたパスが無ければ null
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
     * @param {PathItem} outerRect - 外枠のパス（対象から除く）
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
        var centerX = (geometricBounds[0] + geometricBounds[2]) / 2;
        var centerY = (geometricBounds[1] + geometricBounds[3]) / 2;
        if (isVertical) {
            return hasRuleShape(pathHeight, pathWidth, rectBounds.height) &&
                isInsideRange(centerX, rectBounds.left, rectBounds.right) &&
                isNearRange(centerY, rectBounds.bottom, rectBounds.top);
        }
        return hasRuleShape(pathWidth, pathHeight, rectBounds.width) &&
            isInsideRange(centerY, rectBounds.bottom, rectBounds.top) &&
            isNearRange(centerX, rectBounds.left, rectBounds.right);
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
        if (!(ruleThickness <= RULE_TOLERANCE || ruleLength > ruleThickness * 5)) return false;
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
        return value > rangeMin + RULE_TOLERANCE && value < rangeMax - RULE_TOLERANCE;
    }

    /**
     * 値が範囲に、許容値の はみ出しまで含めて収まっているかどうか
     * @param {number} value - 調べる値
     * @param {number} rangeMin - 範囲の最小値
     * @param {number} rangeMax - 範囲の最大値
     * @returns {boolean} 収まっていれば true
     */
    function isNearRange(value, rangeMin, rangeMax) {
        return value >= rangeMin - RULE_TOLERANCE && value <= rangeMax + RULE_TOLERANCE;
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

    /**
     * 縦罫を外枠の幅で等間隔に並べ直す
     * @param {PathItem[]} verticalRules - 左から右に並んだ縦罫
     * @param {Object} rectBounds - getRectBounds() の戻り値
     * @param {boolean} matchRuleLengths - 2点の罫線の上下を外枠に合わせるかどうか
     * @returns {void}
     */
    function redistributeVerticalRules(verticalRules, rectBounds, matchRuleLengths) {
        var ruleCount = verticalRules.length;
        for (var i = 0; i < ruleCount; i++) {
            var verticalRule = verticalRules[i];
            var targetX = rectBounds.left + rectBounds.width * (i + 1) / (ruleCount + 1);
            if (matchRuleLengths && verticalRule.pathPoints.length === 2) {
                setTwoPointVerticalLine(verticalRule, targetX, rectBounds.top, rectBounds.bottom);
            } else {
                translatePath(verticalRule, targetX - getCenterX(verticalRule), 0);
            }
        }
    }

    /**
     * 横罫を外枠の高さで等間隔に並べ直す
     * @param {PathItem[]} horizontalRules - 上から下に並んだ横罫
     * @param {Object} rectBounds - getRectBounds() の戻り値
     * @param {boolean} matchRuleLengths - 2点の罫線の左右を外枠に合わせるかどうか
     * @returns {void}
     */
    function redistributeHorizontalRules(horizontalRules, rectBounds, matchRuleLengths) {
        var ruleCount = horizontalRules.length;
        for (var i = 0; i < ruleCount; i++) {
            var horizontalRule = horizontalRules[i];
            var targetY = rectBounds.top - rectBounds.height * (i + 1) / (ruleCount + 1);
            if (matchRuleLengths && horizontalRule.pathPoints.length === 2) {
                setTwoPointHorizontalLine(horizontalRule, targetY, rectBounds.left, rectBounds.right);
            } else {
                translatePath(horizontalRule, 0, targetY - getCenterY(horizontalRule));
            }
        }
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

    /**
     * 編集前のパスの座標を保存する（アンカーポイントの数を問わない）
     * @param {PathItem[]} targetPathItems - 保存するパス
     * @returns {Object[]} パスごとのアンカーポイントの状態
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
            pathStates.push({ pathItem: pathItem, pointStates: pointStates });
        }
        return pathStates;
    }

    /**
     * 保存しておいた座標へ戻す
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
    // 選択の前処理 / Preparing the selection
    // =========================================

    /**
     * 塗りのあるパスを対象から除外する。ただし軸に平行な長方形は、塗りがあっても外枠として残す
     * @param {PathItem[]} pathItems - 対象のパス
     * @returns {PathItem[]} 塗りのないパスと長方形
     */
    function excludeFilledPaths(pathItems) {
        var targetPaths = [];
        for (var itemIndex = 0; itemIndex < pathItems.length; itemIndex++) {
            var pathItem = pathItems[itemIndex];
            if (!pathItem.filled || isAxisAlignedRectangle(pathItem)) targetPaths.push(pathItem);
        }
        return targetPaths;
    }

    /* 長方形とみなす座標のずれの許容値（pt） / Tolerance for coordinates when detecting rectangles (pt) */
    var RECTANGLE_TOLERANCE = 0.1;

    /**
     * 軸に平行な長方形かどうかを判定する。
     * 閉じた直線だけのパスで、各辺が水平か垂直、アンカーがすべて外接矩形の辺上にあり、4隅がそろっていれば長方形とみなす
     * （パスファインダーなどで増えた辺上の点や、閉じる位置に重なった点、わずかな座標のずれも許す）
     * @param {PathItem} pathItem - 判定するパス
     * @returns {boolean} 軸に平行な長方形なら true
     */
    function isAxisAlignedRectangle(pathItem) {
        if (!pathItem || pathItem.typename !== "PathItem") return false;
        if (!pathItem.closed) return false;
        var pathPoints = pathItem.pathPoints;
        var pointCount = pathPoints.length;
        if (pointCount < 4) return false;

        var rectangleBounds = getRectangleBoundsFromPath(pathItem);
        if (rectangleBounds.maxX - rectangleBounds.minX <= RECTANGLE_TOLERANCE) return false;
        if (rectangleBounds.maxY - rectangleBounds.minY <= RECTANGLE_TOLERANCE) return false;

        var cornerFound = [false, false, false, false];
        for (var pointIndex = 0; pointIndex < pointCount; pointIndex++) {
            var currentPoint = pathPoints[pointIndex];
            var currentAnchor = currentPoint.anchor;
            var nextAnchor = pathPoints[(pointIndex + 1) % pointCount].anchor;
            /* 曲線のハンドルがあれば長方形ではない / A curve handle means it is not a rectangle */
            if (!isSamePoint(currentPoint.leftDirection, currentAnchor) || !isSamePoint(currentPoint.rightDirection, currentAnchor)) return false;
            /* 辺は水平か垂直 / Each segment is horizontal or vertical */
            if (Math.abs(currentAnchor[0] - nextAnchor[0]) > RECTANGLE_TOLERANCE &&
                Math.abs(currentAnchor[1] - nextAnchor[1]) > RECTANGLE_TOLERANCE) return false;
            var isOnLeft = Math.abs(currentAnchor[0] - rectangleBounds.minX) <= RECTANGLE_TOLERANCE;
            var isOnRight = Math.abs(currentAnchor[0] - rectangleBounds.maxX) <= RECTANGLE_TOLERANCE;
            var isOnBottom = Math.abs(currentAnchor[1] - rectangleBounds.minY) <= RECTANGLE_TOLERANCE;
            var isOnTop = Math.abs(currentAnchor[1] - rectangleBounds.maxY) <= RECTANGLE_TOLERANCE;
            /* アンカーは外接矩形の辺上 / Anchors lie on the bounding box */
            if (!isOnLeft && !isOnRight && !isOnBottom && !isOnTop) return false;
            if (isOnLeft && isOnTop) cornerFound[0] = true;
            if (isOnRight && isOnTop) cornerFound[1] = true;
            if (isOnRight && isOnBottom) cornerFound[2] = true;
            if (isOnLeft && isOnBottom) cornerFound[3] = true;
        }
        return cornerFound[0] && cornerFound[1] && cornerFound[2] && cornerFound[3];
    }

    /**
     * 2点がほぼ同じ位置かどうか
     * @param {number[]} pointA - [x, y]
     * @param {number[]} pointB - [x, y]
     * @returns {boolean} 許容値以内なら true
     */
    function isSamePoint(pointA, pointB) {
        return Math.abs(pointA[0] - pointB[0]) <= RECTANGLE_TOLERANCE && Math.abs(pointA[1] - pointB[1]) <= RECTANGLE_TOLERANCE;
    }

    /**
     * 長方形パスのアンカーから外接座標を求める
     * @param {PathItem} pathItem - 長方形のパス
     * @returns {{minX: number, maxX: number, minY: number, maxY: number}} 外接座標
     */
    function getRectangleBoundsFromPath(pathItem) {
        var rectangleMinX = pathItem.pathPoints[0].anchor[0], rectangleMaxX = rectangleMinX;
        var rectangleMinY = pathItem.pathPoints[0].anchor[1], rectangleMaxY = rectangleMinY;
        for (var pointIndex = 1; pointIndex < pathItem.pathPoints.length; pointIndex++) {
            var anchor = pathItem.pathPoints[pointIndex].anchor;
            if (anchor[0] < rectangleMinX) rectangleMinX = anchor[0];
            if (anchor[0] > rectangleMaxX) rectangleMaxX = anchor[0];
            if (anchor[1] < rectangleMinY) rectangleMinY = anchor[1];
            if (anchor[1] > rectangleMaxY) rectangleMaxY = anchor[1];
        }
        return { minX: rectangleMinX, maxX: rectangleMaxX, minY: rectangleMinY, maxY: rectangleMaxY };
    }

    /**
     * パスの塗り・線の属性を記録する
     * @param {PathItem} pathItem - 記録するパス
     * @returns {Object} 塗り・線の属性
     */
    function capturePathAppearance(pathItem) {
        var appearance = {
            filled: pathItem.filled,
            stroked: pathItem.stroked
        };
        if (pathItem.filled) appearance.fillColor = pathItem.fillColor;
        if (pathItem.stroked) {
            appearance.strokeColor = pathItem.strokeColor;
            appearance.strokeWidth = pathItem.strokeWidth;
            appearance.strokeCap = pathItem.strokeCap;
            appearance.strokeJoin = pathItem.strokeJoin;
            appearance.strokeMiterLimit = pathItem.strokeMiterLimit;
            appearance.strokeDashes = pathItem.strokeDashes;
            appearance.strokeDashOffset = pathItem.strokeDashOffset;
        }
        return appearance;
    }

    /**
     * 記録した塗り・線の属性をパスに適用する
     * @param {PathItem} pathItem - 適用先のパス
     * @param {Object} appearance - capturePathAppearance() の戻り値
     * @returns {void}
     */
    function applyPathAppearance(pathItem, appearance) {
        pathItem.filled = appearance.filled;
        if (appearance.filled) pathItem.fillColor = appearance.fillColor;
        pathItem.stroked = appearance.stroked;
        if (appearance.stroked) {
            pathItem.strokeColor = appearance.strokeColor;
            pathItem.strokeWidth = appearance.strokeWidth;
            pathItem.strokeCap = appearance.strokeCap;
            pathItem.strokeJoin = appearance.strokeJoin;
            pathItem.strokeMiterLimit = appearance.strokeMiterLimit;
            pathItem.strokeDashes = appearance.strokeDashes;
            pathItem.strokeDashOffset = appearance.strokeDashOffset;
        }
    }

    /**
     * 線の属性を引き継いだ2点の直線パスを作る（塗りなし）
     * @param {Object} parentContainer - 作成先のレイヤーまたはグループ
     * @param {number[]} firstPoint - 始点 [x, y]
     * @param {number[]} secondPoint - 終点 [x, y]
     * @param {Object} appearance - capturePathAppearance() の戻り値
     * @returns {PathItem} 作成した直線
     */
    function createLineFromAppearance(parentContainer, firstPoint, secondPoint, appearance) {
        var newLine = parentContainer.pathItems.add();
        newLine.setEntirePath([firstPoint, secondPoint]);
        newLine.closed = false;
        applyPathAppearance(newLine, appearance);
        newLine.filled = false;
        return newLine;
    }

    /**
     * 軸に平行な長方形を4本の罫線に分解する。
     * 線は元の長方形の直前（重ね順）に作り、元の長方形は確定まで非表示にして残す（取り消しで重ね順・属性ごと戻せるように）。
     * 塗りのある長方形は背景として表示したまま線だけ消し、確定後も残す
     * @param {PathItem[]} pathItems - 対象のパス
     * @returns {{items: PathItem[], expansions: Object[]}} 分解後のパスと、取り消し用の記録
     */
    function expandRectanglesInSelection(pathItems) {
        var expandedItems = [];
        var rectangleExpansions = [];
        for (var itemIndex = 0; itemIndex < pathItems.length; itemIndex++) {
            var sourceItem = pathItems[itemIndex];
            if (!isAxisAlignedRectangle(sourceItem)) {
                expandedItems.push(sourceItem);
                continue;
            }
            var rectangleBounds = getRectangleBoundsFromPath(sourceItem);
            var appearance = capturePathAppearance(sourceItem);
            var parentContainer = sourceItem.parent;
            var topLeft = [rectangleBounds.minX, rectangleBounds.maxY];
            var topRight = [rectangleBounds.maxX, rectangleBounds.maxY];
            var bottomLeft = [rectangleBounds.minX, rectangleBounds.minY];
            var bottomRight = [rectangleBounds.maxX, rectangleBounds.minY];
            var generatedLines = [
                createLineFromAppearance(parentContainer, topLeft, topRight, appearance),
                createLineFromAppearance(parentContainer, bottomLeft, bottomRight, appearance),
                createLineFromAppearance(parentContainer, bottomLeft, topLeft, appearance),
                createLineFromAppearance(parentContainer, bottomRight, topRight, appearance)
            ];
            for (var generatedIndex = 0; generatedIndex < generatedLines.length; generatedIndex++) {
                generatedLines[generatedIndex].move(sourceItem, ElementPlacement.PLACEBEFORE);
                expandedItems.push(generatedLines[generatedIndex]);
            }
            var keepsFill = sourceItem.filled;
            rectangleExpansions.push({ sourceRectangle: sourceItem, generatedLines: generatedLines, keepsFill: keepsFill, wasStroked: sourceItem.stroked });
            if (keepsFill) {
                sourceItem.stroked = false;
            } else {
                sourceItem.hidden = true;
            }
        }
        return { items: expandedItems, expansions: rectangleExpansions };
    }

    /**
     * 長方形の分解を取り消す（キャンセル時用）。作った線を消し、隠していた長方形を表示し直す
     * @param {Object[]} rectangleExpansions - expandRectanglesInSelection() の記録
     * @returns {void}
     */
    function restoreRectangleExpansions(rectangleExpansions) {
        for (var expansionIndex = 0; expansionIndex < rectangleExpansions.length; expansionIndex++) {
            var expansion = rectangleExpansions[expansionIndex];
            for (var generatedLineIndex = 0; generatedLineIndex < expansion.generatedLines.length; generatedLineIndex++) {
                expansion.generatedLines[generatedLineIndex].remove();
            }
            if (expansion.keepsFill) {
                expansion.sourceRectangle.stroked = expansion.wasStroked;
            } else {
                expansion.sourceRectangle.hidden = false;
            }
        }
    }

    /**
     * 分解を確定し、隠していた元の長方形を削除する。塗りのある長方形は背景として残す
     * @param {Object[]} rectangleExpansions - expandRectanglesInSelection() の記録
     * @returns {PathItem[]} 背景として残した長方形
     */
    function removeExpandedRectangles(rectangleExpansions) {
        var keptRectangles = [];
        for (var expansionIndex = 0; expansionIndex < rectangleExpansions.length; expansionIndex++) {
            var expansion = rectangleExpansions[expansionIndex];
            if (expansion.keepsFill) {
                keptRectangles.push(expansion.sourceRectangle);
            } else {
                expansion.sourceRectangle.remove();
            }
        }
        return keptRectangles;
    }

    // =========================================
    // 罫線の分類と外周 / Line classification and grid bounds
    // =========================================

    /**
     * アンカー2点の直線パスを抜き出し、水平線と垂直線に分類する
     * @param {PathItem[]} pathItems - 対象のパス
     * @returns {{horizontalLines: Object[], verticalLines: Object[]}} 水平線（path, y, minX, maxX）と垂直線（path, x, minY, maxY）
     */
    function classifySelectedStraightLines(pathItems) {
        var horizontalLines = [];
        var verticalLines = [];
        for (var itemIndex = 0; itemIndex < pathItems.length; itemIndex++) {
            var pathItem = pathItems[itemIndex];
            if (!pathItem || pathItem.typename !== "PathItem" || pathItem.pathPoints.length !== 2) continue;
            var firstAnchor = pathItem.pathPoints[0].anchor;
            var secondAnchor = pathItem.pathPoints[1].anchor;
            var horizontalDistance = Math.abs(firstAnchor[0] - secondAnchor[0]);
            var verticalDistance = Math.abs(firstAnchor[1] - secondAnchor[1]);
            if (horizontalDistance >= verticalDistance) {
                horizontalLines.push({
                    path: pathItem,
                    y: (firstAnchor[1] + secondAnchor[1]) / 2,
                    minX: Math.min(firstAnchor[0], secondAnchor[0]),
                    maxX: Math.max(firstAnchor[0], secondAnchor[0])
                });
            } else {
                verticalLines.push({
                    path: pathItem,
                    x: (firstAnchor[0] + secondAnchor[0]) / 2,
                    minY: Math.min(firstAnchor[1], secondAnchor[1]),
                    maxY: Math.max(firstAnchor[1], secondAnchor[1])
                });
            }
        }
        return { horizontalLines: horizontalLines, verticalLines: verticalLines };
    }

    /**
     * 格子の外周座標（左端・右端・上端・下端）を計算する
     * 上下左右に貫通する罫線（最長線の90%以上の長さ）が複数あればそれを基準とし、
     * それより外側にはみ出した線は計算対象から除外する
     * @param {Object[]} horizontalLines - 水平線
     * @param {Object[]} verticalLines - 垂直線
     * @returns {{minX: number, maxX: number, minY: number, maxY: number}} 外周座標
     */
    function getGridBounds(horizontalLines, verticalLines) {
        var xRange = getValueRange(pickSpanningLines(verticalLines, "minY", "maxY"), "x");
        var yRange = getValueRange(pickSpanningLines(horizontalLines, "minX", "maxX"), "y");
        return { minX: xRange.min, maxX: xRange.max, minY: yRange.min, maxY: yRange.max };
    }

    /**
     * 最長線の 90% 以上の長さがある「貫通線」を選ぶ。2本未満なら全線を返す
     * @param {Object[]} lines - 線の記録
     * @param {string} startKey - 線の始端のプロパティ名（minX / minY）
     * @param {string} endKey - 線の終端のプロパティ名（maxX / maxY）
     * @returns {Object[]} 外枠の候補にする線
     */
    function pickSpanningLines(lines, startKey, endKey) {
        var SPAN_RATIO_THRESHOLD = 0.9;

        var maxSpan = 0;
        for (var spanIndex = 0; spanIndex < lines.length; spanIndex++) {
            var spanLength = lines[spanIndex][endKey] - lines[spanIndex][startKey];
            if (spanLength > maxSpan) maxSpan = spanLength;
        }

        var spanningLines = [];
        var spanThreshold = maxSpan * SPAN_RATIO_THRESHOLD;
        for (var pickIndex = 0; pickIndex < lines.length; pickIndex++) {
            if ((lines[pickIndex][endKey] - lines[pickIndex][startKey]) >= spanThreshold) {
                spanningLines.push(lines[pickIndex]);
            }
        }

        // 貫通線が2本以上あれば外枠候補として採用、なければ全線をフォールバック
        // / Use spanning lines as outer-frame candidates when at least 2 exist; otherwise fall back to all lines
        return spanningLines.length >= 2 ? spanningLines : lines;
    }

    /**
     * 線の記録から、指定プロパティの最小値と最大値を求める
     * @param {Object[]} lines - 線の記録（1本以上）
     * @param {string} propertyName - 調べるプロパティ名（x / y）
     * @returns {{min: number, max: number}} 最小値と最大値
     */
    function getValueRange(lines, propertyName) {
        var minValue = lines[0][propertyName], maxValue = lines[0][propertyName];
        for (var lineIndex = 1; lineIndex < lines.length; lineIndex++) {
            if (lines[lineIndex][propertyName] < minValue) minValue = lines[lineIndex][propertyName];
            if (lines[lineIndex][propertyName] > maxValue) maxValue = lines[lineIndex][propertyName];
        }
        return { min: minValue, max: maxValue };
    }

    /**
     * 線の記録からパスだけを取り出す
     * @param {Object[]} lines - 線の記録
     * @returns {PathItem[]} パス
     */
    function collectLinePaths(lines) {
        var linePaths = [];
        for (var lineIndex = 0; lineIndex < lines.length; lineIndex++) linePaths.push(lines[lineIndex].path);
        return linePaths;
    }

    /**
     * 線の記録から、指定プロパティの値を順に取り出す
     * @param {Object[]} lines - 線の記録（または座標グループ）
     * @param {string} propertyName - 取り出すプロパティ名
     * @returns {number[]} 値の配列
     */
    function collectLineValues(lines, propertyName) {
        var lineValues = [];
        for (var lineIndex = 0; lineIndex < lines.length; lineIndex++) lineValues.push(lines[lineIndex][propertyName]);
        return lineValues;
    }

    /**
     * 配列に同じ参照が含まれているかどうか
     * @param {Array} itemList - 調べる配列
     * @param {Object} targetItem - 探す参照
     * @returns {boolean} 含まれていれば true
     */
    function containsItem(itemList, targetItem) {
        for (var itemIndex = 0; itemIndex < itemList.length; itemIndex++) {
            if (itemList[itemIndex] === targetItem) return true;
        }
        return false;
    }

    // =========================================
    // 線の状態の記録と復元 / Capturing and restoring line states
    // =========================================

    /**
     * 2点の直線パスの両端を設定する（方向ハンドルもアンカー位置に揃える）
     * @param {PathItem} pathItem - 2点のパス
     * @param {number[]} firstPoint - 始点 [x, y]
     * @param {number[]} secondPoint - 終点 [x, y]
     * @returns {void}
     */
    function setLineEndpoints(pathItem, firstPoint, secondPoint) {
        pathItem.pathPoints[0].anchor = firstPoint;
        pathItem.pathPoints[0].leftDirection = firstPoint;
        pathItem.pathPoints[0].rightDirection = firstPoint;
        pathItem.pathPoints[1].anchor = secondPoint;
        pathItem.pathPoints[1].leftDirection = secondPoint;
        pathItem.pathPoints[1].rightDirection = secondPoint;
    }

    /**
     * プレビュー復元用に、水平線・垂直線の座標と線の属性を記録する
     * @param {Object[]} horizontalLines - 水平線
     * @param {Object[]} verticalLines - 垂直線
     * @returns {Object[]} 線ごとの状態
     */
    function captureLineStates(horizontalLines, verticalLines) {
        var allLines = horizontalLines.concat(verticalLines);
        var lineStates = [];
        for (var lineIndex = 0; lineIndex < allLines.length; lineIndex++) {
            var pathItem = allLines[lineIndex].path;
            lineStates.push({
                path: pathItem,
                firstAnchor: pathItem.pathPoints[0].anchor,
                firstLeftDirection: pathItem.pathPoints[0].leftDirection,
                firstRightDirection: pathItem.pathPoints[0].rightDirection,
                secondAnchor: pathItem.pathPoints[1].anchor,
                secondLeftDirection: pathItem.pathPoints[1].leftDirection,
                secondRightDirection: pathItem.pathPoints[1].rightDirection,
                stroked: pathItem.stroked,
                strokeCap: pathItem.strokeCap,
                strokeWidth: pathItem.strokeWidth,
                strokeDashes: pathItem.strokeDashes,
                strokeDashOffset: pathItem.strokeDashOffset
            });
        }
        return lineStates;
    }

    /**
     * 記録した線の状態を復元する
     * @param {Object[]} lineStates - captureLineStates() の戻り値
     * @returns {void}
     */
    function restoreLineStates(lineStates) {
        for (var lineIndex = 0; lineIndex < lineStates.length; lineIndex++) {
            var lineState = lineStates[lineIndex];
            var pathItem = lineState.path;
            pathItem.pathPoints[0].anchor = lineState.firstAnchor;
            pathItem.pathPoints[0].leftDirection = lineState.firstLeftDirection;
            pathItem.pathPoints[0].rightDirection = lineState.firstRightDirection;
            pathItem.pathPoints[1].anchor = lineState.secondAnchor;
            pathItem.pathPoints[1].leftDirection = lineState.secondLeftDirection;
            pathItem.pathPoints[1].rightDirection = lineState.secondRightDirection;
            pathItem.stroked = lineState.stroked;
            pathItem.strokeCap = lineState.strokeCap;
            pathItem.strokeWidth = lineState.strokeWidth;
            pathItem.strokeDashes = lineState.strokeDashes;
            pathItem.strokeDashOffset = lineState.strokeDashOffset;
        }
    }

    // =========================================
    // プレビューとダイアログの値 / Preview and dialog values
    // =========================================

    /**
     * 線幅・破線・整列をまとめて適用する（プレビューと確定で共通）
     * @param {{horizontalLines: Object[], verticalLines: Object[]}} classified - 分類済みの線
     * @param {Object} gridBounds - 外周座標
     * @param {Object} dialogOptions - ダイアログの設定
     * @returns {void}
     */
    function applyLineOptions(classified, gridBounds, dialogOptions) {
        applyRepresentativeStrokeWidth(classified.horizontalLines, classified.verticalLines, dialogOptions);
        if (dialogOptions.convertDashedToSolid) convertDashedLinesToSolid(classified.horizontalLines, classified.verticalLines);
        alignLinesToGridBounds(classified.horizontalLines, classified.verticalLines, gridBounds, dialogOptions);
    }

    /**
     * プレビューを更新する。両モードのプレビューを元に戻してから、プレビューが ON なら今のモードで適用する
     * @param {Object} dialogControls - buildOptionDialog() の戻り値
     * @param {Object} modeSession - main() で作るモードの状態
     * @returns {void}
     */
    function refreshModePreview(dialogControls, modeSession) {
        var isPreviewOn = dialogControls.previewCheckbox.value;
        var isDetailedMode = dialogControls.currentMode === MODE_DETAILED;
        /* 詳細モードのプレビュー中は、分解した外枠を作り直さずに使い回す / Keep the split frame while previewing Advanced mode */
        resetModePreviews(modeSession, isPreviewOn && isDetailedMode);
        if (isPreviewOn) {
            if (isDetailedMode) {
                applyDetailedPreview(dialogControls, openDetailedState(modeSession));
            } else {
                applySimpleSettings(modeSession.simpleTarget, readOptionDialogState(dialogControls));
            }
        }
        app.redraw();
    }

    /**
     * 詳細モードのプレビューを適用する（外枠を四辺に分割が OFF なら、分解した線のまま整列しない）
     * @param {Object} dialogControls - buildOptionDialog() の戻り値
     * @param {Object} detailedState - openDetailedState() の戻り値
     * @returns {void}
     */
    function applyDetailedPreview(dialogControls, detailedState) {
        var previewOptions = readOptionDialogState(dialogControls);
        if (isGridRebuildSkipped(previewOptions, detailedState.expansions.length > 0)) return;
        // プレビュー時は frameToRect, group を適用しない / frameToRect and group are not applied in preview
        previewOptions.frameToRect = false;
        previewOptions.group = false;
        applyLineOptions(detailedState.classified, detailedState.gridBounds, previewOptions);
    }

    /**
     * ダイアログの現在値を読み取る
     * @param {Object} dialogControls - buildOptionDialog() の戻り値
     * @returns {Object} ダイアログの設定
     */
    function readOptionDialogState(dialogControls) {
        var distributionMode = readDistributionMode(dialogControls);
        var isEvenMode = distributionMode !== "none";
        return {
            mode: dialogControls.currentMode,
            averageHorizontal: dialogControls.averageHorizontalCheckbox.value,
            averageVertical: dialogControls.averageVerticalCheckbox.value,
            matchRuleLengths: dialogControls.matchRuleLengthsCheckbox.value,
            distributionMode: distributionMode,
            even: isEvenMode,
            evenHorizontal: isEvenMode && dialogControls.equalizeHorizontalCheckbox.value,
            evenVertical: isEvenMode && dialogControls.equalizeVerticalCheckbox.value,
            projectingCap: dialogControls.projectingCapCheckbox.value,
            convertDashedToSolid: dialogControls.convertDashedToSolidCheckbox.value,
            strokeWidthMode: readStrokeWidthMode(dialogControls),
            specifiedStrokeWidthPt: dialogControls.strokeWidthSpecifiedRadio.value
                ? unitToPt(readNumericText(dialogControls.strokeWidthInput.text, 0), dialogControls.strokeUnit)
                : 0,
            lockFirstColumn: dialogControls.lockFirstColumnCheckbox.value,
            lockFirstRow: dialogControls.lockFirstRowCheckbox.value,
            frameToRect: dialogControls.frameToRectangleCheckbox.value,
            centerPointTextVertically: dialogControls.centerPointTextVerticallyCheckbox.value,
            group: dialogControls.groupingCheckbox.value,
            splitOuterFrame: dialogControls.splitOuterFrameCheckbox.value
        };
    }

    /**
     * 詳細モードの本処理（罫線の整列）を省くかどうか。長方形を分解したのに［外枠を四辺に分割］がオフなら省く（プレビューと確定で共通）
     * @param {Object} dialogOptions - ダイアログの設定
     * @param {boolean} hasExpandedRectangles - 外枠の長方形を分解したかどうか
     * @returns {boolean} 省くなら true
     */
    function isGridRebuildSkipped(dialogOptions, hasExpandedRectangles) {
        return hasExpandedRectangles && !dialogOptions.splitOuterFrame;
    }

    /**
     * 配置モードのラジオから選択中のモードを返す（ExtendScript は入れ子の三項演算子を誤評価するため if で分ける）
     * @param {Object} dialogControls - buildOptionDialog() の戻り値
     * @returns {string} "none" / "evenMergedCell" / "even"
     */
    function readDistributionMode(dialogControls) {
        if (dialogControls.distributionNoneRadio.value) return "none";
        if (dialogControls.distributionEvenMergedCellRadio.value) return "evenMergedCell";
        return "even";
    }

    /**
     * 線幅のラジオから選択中のモードを返す
     * @param {Object} dialogControls - buildOptionDialog() の戻り値
     * @returns {string} "max" / "min" / "specified" / "average"
     */
    function readStrokeWidthMode(dialogControls) {
        if (dialogControls.strokeWidthMaxRadio.value) return "max";
        if (dialogControls.strokeWidthMinRadio.value) return "min";
        if (dialogControls.strokeWidthSpecifiedRadio.value) return "specified";
        return "average";
    }

    /**
     * 数値の文字列を読む（カンマは小数点として扱う）
     * @param {string} text - 入力された文字列
     * @param {number} fallbackValue - 数値にならないときの値
     * @returns {number} 読み取った数値
     */
    function readNumericText(text, fallbackValue) {
        var normalizedText = String(text).replace(/,/g, ".");
        var value = parseFloat(normalizedText);
        if (isNaN(value)) return fallbackValue;
        return value;
    }

    /**
     * 「指定」を選んだときだけ線幅の入力欄と∧∨を有効にする
     * @param {Object} dialogControls - buildOptionDialog() の戻り値
     * @returns {void}
     */
    function syncSpecifiedStrokeWidthInput(dialogControls) {
        setSteppedFieldEnabled(dialogControls.strokeWidthInput, dialogControls.strokeWidthSpecifiedRadio.value);
    }

    // =========================================
    // 線幅と破線 / Stroke width and dashes
    // =========================================

    /**
     * 代表線幅をすべての線に適用する（代表線幅が 0 以下なら何もしない）
     * @param {Object[]} horizontalLines - 水平線
     * @param {Object[]} verticalLines - 垂直線
     * @param {Object} dialogOptions - ダイアログの設定
     * @returns {void}
     */
    function applyRepresentativeStrokeWidth(horizontalLines, verticalLines, dialogOptions) {
        var representativeStrokeWidth = getRepresentativeStrokeWidth(horizontalLines, verticalLines, dialogOptions);
        if (representativeStrokeWidth <= 0) return;
        var allLines = horizontalLines.concat(verticalLines);
        for (var lineIndex = 0; lineIndex < allLines.length; lineIndex++) {
            var pathItem = allLines[lineIndex].path;
            pathItem.stroked = true;
            pathItem.strokeWidth = representativeStrokeWidth;
        }
    }

    /**
     * 設定に応じた代表線幅（最大・最小・平均・指定）を返す
     * @param {Object[]} horizontalLines - 水平線
     * @param {Object[]} verticalLines - 垂直線
     * @param {Object} dialogOptions - ダイアログの設定
     * @returns {number} 代表線幅（pt）。線のある線が無ければ 0
     */
    function getRepresentativeStrokeWidth(horizontalLines, verticalLines, dialogOptions) {
        if (dialogOptions.strokeWidthMode === "specified") {
            return dialogOptions.specifiedStrokeWidthPt;
        }

        var strokeWidths = collectStrokeWidths(horizontalLines.concat(verticalLines));
        if (strokeWidths.length === 0) return 0;

        if (dialogOptions.strokeWidthMode === "max") return Math.max.apply(null, strokeWidths);
        if (dialogOptions.strokeWidthMode === "min") return Math.min.apply(null, strokeWidths);

        var totalStrokeWidth = 0;
        for (var averageIndex = 0; averageIndex < strokeWidths.length; averageIndex++) {
            totalStrokeWidth += strokeWidths[averageIndex];
        }
        return totalStrokeWidth / strokeWidths.length;
    }

    /**
     * 線のある線から線幅を集める
     * @param {Object[]} lines - 線の記録
     * @returns {number[]} 0 より大きい線幅
     */
    function collectStrokeWidths(lines) {
        var strokeWidths = [];
        for (var lineIndex = 0; lineIndex < lines.length; lineIndex++) {
            var pathItem = lines[lineIndex].path;
            if (pathItem.stroked && pathItem.strokeWidth > 0) strokeWidths.push(pathItem.strokeWidth);
        }
        return strokeWidths;
    }

    /**
     * 破線・点線の設定を外して実線にする
     * @param {Object[]} horizontalLines - 水平線
     * @param {Object[]} verticalLines - 垂直線
     * @returns {void}
     */
    function convertDashedLinesToSolid(horizontalLines, verticalLines) {
        var allLines = horizontalLines.concat(verticalLines);
        for (var lineIndex = 0; lineIndex < allLines.length; lineIndex++) {
            var pathItem = allLines[lineIndex].path;
            pathItem.strokeDashes = [];
            pathItem.strokeDashOffset = 0;
        }
    }

    // =========================================
    // 整列 / Alignment
    // =========================================

    /**
     * 配列要素の指定プロパティが targetValue に最も近いインデックスを返す
     * @param {number} targetValue - 基準の値
     * @param {Object[]} items - 候補（1件以上）
     * @param {string} propertyName - 比べるプロパティ名
     * @returns {number} 最も近い要素のインデックス
     */
    function findClosestIndexByProperty(targetValue, items, propertyName) {
        var closestIndex = 0;
        var closestDistance = Math.abs(targetValue - items[0][propertyName]);
        for (var itemIndex = 1; itemIndex < items.length; itemIndex++) {
            var currentDistance = Math.abs(targetValue - items[itemIndex][propertyName]);
            if (currentDistance < closestDistance) {
                closestIndex = itemIndex;
                closestDistance = currentDistance;
            }
        }
        return closestIndex;
    }

    /* 同じ座標とみなす許容誤差（pt） / Tolerance to treat coordinates as identical (pt) */
    var COORDINATE_TOLERANCE = 5.0;

    /**
     * 線を指定プロパティの近さでグループにまとめる（昇順）
     * @param {Object[]} lines - 線の記録
     * @param {string} propertyName - まとめる基準のプロパティ名（x / y）
     * @param {number} tolerance - 同じ座標とみなす差
     * @returns {{coord: number, lines: Object[]}[]} 座標ごとのグループ（coord はグループ内の平均）
     */
    function groupLinesByCoordinate(lines, propertyName, tolerance) {
        var sortedLines = lines.slice();
        sortedLines.sort(function (lineA, lineB) { return lineA[propertyName] - lineB[propertyName]; });
        var coordinateGroups = [];
        for (var lineIndex = 0; lineIndex < sortedLines.length; lineIndex++) {
            var currentLine = sortedLines[lineIndex];
            var currentCoordinate = currentLine[propertyName];
            if (coordinateGroups.length === 0 || Math.abs(currentCoordinate - coordinateGroups[coordinateGroups.length - 1].coord) > tolerance) {
                coordinateGroups.push({ coord: currentCoordinate, lines: [currentLine] });
            } else {
                var lastCoordinateGroup = coordinateGroups[coordinateGroups.length - 1];
                lastCoordinateGroup.lines.push(currentLine);
                var coordinateSum = 0;
                for (var groupedLineIndex = 0; groupedLineIndex < lastCoordinateGroup.lines.length; groupedLineIndex++) {
                    coordinateSum += lastCoordinateGroup.lines[groupedLineIndex][propertyName];
                }
                lastCoordinateGroup.coord = coordinateSum / lastCoordinateGroup.lines.length;
            }
        }
        return coordinateGroups;
    }

    /**
     * 最小値から最大値までを等間隔に分けた座標を返す
     * @param {number} minValue - 最小値
     * @param {number} maxValue - 最大値
     * @param {number} count - 座標の数（2以上）
     * @returns {number[]} 等間隔の座標
     */
    function getEvenlySpacedValues(minValue, maxValue, count) {
        var step = (maxValue - minValue) / (count - 1);
        var evenValues = [];
        for (var valueIndex = 0; valueIndex < count; valueIndex++) {
            evenValues.push(minValue + step * valueIndex);
        }
        return evenValues;
    }

    /**
     * 行（水平線）の新しい Y 座標を決める
     * 1行目を固定するときは、最上と上から2本目を残し、2本目と最下の間を均等に分ける
     * @param {number[]} rowYs - 下から上に並んだ Y 座標
     * @param {Object} gridBounds - 外周座標
     * @param {boolean} shouldEven - 均等にするかどうか（false なら rowYs をそのまま返す）
     * @param {boolean} lockFirstRow - 1行目を固定するかどうか
     * @returns {number[]} 新しい Y 座標
     */
    function resolveRowPositions(rowYs, gridBounds, shouldEven, lockFirstRow) {
        if (!shouldEven) return rowYs;
        var rowCount = rowYs.length;
        if (!(lockFirstRow && rowCount >= 3)) return getEvenlySpacedValues(gridBounds.minY, gridBounds.maxY, rowCount);

        // 1行目（最上）・2行目を固定し、2行目と最下を基準に残りを均等配置 / Lock 1st & 2nd from top; distribute the rest between 2nd-from-top and bottom
        var bottommostY = rowYs[0];
        var lockedAnchorY = rowYs[rowCount - 2];
        var lockedRowStep = (lockedAnchorY - bottommostY) / (rowCount - 2);
        var rowPositions = [];
        for (var rowIndex = 0; rowIndex < rowCount - 1; rowIndex++) {
            rowPositions.push(bottommostY + lockedRowStep * rowIndex);
        }
        rowPositions.push(rowYs[rowCount - 1]);
        return rowPositions;
    }

    /**
     * 列（垂直線）の新しい X 座標を決める
     * 1列目を固定するときは、左端と2本目を残し、2本目と最右の間を均等に分ける
     * @param {number[]} columnXs - 左から右に並んだ X 座標
     * @param {Object} gridBounds - 外周座標
     * @param {boolean} shouldEven - 均等にするかどうか（false なら columnXs をそのまま返す）
     * @param {boolean} lockFirstColumn - 1列目を固定するかどうか
     * @returns {number[]} 新しい X 座標
     */
    function resolveColumnPositions(columnXs, gridBounds, shouldEven, lockFirstColumn) {
        if (!shouldEven) return columnXs;
        var columnCount = columnXs.length;
        if (!(lockFirstColumn && columnCount >= 3)) return getEvenlySpacedValues(gridBounds.minX, gridBounds.maxX, columnCount);

        // 1本目・2本目を固定し、2本目と最右を基準に残りを均等配置 / Lock 1st & 2nd; distribute the rest between 2nd and rightmost
        var lockedAnchorX = columnXs[1];
        var lockedColumnStep = (columnXs[columnCount - 1] - lockedAnchorX) / (columnCount - 2);
        var columnPositions = [columnXs[0]];
        for (var columnIndex = 1; columnIndex < columnCount; columnIndex++) {
            columnPositions.push(lockedAnchorX + lockedColumnStep * (columnIndex - 1));
        }
        return columnPositions;
    }

    /**
     * 線の両端を設定する（必要なら先に突出線端にする）
     * @param {PathItem} pathItem - 2点のパス
     * @param {number[]} firstPoint - 始点 [x, y]
     * @param {number[]} secondPoint - 終点 [x, y]
     * @param {boolean} projectingCap - 突出線端にするかどうか
     * @returns {void}
     */
    function placeGridLine(pathItem, firstPoint, secondPoint, projectingCap) {
        if (projectingCap) pathItem.strokeCap = StrokeCap.PROJECTINGENDCAP;
        setLineEndpoints(pathItem, firstPoint, secondPoint);
    }

    /**
     * 水平線・垂直線を格子に揃える
     * @param {Object[]} horizontalLines - 水平線（均等にするときは Y の昇順に並べ替える）
     * @param {Object[]} verticalLines - 垂直線（均等にするときは X の昇順に並べ替える）
     * @param {Object} gridBounds - 外周座標
     * @param {Object} dialogOptions - ダイアログの設定
     * @returns {void}
     */
    function alignLinesToGridBounds(horizontalLines, verticalLines, gridBounds, dialogOptions) {
        if (dialogOptions.distributionMode === "evenMergedCell") {
            alignLinesWithMergedCellSupport(horizontalLines, verticalLines, gridBounds, dialogOptions);
            return;
        }

        // 水平線の Y 位置を決定（均等配置 or 元の Y）/ Determine Y positions for horizontal lines
        var shouldEvenRows = dialogOptions.evenHorizontal && horizontalLines.length >= 2;
        if (shouldEvenRows) horizontalLines.sort(function (lineA, lineB) { return lineA.y - lineB.y; });
        var horizontalLineYPositions = resolveRowPositions(collectLineValues(horizontalLines, "y"), gridBounds, shouldEvenRows, dialogOptions.lockFirstRow);

        // 垂直線の X 位置を決定（均等配置 or 元の X）/ Determine X positions for vertical lines
        var shouldEvenColumns = dialogOptions.evenVertical && verticalLines.length >= 2;
        if (shouldEvenColumns) verticalLines.sort(function (lineA, lineB) { return lineA.x - lineB.x; });
        var verticalLineXPositions = resolveColumnPositions(collectLineValues(verticalLines, "x"), gridBounds, shouldEvenColumns, dialogOptions.lockFirstColumn);

        // Illustrator は Y 上方向が正 / Illustrator uses positive Y upward
        var topCoordinateY = Math.max(gridBounds.minY, gridBounds.maxY);
        var bottomCoordinateY = Math.min(gridBounds.minY, gridBounds.maxY);

        for (var horizontalIndex = 0; horizontalIndex < horizontalLines.length; horizontalIndex++) {
            placeGridLine(horizontalLines[horizontalIndex].path,
                [gridBounds.minX, horizontalLineYPositions[horizontalIndex]],
                [gridBounds.maxX, horizontalLineYPositions[horizontalIndex]], dialogOptions.projectingCap);
        }
        for (var verticalIndex = 0; verticalIndex < verticalLines.length; verticalIndex++) {
            placeGridLine(verticalLines[verticalIndex].path,
                [verticalLineXPositions[verticalIndex], topCoordinateY],
                [verticalLineXPositions[verticalIndex], bottomCoordinateY], dialogOptions.projectingCap);
        }
    }

    /**
     * 結合セル対応モード：同じ座標の線を 1 行／1 列としてまとめ、両端は直近の交差点にスナップする
     * @param {Object[]} horizontalLines - 水平線
     * @param {Object[]} verticalLines - 垂直線
     * @param {Object} gridBounds - 外周座標
     * @param {Object} dialogOptions - ダイアログの設定
     * @returns {void}
     */
    function alignLinesWithMergedCellSupport(horizontalLines, verticalLines, gridBounds, dialogOptions) {
        var horizontalGroups = groupLinesByCoordinate(horizontalLines, "y", COORDINATE_TOLERANCE);
        var verticalGroups = groupLinesByCoordinate(verticalLines, "x", COORDINATE_TOLERANCE);

        // 各グループの新しい位置（行＝Y、列＝X）/ New position for each group (rows: Y, columns: X)
        var horizontalGroupYPositions = resolveRowPositions(collectLineValues(horizontalGroups, "coord"), gridBounds,
            dialogOptions.evenHorizontal && horizontalGroups.length >= 2, dialogOptions.lockFirstRow);
        var verticalGroupXPositions = resolveColumnPositions(collectLineValues(verticalGroups, "coord"), gridBounds,
            dialogOptions.evenVertical && verticalGroups.length >= 2, dialogOptions.lockFirstColumn);

        // 水平線：同一行のすべてに同じ Y、両端は最寄り列にスナップ / Apply same Y to all lines in a row; snap endpoints to nearest column
        for (var horizontalGroupIndex = 0; horizontalGroupIndex < horizontalGroups.length; horizontalGroupIndex++) {
            var rowCoordinateY = horizontalGroupYPositions[horizontalGroupIndex];
            var rowLines = horizontalGroups[horizontalGroupIndex].lines;
            for (var rowLineIndex = 0; rowLineIndex < rowLines.length; rowLineIndex++) {
                var horizontalLineData = rowLines[rowLineIndex];
                var leftColumnIndex = findClosestIndexByProperty(horizontalLineData.minX, verticalGroups, "coord");
                var rightColumnIndex = findClosestIndexByProperty(horizontalLineData.maxX, verticalGroups, "coord");
                placeGridLine(horizontalLineData.path,
                    [verticalGroupXPositions[leftColumnIndex], rowCoordinateY],
                    [verticalGroupXPositions[rightColumnIndex], rowCoordinateY], dialogOptions.projectingCap);
            }
        }

        // 垂直線：同一列のすべてに同じ X、両端は最寄り行にスナップ / Apply same X to all lines in a column; snap endpoints to nearest row
        for (var verticalGroupIndex = 0; verticalGroupIndex < verticalGroups.length; verticalGroupIndex++) {
            var columnCoordinateX = verticalGroupXPositions[verticalGroupIndex];
            var columnLines = verticalGroups[verticalGroupIndex].lines;
            for (var columnLineIndex = 0; columnLineIndex < columnLines.length; columnLineIndex++) {
                var verticalLineData = columnLines[columnLineIndex];
                var topRowIndex = findClosestIndexByProperty(verticalLineData.maxY, horizontalGroups, "coord");
                var bottomRowIndex = findClosestIndexByProperty(verticalLineData.minY, horizontalGroups, "coord");
                placeGridLine(verticalLineData.path,
                    [columnCoordinateX, horizontalGroupYPositions[topRowIndex]],
                    [columnCoordinateX, horizontalGroupYPositions[bottomRowIndex]], dialogOptions.projectingCap);
            }
        }
    }

    // =========================================
    // 後処理 / Post-processing
    // =========================================

    /**
     * 外周4本（上下の水平線・左右の垂直線）を選び、重複を除いた参照を返す
     * @param {Object[]} horizontalLines - 水平線
     * @param {Object[]} verticalLines - 垂直線
     * @returns {{uniqueOuterPaths: PathItem[], referencePath: PathItem}} 外周のパスと、線の属性を引き継ぐ基準（上辺）
     */
    function pickOuterPaths(horizontalLines, verticalLines) {
        var topLine = null, bottomLine = null, leftLine = null, rightLine = null;
        for (var horizontalIndex = 0; horizontalIndex < horizontalLines.length; horizontalIndex++) {
            if (topLine === null || horizontalLines[horizontalIndex].y > topLine.y) topLine = horizontalLines[horizontalIndex];
            if (bottomLine === null || horizontalLines[horizontalIndex].y < bottomLine.y) bottomLine = horizontalLines[horizontalIndex];
        }
        for (var verticalIndex = 0; verticalIndex < verticalLines.length; verticalIndex++) {
            if (leftLine === null || verticalLines[verticalIndex].x < leftLine.x) leftLine = verticalLines[verticalIndex];
            if (rightLine === null || verticalLines[verticalIndex].x > rightLine.x) rightLine = verticalLines[verticalIndex];
        }
        var outerPathCandidates = [topLine.path, bottomLine.path, leftLine.path, rightLine.path];
        var uniqueOuterPaths = [];
        for (var candidateIndex = 0; candidateIndex < outerPathCandidates.length; candidateIndex++) {
            if (!containsItem(uniqueOuterPaths, outerPathCandidates[candidateIndex])) uniqueOuterPaths.push(outerPathCandidates[candidateIndex]);
        }
        return { uniqueOuterPaths: uniqueOuterPaths, referencePath: topLine.path };
    }

    /**
     * 外周の長方形を作成する（塗り・線の属性は referencePath から引き継ぐ）
     * @param {PathItem} referencePath - 属性と重ね順の基準にするパス
     * @param {Object} gridBounds - 外周座標
     * @returns {PathItem} 作成した長方形
     */
    function createOuterFrameRectangle(referencePath, gridBounds) {
        var parentLayerOrGroup = referencePath.parent;
        // rectangle(top, left, width, height) — Illustrator は Y 上方向が正 / Illustrator uses positive Y upward
        var frameRectangle = parentLayerOrGroup.pathItems.rectangle(
            gridBounds.maxY, gridBounds.minX,
            gridBounds.maxX - gridBounds.minX, gridBounds.maxY - gridBounds.minY
        );
        applyPathAppearance(frameRectangle, capturePathAppearance(referencePath));
        frameRectangle.move(referencePath, ElementPlacement.PLACEAFTER);
        return frameRectangle;
    }

    /**
     * 外周4本の線を1つの長方形に置き換え、グループ化の対象を差し替える
     * @param {{horizontalLines: Object[], verticalLines: Object[]}} classified - 分類済みの線
     * @param {Object} gridBounds - 外周座標
     * @param {PathItem[]} groupTargets - グループ化の対象（全罫線）
     * @returns {PathItem[]} 外周の線を除き、長方形を加えたグループ化の対象
     */
    function replaceOuterLinesWithRectangle(classified, gridBounds, groupTargets) {
        var outerPaths = pickOuterPaths(classified.horizontalLines, classified.verticalLines);
        var frameRectangle = createOuterFrameRectangle(outerPaths.referencePath, gridBounds);
        // outerPaths.uniqueOuterPaths を groupTargets から除外し frameRectangle を追加 / Exclude outerPaths.uniqueOuterPaths from groupTargets and add frameRectangle
        var innerGridItems = [];
        for (var targetIndex = 0; targetIndex < groupTargets.length; targetIndex++) {
            if (!containsItem(outerPaths.uniqueOuterPaths, groupTargets[targetIndex])) innerGridItems.push(groupTargets[targetIndex]);
        }
        innerGridItems.push(frameRectangle);
        // 参照が無効になる前にフィルタを終え、最後に削除 / Finish filtering before references become invalid, then remove them at the end
        for (var removeIndex = 0; removeIndex < outerPaths.uniqueOuterPaths.length; removeIndex++) {
            outerPaths.uniqueOuterPaths[removeIndex].remove();
        }
        return innerGridItems;
    }

    /**
     * 整列後の水平線の Y 座標を、重複を除いて下から順に返す（同じ行に並ぶ結合セルの線は1つにまとめる）
     * @param {Object[]} horizontalLines - 水平線
     * @returns {number[]} 下から上に並んだ Y 座標
     */
    function collectCurrentRowYs(horizontalLines) {
        var currentYs = [];
        for (var lineIndex = 0; lineIndex < horizontalLines.length; lineIndex++) {
            var linePoints = horizontalLines[lineIndex].path.pathPoints;
            currentYs.push((linePoints[0].anchor[1] + linePoints[1].anchor[1]) / 2);
        }
        currentYs.sort(function (firstY, secondY) { return firstY - secondY; });
        var rowYs = [];
        for (var yIndex = 0; yIndex < currentYs.length; yIndex++) {
            if (rowYs.length === 0 || currentYs[yIndex] - rowYs[rowYs.length - 1] > SELECTION_ITEMS_TOLERANCE) rowYs.push(currentYs[yIndex]);
        }
        return rowYs;
    }

    /**
     * オブジェクトが動かせる状態か（自身・親のグループ・レイヤーがロックも非表示もされていない）を返す
     * @param {PageItem} pageItem - 調べるオブジェクト
     * @returns {boolean} 動かせるなら true
     */
    function isEditablePageItem(pageItem) {
        for (var node = pageItem; node && node.typename !== "Document"; node = node.parent) {
            if (node.typename === "Layer") {
                if (node.locked || !node.visible) return false;
            } else if (node.locked || node.hidden) {
                return false;
            }
        }
        return true;
    }

    /**
     * ポイント文字を、中心が含まれる行の上下中央へ移動する（ロック・非表示の文字は動かさない）
     * @param {Object[]} horizontalLines - 水平線（整列後の位置を読む）
     * @param {Object} gridBounds - 外周座標
     * @returns {void}
     */
    function centerPointTextVerticallyInCells(horizontalLines, gridBounds) {
        var rowYs = collectCurrentRowYs(horizontalLines);
        if (rowYs.length < 2) return;

        var documentTextFrames = app.activeDocument.textFrames;
        for (var textIndex = 0; textIndex < documentTextFrames.length; textIndex++) {
            var textFrame = documentTextFrames[textIndex];
            if (textFrame.kind !== TextType.POINTTEXT || !isEditablePageItem(textFrame)) continue;
            var textBounds = textFrame.geometricBounds; // [left, top, right, bottom]（Y上方向が正）
            var textCenterX = (textBounds[0] + textBounds[2]) / 2;
            var textCenterY = (textBounds[1] + textBounds[3]) / 2;
            // グリッド外のテキストは対象外 / Skip text outside the grid bounds
            if (textCenterX < gridBounds.minX || textCenterX > gridBounds.maxX) continue;
            if (textCenterY < gridBounds.minY || textCenterY > gridBounds.maxY) continue;
            // テキストの中心が含まれる行を探す / Find the row whose Y range contains the text center
            var rowBottomY = null, rowTopY = null;
            for (var rowIndex = 0; rowIndex < rowYs.length - 1; rowIndex++) {
                if (textCenterY >= rowYs[rowIndex] && textCenterY <= rowYs[rowIndex + 1]) {
                    rowBottomY = rowYs[rowIndex];
                    rowTopY = rowYs[rowIndex + 1];
                    break;
                }
            }
            if (rowBottomY === null) continue;
            var rowCenterY = (rowBottomY + rowTopY) / 2;
            var deltaY = rowCenterY - textCenterY;
            if (Math.abs(deltaY) > 0.001) textFrame.translate(0, deltaY);
        }
    }

    /**
     * 渡されたアイテムを1つのグループにまとめる
     * @param {PageItem[]} processedItems - まとめるアイテム
     * @returns {GroupItem} 作成したグループ
     */
    function groupProcessedItems(processedItems) {
        var parentContainer = processedItems[0].parent;
        var tableGroup = parentContainer.groupItems.add();
        for (var itemIndex = 0; itemIndex < processedItems.length; itemIndex++) {
            processedItems[itemIndex].move(tableGroup, ElementPlacement.PLACEATEND);
        }
        return tableGroup;
    }

    // =========================================
    // ダイアログ / Dialog
    // =========================================

    /**
     * 縦並びのオプションパネルを追加する（チェックボックス・ラジオボタンが並ぶので間隔を詰める）
     * @param {Group} parentGroup - 追加先
     * @param {string} labelPath - パネル見出しの LABELS パス
     * @returns {Panel} 追加したパネル
     */
    function addOptionPanel(parentGroup, labelPath) {
        var optionPanel = parentGroup.add("panel", undefined, getLabel(labelPath));
        setupPanel(optionPanel, 6);
        return optionPanel;
    }

    /**
     * 横並びの行グループを追加する
     * @param {Panel} parentPanel - 追加先
     * @returns {Group} 追加した行
     */
    function addOptionRow(parentPanel) {
        var optionRow = parentPanel.add("group");
        optionRow.orientation = "row";
        optionRow.alignChildren = ["left", "center"];
        return optionRow;
    }

    /**
     * tooltip 付きのチェックボックスを追加する
     * @param {Object} parentContainer - 追加先のパネルまたはグループ
     * @param {string} labelPath - 表示名の LABELS パス
     * @param {string} tooltipPath - tooltip の LABELS パス
     * @param {boolean} initialValue - 初期値
     * @returns {Checkbox} 追加したチェックボックス
     */
    function addOptionCheckbox(parentContainer, labelPath, tooltipPath, initialValue) {
        var optionCheckbox = parentContainer.add("checkbox", undefined, getLabel(labelPath));
        optionCheckbox.helpTip = getLabel(tooltipPath);
        optionCheckbox.value = initialValue;
        return optionCheckbox;
    }

    /**
     * tooltip 付きのラジオボタンを追加する
     * @param {Panel} parentPanel - 追加先のパネル
     * @param {string} labelPath - 表示名の LABELS パス
     * @param {string} tooltipPath - tooltip の LABELS パス
     * @returns {RadioButton} 追加したラジオボタン
     */
    function addOptionRadio(parentPanel, labelPath, tooltipPath) {
        var optionRadio = parentPanel.add("radiobutton", undefined, getLabel(labelPath));
        optionRadio.helpTip = getLabel(tooltipPath);
        return optionRadio;
    }

    /* 隠したモードのグループの最大サイズ（0 で詰める）と、表示中の最大サイズ / max size of the hidden mode group (0 collapses it) and of the shown one */
    var MODE_GROUP_HIDDEN_SIZE = [0, 0];
    var MODE_GROUP_SHOWN_SIZE = [10000, 10000];

    /**
     * モード切り替えのラジオボタンを追加する（今の選択で使えないモードはディム）
     * @param {Group} parentRow - 追加先の行
     * @param {string} labelPath - 表示名の LABELS パス
     * @param {string} tooltipPath - tooltip の LABELS パス
     * @param {boolean} isAvailable - 今の選択で使えるかどうか
     * @param {boolean} initialValue - 初期値
     * @returns {RadioButton} 追加したラジオボタン
     */
    function addModeRadio(parentRow, labelPath, tooltipPath, isAvailable, initialValue) {
        var modeRadio = addOptionRadio(parentRow, labelPath, tooltipPath);
        if (!isAvailable) modeRadio.helpTip += "\n" + getLabel("tooltip.modeUnavailable");
        modeRadio.enabled = isAvailable;
        modeRadio.value = initialValue;
        return modeRadio;
    }

    /**
     * ダイアログを組み立てる
     * @param {{label: string, pointsPerUnit: number}} strokeUnit - 線の単位
     * @param {Object} modeSession - main() で作るモードの状態
     * @param {string} initialMode - 開いたときのモード（MODE_SIMPLE / MODE_DETAILED）
     * @returns {Object} ダイアログ（optionDialog）と各コントロール
     */
    function buildOptionDialog(strokeUnit, modeSession, initialMode) {
        var optionDialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(optionDialog);

        var simpleTarget = modeSession.simpleTarget;
        var hasRectangles = modeSession.hasRectangles;

        // モード切り替え / Mode switch
        var modeRow = optionDialog.add("group");
        setupRow(modeRow, "left");
        var modeSimpleRadio = addModeRadio(modeRow, "radio.modeSimple", "tooltip.modeSimple",
            !!simpleTarget, initialMode === MODE_SIMPLE);
        var modeDetailedRadio = addModeRadio(modeRow, "radio.modeDetailed", "tooltip.modeDetailed",
            modeSession.canUseDetailedMode, initialMode === MODE_DETAILED);

        /* 2つのモードのグループを重ねる。隠した側は 0 に詰めるので、間隔も 0 にする
           Stack the two mode groups; the hidden one collapses to 0, so no spacing between them */
        var modeStackGroup = optionDialog.add("group");
        modeStackGroup.orientation = "column";
        modeStackGroup.alignChildren = "fill";
        modeStackGroup.spacing = 0;

        // 簡易モード / Simple mode
        var simpleGroup = modeStackGroup.add("group");
        simpleGroup.orientation = "column";
        simpleGroup.alignChildren = "fill";
        var simpleTargetPanel = addOptionPanel(simpleGroup, "panel.target");
        var horizontalRuleCount = simpleTarget ? simpleTarget.horizontalRules.length : 0;
        var verticalRuleCount = simpleTarget ? simpleTarget.verticalRules.length : 0;
        /* 見つかった罫線の向きは ON で開く / Rules found start ON */
        var averageHorizontalCheckbox = addOptionCheckbox(simpleTargetPanel,
            "checkbox.averageHorizontal", "tooltip.averageHorizontal", horizontalRuleCount > 0);
        averageHorizontalCheckbox.enabled = horizontalRuleCount > 0;
        var averageVerticalCheckbox = addOptionCheckbox(simpleTargetPanel,
            "checkbox.averageVertical", "tooltip.averageVertical", verticalRuleCount > 0);
        averageVerticalCheckbox.enabled = verticalRuleCount > 0;
        var matchRuleLengthsCheckbox = addOptionCheckbox(simpleTargetPanel,
            "checkbox.matchRuleLengths", "tooltip.matchRuleLengths", MATCH_LINES_TO_RECT);
        matchRuleLengthsCheckbox.enabled = !!simpleTarget;

        // 詳細モード / Advanced mode
        var detailedGroup = modeStackGroup.add("group");
        detailedGroup.orientation = "column";
        detailedGroup.alignChildren = "fill";

        // メインオプション2カラム / Main options in two columns
        var mainOptionsGroup = detailedGroup.add("group");
        mainOptionsGroup.orientation = "row";
        mainOptionsGroup.alignChildren = ["fill", "top"];
        mainOptionsGroup.spacing = COLUMN_SPACING;

        var leftColumnGroup = mainOptionsGroup.add("group");
        leftColumnGroup.orientation = "column";
        leftColumnGroup.alignChildren = "fill";

        var rightColumnGroup = mainOptionsGroup.add("group");
        rightColumnGroup.orientation = "column";
        rightColumnGroup.alignChildren = "fill";

        // 前処理パネル / Pre-processing panel
        var preprocessingPanel = addOptionPanel(leftColumnGroup, "panel.preprocessing");
        var splitOuterFrameCheckbox = addOptionCheckbox(preprocessingPanel,
            "checkbox.splitFrameToFourSides", "tooltip.splitFrameToFourSides", hasRectangles);
        /* 分解する長方形が無ければ意味が無いのでディム / dimmed when there is no rectangle to split */
        splitOuterFrameCheckbox.enabled = hasRectangles;

        // 配置ラジオボタン / Distribution options
        var distributionPanel = addOptionPanel(leftColumnGroup, "panel.distribution");
        var distributionNoneRadio = addOptionRadio(distributionPanel, "radio.distributionNone", "tooltip.distributionNone");
        var distributionEvenRadio = addOptionRadio(distributionPanel, "radio.distributionEven", "tooltip.distributionEven");
        var distributionEvenMergedCellRadio = addOptionRadio(distributionPanel, "radio.distributionEvenMergedCell", "tooltip.distributionEvenMergedCell");

        // デフォルトは均等＋結合セル対応 / Default is Evenly + merged cells
        distributionEvenMergedCellRadio.value = true;

        // 平均化パネル（デフォルトは両方 OFF）/ Equalize panel (both OFF by default)
        var equalizePanel = addOptionPanel(leftColumnGroup, "panel.equalize");
        var equalizeVerticalRow = addOptionRow(equalizePanel);
        var equalizeVerticalCheckbox = addOptionCheckbox(equalizeVerticalRow, "checkbox.equalizeVertical", "tooltip.equalizeVertical", false);
        var lockFirstColumnCheckbox = addOptionCheckbox(equalizeVerticalRow, "checkbox.lockFirstColumn", "tooltip.lockFirstColumn", false);
        var equalizeHorizontalRow = addOptionRow(equalizePanel);
        var equalizeHorizontalCheckbox = addOptionCheckbox(equalizeHorizontalRow, "checkbox.equalizeHorizontal", "tooltip.equalizeHorizontal", false);
        var lockFirstRowCheckbox = addOptionCheckbox(equalizeHorizontalRow, "checkbox.lockFirstRow", "tooltip.lockFirstRow", false);

        // 線パネル / Line panel
        var linePanel = addOptionPanel(rightColumnGroup, "panel.line");
        var projectingCapCheckbox = addOptionCheckbox(linePanel, "checkbox.projectingCap", "tooltip.projectingCap", true);
        var convertDashedToSolidCheckbox = addOptionCheckbox(linePanel, "checkbox.convertDashedToSolid", "tooltip.convertDashedToSolid", false);

        // 線幅パネル / Stroke width panel
        var strokeWidthPanel = addOptionPanel(linePanel, "panel.strokeWidth");
        var strokeWidthMaxRadio = addOptionRadio(strokeWidthPanel, "radio.strokeWidthMax", "tooltip.strokeWidthMax");
        var strokeWidthMinRadio = addOptionRadio(strokeWidthPanel, "radio.strokeWidthMin", "tooltip.strokeWidthMin");
        var strokeWidthAverageRadio = addOptionRadio(strokeWidthPanel, "radio.strokeWidthAverage", "tooltip.strokeWidthAverage");
        var strokeWidthSpecifiedRadio = addOptionRadio(strokeWidthPanel, "radio.strokeWidthSpecified", "tooltip.strokeWidthSpecified");

        /* 項目名は「指定」のラジオが兼ねる。0.01以上（0 だと線幅を変えられないため。onStep は bindOptionDialogEvents() で入れる）
           The "Specified" radio serves as the label; 0.01 or more, since 0 cannot be applied */
        var strokeWidthSpecifiedInputGroup = addOptionRow(strokeWidthPanel);
        var strokeWidthInput = addSteppedField(strokeWidthSpecifiedInputGroup, { text: "0.25", characters: 4, step: 1, min: 0.01 });
        strokeWidthInput.helpTip = getLabel("tooltip.strokeWidthSpecified");
        strokeWidthSpecifiedInputGroup.add("statictext", undefined, strokeUnit.label);

        // デフォルトは平均（表示前なので描き直さずに無効にする）/ Default is average; disabled without redrawing before show
        strokeWidthAverageRadio.value = true;
        strokeWidthInput.enabled = false;
        strokeWidthInput.fieldLabel.enabled = false;
        strokeWidthInput.stepperGroup.enabled = false;

        // 後処理パネル / Post-processing panel
        var postProcessingPanel = addOptionPanel(leftColumnGroup, "panel.postProcessing");
        var frameToRectangleCheckbox = addOptionCheckbox(postProcessingPanel,
            "checkbox.frameToRect", "tooltip.frameToRect", hasRectangles);
        var centerPointTextVerticallyCheckbox = addOptionCheckbox(postProcessingPanel,
            "checkbox.centerPointTextVertically", "tooltip.centerPointTextVertically", false);
        var groupingCheckbox = addOptionCheckbox(postProcessingPanel, "checkbox.grouping", "tooltip.grouping", false);

        // 下段：左＝プレビュー、右＝ボタン / Bottom row: left=preview, right=buttons
        var buttonRow = addButtonRow(optionDialog);
        /* 簡易モードはプレビュー ON、詳細モードは OFF で開く / Preview starts ON in Simple mode and OFF in Advanced mode */
        var previewCheckbox = addOptionCheckbox(buttonRow.leftGroup, "checkbox.preview", "tooltip.preview", initialMode === MODE_SIMPLE);
        buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });

        return {
            optionDialog: optionDialog,
            currentMode: initialMode,
            modeDialogSizes: null,
            modeSimpleRadio: modeSimpleRadio,
            modeDetailedRadio: modeDetailedRadio,
            simpleGroup: simpleGroup,
            detailedGroup: detailedGroup,
            averageHorizontalCheckbox: averageHorizontalCheckbox,
            averageVerticalCheckbox: averageVerticalCheckbox,
            matchRuleLengthsCheckbox: matchRuleLengthsCheckbox,
            previewCheckbox: previewCheckbox,
            distributionNoneRadio: distributionNoneRadio,
            distributionEvenRadio: distributionEvenRadio,
            distributionEvenMergedCellRadio: distributionEvenMergedCellRadio,
            projectingCapCheckbox: projectingCapCheckbox,
            convertDashedToSolidCheckbox: convertDashedToSolidCheckbox,
            strokeWidthMaxRadio: strokeWidthMaxRadio,
            strokeWidthMinRadio: strokeWidthMinRadio,
            strokeWidthAverageRadio: strokeWidthAverageRadio,
            strokeWidthSpecifiedRadio: strokeWidthSpecifiedRadio,
            strokeWidthInput: strokeWidthInput,
            strokeUnit: strokeUnit,
            frameToRectangleCheckbox: frameToRectangleCheckbox,
            centerPointTextVerticallyCheckbox: centerPointTextVerticallyCheckbox,
            groupingCheckbox: groupingCheckbox,
            splitOuterFrameCheckbox: splitOuterFrameCheckbox,
            equalizeVerticalCheckbox: equalizeVerticalCheckbox,
            equalizeHorizontalCheckbox: equalizeHorizontalCheckbox,
            lockFirstColumnCheckbox: lockFirstColumnCheckbox,
            lockFirstRowCheckbox: lockFirstRowCheckbox
        };
    }

    /**
     * ダイアログのコントロールにクリック等の処理を結び付ける
     * @param {Object} dialogControls - buildOptionDialog() の戻り値
     * @param {Function} refreshPreview - プレビューを更新する関数
     * @returns {void}
     */
    function bindOptionDialogEvents(dialogControls, refreshPreview) {
        var equalizeVerticalCheckbox = dialogControls.equalizeVerticalCheckbox;
        var equalizeHorizontalCheckbox = dialogControls.equalizeHorizontalCheckbox;

        /**
         * 配置モードに応じて平均化パネルの有効／無効を同期する
         * @returns {void}
         */
        function syncEqualizePanelEnabled() {
            var isEqualizeEnabled = !dialogControls.distributionNoneRadio.value;
            equalizeVerticalCheckbox.enabled = isEqualizeEnabled;
            equalizeHorizontalCheckbox.enabled = isEqualizeEnabled;
            dialogControls.lockFirstColumnCheckbox.enabled = isEqualizeEnabled && equalizeVerticalCheckbox.value;
            dialogControls.lockFirstRowCheckbox.enabled = isEqualizeEnabled && equalizeHorizontalCheckbox.value;
        }

        /**
         * 縦罫／横罫のチェックボックスの処理を設定する。option＋クリックでもう一方も同じ状態にする
         * @param {Checkbox} clickedCheckbox - クリックされるチェックボックス
         * @param {Checkbox} otherCheckbox - そろえるチェックボックス
         * @returns {void}
         */
        function bindEqualizeCheckbox(clickedCheckbox, otherCheckbox) {
            clickedCheckbox.onClick = function () {
                if (ScriptUI.environment.keyboardState.altKey) {
                    otherCheckbox.value = clickedCheckbox.value;
                }
                syncEqualizePanelEnabled();
                refreshPreview();
            };
        }

        var onDistributionClick = function () {
            syncEqualizePanelEnabled();
            refreshPreview();
        };
        var onStrokeWidthClick = function () {
            syncSpecifiedStrokeWidthInput(dialogControls);
            refreshPreview();
        };

        syncEqualizePanelEnabled();

        dialogControls.previewCheckbox.onClick = refreshPreview;
        dialogControls.distributionNoneRadio.onClick = onDistributionClick;
        dialogControls.distributionEvenRadio.onClick = onDistributionClick;
        dialogControls.distributionEvenMergedCellRadio.onClick = onDistributionClick;
        bindEqualizeCheckbox(equalizeVerticalCheckbox, equalizeHorizontalCheckbox);
        bindEqualizeCheckbox(equalizeHorizontalCheckbox, equalizeVerticalCheckbox);
        dialogControls.lockFirstColumnCheckbox.onClick = refreshPreview;
        dialogControls.lockFirstRowCheckbox.onClick = refreshPreview;
        dialogControls.projectingCapCheckbox.onClick = refreshPreview;
        dialogControls.convertDashedToSolidCheckbox.onClick = refreshPreview;
        dialogControls.strokeWidthMaxRadio.onClick = onStrokeWidthClick;
        dialogControls.strokeWidthMinRadio.onClick = onStrokeWidthClick;
        dialogControls.strokeWidthAverageRadio.onClick = onStrokeWidthClick;
        dialogControls.strokeWidthSpecifiedRadio.onClick = onStrokeWidthClick;
        dialogControls.strokeWidthInput.onChanging = refreshPreview;
        /* 確定時は addSteppedField() の正規化（計算式・下限・不正値の差し戻し）のあとに更新する
           On commit, refresh after addSteppedField()'s normalization */
        var normalizeStrokeWidthInput = dialogControls.strokeWidthInput.onChange;
        dialogControls.strokeWidthInput.onChange = function () {
            normalizeStrokeWidthInput();
            refreshPreview();
        };
        /* ∧∨・↑↓キーで増減したあと / after stepping with the stepper or arrow keys */
        dialogControls.strokeWidthInput.stepperGroup.stepOptions.onStep = function () {
            if (!dialogControls.strokeWidthSpecifiedRadio.value) dialogControls.strokeWidthSpecifiedRadio.value = true;
            syncSpecifiedStrokeWidthInput(dialogControls);
            refreshPreview();
        };
        // 外枠分割トグル：分割済みの線に対して整列処理（プレビュー）を再実行 / Toggle: re-run alignment preview on the already-split lines
        dialogControls.splitOuterFrameCheckbox.onClick = refreshPreview;
    }

    /**
     * 簡易モードのチェックボックスの処理を結び付ける。option＋クリックで、有効なもう一方も同じ状態にする
     * @param {Object} dialogControls - buildOptionDialog() の戻り値
     * @param {Function} refreshPreview - プレビューを更新する関数
     * @returns {void}
     */
    function bindSimpleModeEvents(dialogControls, refreshPreview) {
        /**
         * 横罫・縦罫のチェックボックスの処理を設定する
         * @param {Checkbox} clickedCheckbox - クリックされるチェックボックス
         * @param {Checkbox} otherCheckbox - そろえるチェックボックス
         * @returns {void}
         */
        function bindRuleCheckbox(clickedCheckbox, otherCheckbox) {
            clickedCheckbox.onClick = function () {
                if (ScriptUI.environment.keyboardState.altKey && otherCheckbox.enabled) {
                    otherCheckbox.value = clickedCheckbox.value;
                }
                refreshPreview();
            };
        }

        bindRuleCheckbox(dialogControls.averageHorizontalCheckbox, dialogControls.averageVerticalCheckbox);
        bindRuleCheckbox(dialogControls.averageVerticalCheckbox, dialogControls.averageHorizontalCheckbox);
        dialogControls.matchRuleLengthsCheckbox.onClick = refreshPreview;
    }

    /**
     * モードのラジオボタンの処理を結び付ける（ダイアログの大きさを合わせ直してからプレビューを更新する）
     * @param {Object} dialogControls - buildOptionDialog() の戻り値
     * @param {Function} refreshPreview - プレビューを更新する関数
     * @returns {void}
     */
    function bindModeEvents(dialogControls, refreshPreview) {
        dialogControls.modeSimpleRadio.onClick = function () {
            switchDialogMode(dialogControls, MODE_SIMPLE);
            refreshPreview();
        };
        dialogControls.modeDetailedRadio.onClick = function () {
            switchDialogMode(dialogControls, MODE_DETAILED);
            refreshPreview();
        };
    }

    /**
     * モードのグループを表示し、もう一方を隠して 0 に詰める（レイアウトは呼ぶ側で行う）
     * @param {Object} dialogControls - buildOptionDialog() の戻り値
     * @param {string} mode - 表示するモード
     * @returns {void}
     */
    function showModeGroup(dialogControls, mode) {
        var isSimple = mode === MODE_SIMPLE;
        dialogControls.simpleGroup.visible = isSimple;
        dialogControls.simpleGroup.maximumSize = isSimple ? MODE_GROUP_SHOWN_SIZE : MODE_GROUP_HIDDEN_SIZE;
        dialogControls.detailedGroup.visible = !isSimple;
        dialogControls.detailedGroup.maximumSize = isSimple ? MODE_GROUP_HIDDEN_SIZE : MODE_GROUP_SHOWN_SIZE;
    }

    /**
     * 表示前に、モードごとのダイアログの大きさを測っておき、開くときのモードで組み直す
     * @param {Object} dialogControls - buildOptionDialog() の戻り値
     * @returns {void}
     */
    function measureModeDialogSizes(dialogControls) {
        var optionDialog = dialogControls.optionDialog;
        var modes = [MODE_SIMPLE, MODE_DETAILED];
        var modeSizes = {};
        for (var modeIndex = 0; modeIndex < modes.length; modeIndex++) {
            showModeGroup(dialogControls, modes[modeIndex]);
            optionDialog.layout.layout(true);
            if (optionDialog.size) modeSizes[modes[modeIndex]] = [optionDialog.size.width, optionDialog.size.height];
        }
        dialogControls.modeDialogSizes = modeSizes;
        showModeGroup(dialogControls, dialogControls.currentMode);
        optionDialog.layout.layout(true);
    }

    /**
     * 表示中のダイアログのモードを切り替え、測っておいた大きさに組み直す
     * 一度配置したあとは layout だけでは大きさが変わらないので、size も入れ直す
     * @param {Object} dialogControls - buildOptionDialog() の戻り値
     * @param {string} mode - 切り替え先のモード
     * @returns {void}
     */
    function switchDialogMode(dialogControls, mode) {
        if (dialogControls.currentMode === mode) return;
        dialogControls.currentMode = mode;
        var optionDialog = dialogControls.optionDialog;
        showModeGroup(dialogControls, mode);
        optionDialog.layout.layout(true);
        var modeSize = dialogControls.modeDialogSizes && dialogControls.modeDialogSizes[mode];
        if (modeSize) {
            optionDialog.size = [modeSize[0], modeSize[1]];
            optionDialog.layout.resize();
        }
    }

    /**
     * ダイアログを表示してオプションを受け取る。閉じたときは両モードのプレビューを元に戻す
     * （詳細モードで確定したときだけ、分解した外枠を確定処理のために残す）
     * @param {Object} modeSession - main() で作るモードの状態
     * @param {{label: string, pointsPerUnit: number}} strokeUnit - 線の単位
     * @returns {Object|null} ダイアログの設定。キャンセルなら null
     */
    function showOptionDialog(modeSession, strokeUnit) {
        var initialMode = resolveInitialMode(modeSession);
        var dialogControls = buildOptionDialog(strokeUnit, modeSession, initialMode);
        var refreshPreview = function () {
            refreshModePreview(dialogControls, modeSession);
        };
        bindOptionDialogEvents(dialogControls, refreshPreview);
        bindSimpleModeEvents(dialogControls, refreshPreview);
        bindModeEvents(dialogControls, refreshPreview);
        /* フッターは、ウィンドウの大きさを決めるレイアウトより前に足す（後だと表示されない） / Add the footer before the layout that fixes the window size, or it will not show */
        addVersionFooter(dialogControls.optionDialog);
        measureModeDialogSizes(dialogControls);

        /* 簡易モードはプレビュー ON で開く。表示前はチェックボックスの値を読み戻せないので、初期値から適用する
           Simple mode opens with Preview ON; checkbox values cannot be read back before show, so apply the initial values */
        if (initialMode === MODE_SIMPLE) {
            applySimpleSettings(modeSession.simpleTarget, {
                averageHorizontal: modeSession.simpleTarget.horizontalRules.length > 0,
                averageVertical: modeSession.simpleTarget.verticalRules.length > 0,
                matchRuleLengths: MATCH_LINES_TO_RECT
            });
            app.redraw();
        }

        prepareDialogWindow(dialogControls.optionDialog, SCRIPT_NAME);
        var dialogResult = dialogControls.optionDialog.show();
        var dialogOptions = (dialogResult === 1) ? readOptionDialogState(dialogControls) : null;
        resetModePreviews(modeSession, !!dialogOptions && dialogOptions.mode === MODE_DETAILED);
        if (!dialogOptions) app.redraw();
        return dialogOptions;
    }

    /* 定数の代入がすべて済んでから実行する / run only after every constant above has been assigned */
    main();

})();
