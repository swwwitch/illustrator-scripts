#target illustrator
#targetengine "AutoTouchTypeEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.AutoTouchType
Meta-Default-language=ja
Name=文字タッチツールの調整をランダムに付与
Name[en]=Randomize touch type adjustments
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.4.5
Release-Date=2026-02-16
Tags=text,テキスト
X-com.swwwitch-Script-Name=AutoTouchType
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AutoTouchType.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AutoTouchType.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/ne6545c4717af
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/AutoTouchType.jsx
Description-BEGIN
[ja]
選択したテキストの各文字に対して、ベースライン・比率・回転・カーニング・トラッキングをランダムに付与します。
seed付きの乱数でプレビューの見た目を安定させ、文字回転を適用したときはトラッキングを自動補正します。
[en]
Randomizes the baseline shift, scale, rotation, kerning and tracking of each character in the selected text.
A seeded RNG keeps the preview stable, and the tracking is corrected automatically when character rotation is applied.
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
    "Version": "1.4.5",
    "Name": "文字タッチツールの調整をランダムに付与",
    "X-com.swwwitch-Script-Name": "AutoTouchType",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AutoTouchType.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AutoTouchType.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/ne6545c4717af",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/AutoTouchType.jsx"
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

    /* 「犯行声明文」風の背景を置くレイヤー名とグループ名（グループ名の後ろにテキストごとの ID を付ける）
       Layer and group that hold the ransom-note backgrounds (each group name ends with the text's ID) */
    var RANSOM_BG_LAYER_NAME = "__AutoTouchType_BG__";
    var RANSOM_BG_GROUP_NAME = "__BGRects__";
    /* テキストフレームに背景グループの ID を控えるタグ名 / Tag on the text frame that holds its background group ID */
    var RANSOM_BG_TAG_NAME = "AutoTouchTypeBG";

    /* 背景長方形の余白・ゆがみ量（pt）とグレー濃度（%）/ Padding, jitter (pt) and gray range (%) of the background rectangles */
    var RANSOM_RECT_PADDING_PT = 1;
    var RANSOM_RECT_JITTER_PT = 1;
    var RANSOM_GRAY_MIN = 10;
    var RANSOM_GRAY_MAX = 50;

    /* 「犯行声明文」風のトラッキング初期値（1/1000em）/ Default ransom-note tracking (1/1000 em) */
    var RANSOM_TRACKING_DEFAULT = 200;

    /* 文字タッチの初期値 / Default touch amounts */
    var DEFAULT_SCALE_PERCENT = 10;
    var DEFAULT_KERNING_EM = 50;
    var DEFAULT_ROTATION_DEG = 5;

    /* スライダーの範囲 / Slider ranges */
    var SCALE_SLIDER_MAX = 200;
    var KERNING_SLIDER_MIN = -200;
    var KERNING_SLIDER_MAX = 200;
    var ROTATION_SLIDER_MAX = 30;
    var BASELINE_SLIDER_MAX_FALLBACK = 50;
    var ZOOM_MIN_PERCENT = 10;
    var ZOOM_MAX_PERCENT = 1600;

    /* ズームの画面更新の間引き（ミリ秒）/ Zoom redraw throttling in milliseconds */
    var ZOOM_THROTTLE_MS = 150;

    /* 文字回転に対するトラッキング補正の係数 / Factors of the rotation tracking compensation */
    var ROTATION_GAP_FACTOR_AFTER_POSITIVE = 680;
    var ROTATION_GAP_FACTOR_AFTER_NEGATIVE = 1050;
    var ROTATION_GAP_FACTOR_BEFORE = 180;
    var ROTATION_GAP_UPPERCASE_BEFORE = 0.6;
    var ROTATION_GAP_UPPERCASE_AFTER = 1.05;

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

    var SLIDER_WIDTH = 180;
    var ZOOM_SLIDER_WIDTH = 270;
    var TOGGLE_WIDTH = 15;
    var VALUE_FIELD_CHARS = 4;
    var RANSOM_FIELD_CHARS = 5;
    var SMALL_BUTTON_SIZE = [74, 22];
    var TOUCH_BUTTON_ROW_TOP_MARGIN = 10;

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
            title: { ja: "オート文字タッチツール", en: "Auto Touch Type Tool" }
        },
        panel: {
            touch: {
                ja: "位置・スケール・回転などの「ゆらぎ」",
                en: "Position, Scale and Rotation Variation"
            },
            font: { ja: "フォント", en: "Font" },
            ransom: { ja: "オプション", en: "Options" }
        },
        checkbox: {
            randomFont: { ja: "1文字ごとに変更", en: "Change per character" },
            japaneseOnly: { ja: "和文フォントに限定", en: "Japanese only" },
            excludeKana: { ja: "かなフォントを除く", en: "Exclude kana fonts" },
            ransomEnabled: { ja: "「犯行声明文」風", en: "Ransom-note style" },
            ransomTracking: { ja: "トラッキング調整", en: "Adjust tracking" },
            rotationTracking: {
                ja: "文字回転によるトラッキング補正",
                en: "Tracking compensation for rotation"
            },
            lightMode: { ja: "軽量モード", en: "Light mode" }
        },
        fieldLabel: {
            baseline: { ja: "ベースライン", en: "Baseline" },
            scale: { ja: "水平／垂直比率", en: "Scale" },
            rotation: { ja: "文字回転", en: "Rotation" },
            kerning: { ja: "カーニング", en: "Kerning" },
            zoom: { ja: "ズーム", en: "Zoom" }
        },
        button: {
            randomize: { ja: "ランダム", en: "Random" },
            reset: { ja: "リセット", en: "Reset" },
            allOn: { ja: "すべてON", en: "All ON" },
            allOff: { ja: "すべてOFF", en: "All OFF" },
            cancel: { ja: "キャンセル", en: "Cancel" },
            ok: { ja: "OK", en: "OK" }
        },
        alert: {
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            selectText: { ja: "テキストを選択してください。", en: "Please select text." },
            selectTextRange: {
                ja: "テキスト、または文字を選択してください。",
                en: "Please select a text object or characters."
            },
            enterNumber: { ja: "数値を入力してください。", en: "Please enter a number." },
            noJapaneseFonts: { ja: "和文フォントが見つかりません。", en: "No Japanese fonts were found." }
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
            randomFont: { ja: "1文字ずつフォントを入れ替えます。", en: "Swaps the font of each character." },
            japaneseOnly: { ja: "入れ替え先を和文フォントだけに絞ります。", en: "Limits the replacement fonts to Japanese fonts." },
            excludeKana: {
                ja: "漢字を持たないかなフォント（MLチョコレート・ほんまるかな など）を入れ替え先から外します。",
                en: "Leaves out kana-only fonts without kanji (such as ML Chocolate and Hommaru Kana)."
            },
            ransomEnabled: {
                ja: "OK時に1文字ずつグレーの背景を敷き、切り貼りしたような見た目にします。",
                en: "On OK, puts a gray patch behind each character, like letters cut from a magazine."
            },
            ransomTracking: {
                ja: "字間を広げ、背景どうしが重なりにくくします。",
                en: "Widens the letter spacing so the patches overlap less."
            },
            ransomTrackingValue: { ja: "元の字間に足す量です。単位は1/1000em。", en: "Amount added to the original spacing, in 1/1000 em." },
            baselineEnabled: { ja: "ベースラインシフトをかけるかどうかです。", en: "Whether to apply a baseline shift." },
            baseline: { ja: "1文字ずつ上下にずらす最大量です。", en: "Maximum amount each character is shifted up or down." },
            scaleEnabled: { ja: "文字を長体・平体にするかどうかです。", en: "Whether to condense or extend the characters." },
            scale: {
                ja: "1文字ずつ変える水平／垂直比率の最大量です。",
                en: "Maximum change applied to each character's horizontal and vertical scale."
            },
            kerningEnabled: { ja: "字間をばらつかせるかどうかです。", en: "Whether to vary the spacing between characters." },
            kerning: { ja: "1文字ずつ変える字間の最大量です。単位は1/1000em。", en: "Maximum spacing change per character, in 1/1000 em." },
            rotationEnabled: { ja: "文字を回転させるかどうかです。", en: "Whether to rotate the characters." },
            rotation: { ja: "1文字ずつ回転させる最大角度です。", en: "Maximum rotation applied to each character." },
            rotationTracking: {
                ja: "回転で広がった見た目の幅を、字間で打ち消します。",
                en: "Offsets the apparent width added by the rotation with the letter spacing."
            },
            allOn: { ja: "文字タッチの4項目をすべてオンにします。", en: "Turns on all four touch settings." },
            allOff: { ja: "文字タッチの4項目をすべてオフにします。", en: "Turns off all four touch settings." },
            zoom: {
                ja: "作業中の画面表示倍率を変えます。結果には影響しません。",
                en: "Changes the view zoom while you work. It does not affect the result."
            },
            lightMode: {
                ja: "ドラッグ中は画面表示倍率を変えず、離したときにまとめて反映します。",
                en: "Applies the zoom only when the drag ends, instead of while dragging."
            },
            randomize: { ja: "同じ設定のまま、乱数だけ振り直します。", en: "Re-rolls the randomness while keeping the same settings." },
            reset: {
                ja: "選択したテキストの文字属性を初期状態に戻します。",
                en: "Restores the character attributes of the selected text."
            }
        }
    };

    // =========================================
    // 単位 / Units
    // =========================================

    /* 単位テーブル（配列の添字が rulerType コードと一致：0=in, 1=mm, 2=pt …）/ Unit table; the array index equals the rulerType code */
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

    /* Q ではなく H と表示する設定キー / Preference keys that display H instead of Q */
    var HA_UNIT_PREF_KEYS = { "rulerType": true, "strokeUnits": true, "text/asianunits": true };

    /**
     * 設定キーごとの単位情報を取得する
     * @param {string} prefKey - 環境設定キー（省略時は "rulerType"）
     * @returns {{code: number, label: string, pointsPerUnit: number}} 単位情報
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
    // メイン処理 / Main
    // =========================================

    if (app.documents.length === 0) { alert(getLabel("alert.noDocument")); return; }
    var doc = app.activeDocument;
    if (!doc.selection || doc.selection.length === 0) { alert(getLabel("alert.selectText")); return; }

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

    // -----------------------------------------
    // 画面表示倍率 / View zoom
    // -----------------------------------------

    /**
     * バウンディングボックスの中心点を返す
     * @param {number[]} bounds - [left, top, right, bottom]
     * @returns {number[]} [x, y]
     */
    function getBoundsCenter(bounds) {
        return [bounds[0] + (bounds[2] - bounds[0]) / 2, bounds[1] + (bounds[3] - bounds[1]) / 2];
    }

    /**
     * 表示倍率をスライダーの範囲に収める
     * @param {number} zoomPercent - 表示倍率（%）
     * @returns {number} 範囲内に丸めた表示倍率（%）
     */
    function clampZoomPercent(zoomPercent) {
        var percent = Math.round(zoomPercent);
        if (percent < ZOOM_MIN_PERCENT) percent = ZOOM_MIN_PERCENT;
        if (percent > ZOOM_MAX_PERCENT) percent = ZOOM_MAX_PERCENT;
        return percent;
    }

    var docView = doc.activeView; /* 複数ウィンドウで開いていても今のウィンドウ / the current window even with multiple windows */
    var originalZoomFactor = docView.zoom;
    var originalCenterPoint = docView.centerPoint;
    var zoomCenterPoint = originalCenterPoint;
    /* 選択が TextRange だと境界を測れない（null で例外になる） / A TextRange selection has no bounds (null throws) */
    try {
        zoomCenterPoint = getBoundsCenter(getClipAwareUnionBounds(doc.selection, true));
    } catch (e) { }

    /**
     * 指定した表示倍率でドキュメントを表示し直す
     * @param {number} zoomPercent - 表示倍率（%）
     * @returns {void}
     */
    function applyZoomPercent(zoomPercent) {
        docView.zoom = clampZoomPercent(zoomPercent) / 100.0;
        if (zoomCenterPoint) docView.centerPoint = zoomCenterPoint;
        app.redraw();
    }

    /**
     * 開始時の表示倍率と表示位置に戻す
     * @returns {void}
     */
    function restoreOriginalView() {
        docView.zoom = originalZoomFactor;
        docView.centerPoint = originalCenterPoint;
        app.redraw();
    }

    // -----------------------------------------
    // 「犯行声明文」風の背景 / Ransom-note backgrounds
    // -----------------------------------------

    /**
     * 選択範囲に含まれるテキストフレームを重複なく集める
     * @param {Object[]} selectionItems - 選択オブジェクトの配列
     * @returns {TextFrame[]} テキストフレームの配列
     */
    function getSelectionTextFrames(selectionItems) {
        /* 文字編集中の選択はフレームにする（グループの中は見ない） / A text-editing selection resolves to its frame (groups are not entered) */
        return collectSelectionTextFrames(selectionItems, { enterGroups: false });
    }

    /**
     * 背景用レイヤーを探す
     * @returns {Layer|null} 背景用レイヤー（無ければ null）
     */
    function findRansomBgLayer() {
        for (var i = 0; i < doc.layers.length; i++) {
            if (doc.layers[i].name === RANSOM_BG_LAYER_NAME) return doc.layers[i];
        }
        return null;
    }

    /**
     * 背景用レイヤーを探し、無ければ作る
     * @returns {Layer} 背景用レイヤー
     */
    function ensureRansomBgLayer() {
        var bgLayer = findRansomBgLayer();
        if (bgLayer) return bgLayer;
        bgLayer = doc.layers.add();
        bgLayer.name = RANSOM_BG_LAYER_NAME;
        return bgLayer;
    }

    /**
     * テキストフレームに控えた背景グループの ID を読む
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {string} ID（背景が無ければ ""）
     */
    function getRansomBgId(textFrame) {
        /* タグを読めない種類は背景なしとみなす / Treat unreadable tags as no background */
        try {
            for (var i = 0; i < textFrame.tags.length; i++) {
                if (textFrame.tags[i].name === RANSOM_BG_TAG_NAME) return String(textFrame.tags[i].value);
            }
        } catch (e) { }
        return "";
    }

    /**
     * テキストフレームに背景グループの ID を控える
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @param {string} bgId - 背景グループの ID
     * @returns {void}
     */
    function setRansomBgId(textFrame, bgId) {
        for (var i = 0; i < textFrame.tags.length; i++) {
            if (textFrame.tags[i].name === RANSOM_BG_TAG_NAME) {
                textFrame.tags[i].value = bgId;
                return;
            }
        }
        var bgTag = textFrame.tags.add();
        bgTag.name = RANSOM_BG_TAG_NAME;
        bgTag.value = bgId;
    }

    /**
     * 指定した ID の背景グループを削除する
     * @param {Layer} bgLayer - 背景用レイヤー
     * @param {string} bgId - 背景グループの ID
     * @returns {void}
     */
    function removeRansomBgGroup(bgLayer, bgId) {
        if (!bgLayer || !bgId) return;
        for (var i = bgLayer.groupItems.length - 1; i >= 0; i--) {
            if (bgLayer.groupItems[i].name === RANSOM_BG_GROUP_NAME + bgId) bgLayer.groupItems[i].remove();
        }
    }

    /**
     * min以上max以下の整数を返す
     * @param {number} minValue - 最小値
     * @param {number} maxValue - 最大値
     * @returns {number} 乱数
     */
    function randomIntBetween(minValue, maxValue) {
        return Math.floor(Math.random() * (maxValue - minValue + 1)) + minValue;
    }

    /**
     * 濃度をばらつかせたグレーを作る
     * @returns {GrayColor} 背景用のグレー
     */
    function createRandomGrayFill() {
        var grayColor = new GrayColor();
        grayColor.gray = randomIntBetween(RANSOM_GRAY_MIN, RANSOM_GRAY_MAX);
        return grayColor;
    }

    /**
     * 長方形の4隅を外側へランダムにずらす
     * @param {PathItem} rectPath - 対象の長方形
     * @param {number} maxOffsetPt - ずらす最大量（pt）
     * @returns {void}
     */
    function expandRectCornersRandomly(rectPath, maxOffsetPt) {
        if (!rectPath.pathPoints || rectPath.pathPoints.length < 4) return;
        var bounds = rectPath.geometricBounds;
        var centerX = (bounds[0] + bounds[2]) / 2;
        var centerY = (bounds[1] + bounds[3]) / 2;
        for (var i = 0; i < rectPath.pathPoints.length; i++) {
            var pathPoint = rectPath.pathPoints[i];
            var anchorX = pathPoint.anchor[0];
            var anchorY = pathPoint.anchor[1];
            var dx = anchorX - centerX;
            var dy = anchorY - centerY;
            var distance = Math.sqrt(dx * dx + dy * dy);
            if (!distance) continue;
            var offsetDistance = Math.random() * maxOffsetPt;
            var offsetX = (dx / distance) * offsetDistance;
            var offsetY = (dy / distance) * offsetDistance;
            pathPoint.anchor = [anchorX + offsetX, anchorY + offsetY];
            pathPoint.leftDirection = [pathPoint.leftDirection[0] + offsetX, pathPoint.leftDirection[1] + offsetY];
            pathPoint.rightDirection = [pathPoint.rightDirection[0] + offsetX, pathPoint.rightDirection[1] + offsetY];
        }
    }

    /**
     * 1文字分のバウンディングボックスから背景の長方形を作る
     * @param {GroupItem} bgGroup - 背景用グループ
     * @param {number[]} charBounds - [left, top, right, bottom]
     * @returns {PathItem|null} 作成した長方形（作れないときは null）
     */
    function addRansomRect(bgGroup, charBounds) {
        var rectLeft = charBounds[0] - RANSOM_RECT_PADDING_PT;
        var rectTop = charBounds[1] + RANSOM_RECT_PADDING_PT;
        var rectWidth = (charBounds[2] + RANSOM_RECT_PADDING_PT) - rectLeft;
        var rectHeight = rectTop - (charBounds[3] - RANSOM_RECT_PADDING_PT);
        if (rectWidth <= 0 || rectHeight <= 0) return null;
        var bgRect = bgGroup.pathItems.rectangle(rectTop, rectLeft, rectWidth, rectHeight);
        bgRect.stroked = false;
        bgRect.filled = true;
        bgRect.fillColor = createRandomGrayFill();
        expandRectCornersRandomly(bgRect, RANSOM_RECT_JITTER_PT);
        return bgRect;
    }

    /**
     * アウトライン化した結果から1文字ぶんのまとまりを集める
     * @param {Object} outlinedItem - createOutline() の戻り値
     * @param {Object[]} charItems - 集めた結果を入れる配列
     * @returns {void}
     */
    function collectOutlinedCharItems(outlinedItem, charItems) {
        if (!outlinedItem) return;

        /* 末端のパスまで降りて拾う / Walk down to the leaf paths */
        function pushLeafItems(parentItem) {
            if (!parentItem || !parentItem.pageItems) return;
            for (var k = 0; k < parentItem.pageItems.length; k++) {
                var childItem = parentItem.pageItems[k];
                if (!childItem) continue;
                if (childItem.typename === "GroupItem") pushLeafItems(childItem);
                else if (childItem.typename === "PathItem" || childItem.typename === "CompoundPathItem") charItems.push(childItem);
            }
        }

        if (outlinedItem.typename !== "GroupItem") {
            charItems.push(outlinedItem);
            return;
        }

        /* 行グループ → 文字グループの順に入れ子になっている / Line groups hold the character groups */
        var pushedCharGroup = false;
        for (var i = 0; i < outlinedItem.groupItems.length; i++) {
            var lineGroup = outlinedItem.groupItems[i];
            if (!lineGroup || lineGroup.typename !== "GroupItem") continue;
            if (lineGroup.groupItems.length > 0) {
                for (var j = 0; j < lineGroup.groupItems.length; j++) {
                    charItems.push(lineGroup.groupItems[j]);
                    pushedCharGroup = true;
                }
            } else {
                charItems.push(lineGroup);
                pushedCharGroup = true;
            }
        }
        if (pushedCharGroup) return;

        pushLeafItems(outlinedItem);
        if (charItems.length === 0) charItems.push(outlinedItem);
    }

    /**
     * テキストを複製してアウトライン化し、1文字ごとの背景長方形を作る。
     * 背景はテキストごとのグループに入れ、そのテキストの前の背景だけを置き換える
     * @param {TextFrame[]} textFrames - 対象のテキストフレーム
     * @returns {void}
     */
    function createRansomBgRects(textFrames) {
        if (!textFrames || textFrames.length === 0) return;
        var bgLayer = ensureRansomBgLayer();
        var bgIdBase = String((new Date()).getTime());

        for (var i = 0; i < textFrames.length; i++) {
            var textFrame = textFrames[i];
            if (!textFrame || textFrame.typename !== "TextFrame") continue;

            /* ロックや非表示のレイヤー上では複製・アウトライン化に失敗することがある
               Duplicating or outlining can fail on locked or hidden layers */
            var duplicatedFrame = null;
            var outlinedGroup = null;
            try {
                duplicatedFrame = textFrame.duplicate();
                duplicatedFrame.move(textFrame, ElementPlacement.PLACEAFTER);
            } catch (e) { }
            if (!duplicatedFrame) continue;
            try {
                outlinedGroup = duplicatedFrame.createOutline();
            } catch (e) { }
            if (!outlinedGroup) {
                /* createOutline() は成功すると複製を消費する。失敗して残った複製だけ片付ける
                   createOutline() consumes the duplicate on success; remove the one left behind by a failure */
                try { duplicatedFrame.remove(); } catch (e) { }
                continue;
            }

            /* このテキストの前の背景だけを作り直す / Replace only this text's previous background */
            removeRansomBgGroup(bgLayer, getRansomBgId(textFrame));
            var bgId = bgIdBase + "_" + i;
            var bgGroup = bgLayer.groupItems.add();
            bgGroup.name = RANSOM_BG_GROUP_NAME + bgId;

            var charItems = [];
            collectOutlinedCharItems(outlinedGroup, charItems);
            for (var j = 0; j < charItems.length; j++) {
                /* スペースなど中身の無い文字グループは geometricBounds を取れない
                   An empty character group, such as a space, has no geometricBounds */
                try {
                    addRansomRect(bgGroup, charItems[j].geometricBounds);
                } catch (e) { }
            }
            outlinedGroup.remove();
            setRansomBgId(textFrame, bgId);
        }

        bgLayer.zOrder(ZOrderMethod.SENDTOBACK);
    }

    /**
     * 指定したテキストの背景の長方形を消す（無ければ何もしない）
     * @param {TextFrame[]} textFrames - 対象のテキストフレーム
     * @returns {void}
     */
    function clearRansomBgRects(textFrames) {
        var bgLayer = findRansomBgLayer();
        if (!bgLayer) return;
        for (var i = 0; i < textFrames.length; i++) {
            removeRansomBgGroup(bgLayer, getRansomBgId(textFrames[i]));
        }
    }

    // -----------------------------------------
    // フォント / Fonts
    // -----------------------------------------

    var allFonts = app.textFonts;

    /**
     * ひらがな・カタカナ・漢字を含むか判定する
     * @param {string} sourceText - 判定する文字列
     * @returns {boolean} 含むとき true
     */
    function hasJapaneseCharacters(sourceText) {
        if (!sourceText) return false;
        return /[぀-ゟ゠-ヿ一-鿿]/.test(String(sourceText));
    }

    /* 名前に含まれていたら和文として扱わない語 / Markers that rule a font out */
    var NON_JAPANESE_FONT_MARKERS = [
        "Apple LiGothic",
        "RyoGothicStd",
        "-KO", "-KL", "LogoArl",
        "YoOne", "Yoon", "Thai", "體",
        "FOTC-", "FOTK-", "FTTK-",                    /* フォントワークスの中国語版・韓国語版 / Fontworks Chinese and Korean */
        "FWArabic", "FWHebrew", "FWHindi", "FWThai",  /* フォントワークスの和文以外の書体 / Fontworks non-Japanese scripts */
        "BM ", "배달의민족",                          /* 韓国語（BM Dohyeon・배달의민족 도현 など）/ Korean, such as BM Dohyeon */
        "FONTWORKS_emoji",                            /* 絵文字（"emoji" だと HGひげ文字に当たる）/ Emoji ("emoji" alone would hit HG Higemoji) */
        "简", "簡", "繁", "儷", "苹", "蘋",           /* 中国語の名前（苹方-简・兰亭黑-繁・儷黑 など）/ Chinese names such as PingFang and LiHei */
        "Hiragino Sans GB",                           /* ヒラギノの簡体字中国語版（"Hiragino" で和文に判定されるため）/ Simplified Chinese Hiragino */
        "靜", "Tsukimi",                              /* 靜呉竹・Tsukimi / Shizuka Gothic and Tsukimi */
        "HG"                                          /* HGで始まるフォント（HGゴシックE など。名前の途中に HG を含むフォントは無い）/ Fonts starting with HG */
    ];

    /* 漢字を持たないかなフォント（PostScript 名の頭）。［かなフォントを除く］で選ばないようにする
       「かな」「Kana」など名前の語では決めない（游明朝体+36ポかな・FOT-DNP 秀英四号かな・A-SK 大蘭明朝かな・FOT-鼎隷書 は漢字を持つ）
       Kana-only fonts without kanji (PostScript name prefixes), skipped by "Exclude kana fonts". Words like Kana in a name are not enough */
    var KANA_ONLY_FONT_MARKERS = [
        "MLChocolate", "MLTokatsukiKn",                               /* MLチョコレート・MLトカツキ かな */
        /* タイプバンクの味岡伸太郎かなシリーズ（TB小町G Std・TB良寛RG Std・小町-GM など）/ TypeBank Ajioka kana series */
        "TBKomachi", "TBRyokan", "TBYukinari", "TBKodoken", "TBTsukiji",
        "TB Komachi", "TB Ryokan", "TB Yukinari", "TB Kodoken", "TB Tsukiji",
        "TB小町", "TB良寛", "TB行成", "TB弘道軒", "TB築地",
        "小町-", "良寛-", "行成-", "弘道軒-", "築地-",
        "SDUdai", "SDTenga", "SDSeimu",                               /* ＳＤウダイ・ＳＤテンガ・ＳＤセイム */
        "SeiminKana", "SeigoKana", "SeimeiKana", "SeiryuKana",        /* 勢蓮明朝仮名・勢蓮呉竹仮名・清明かな（角_清明かな）・清流かな */
        "HommaruKana", "HappiKana", "Hongyo2Kana", "YoinKana",        /* ほんまるかな・はっぴ かな・奔行2かな・余韻かな */
        "MatsubaKana", "ShizukaMinchoKana", "Kana-Takacourse"         /* 松葉かな・靜明朝大かな／小かな・仮名タカコース */
    ];

    /* 和文フォントとみなす語（和文ファミリー名とベンダー名）/ Keywords that mark a font as Japanese */
    var JAPANESE_FONT_KEYWORDS = [
        "ゴシック", "明朝", "丸ゴ", "教科書", "楷書",
        "Mincho", "Maru",
        "Hiragino", "ヒラギノ",
        "Yu Gothic", "Yu Mincho", "游ゴシック", "游明朝",
        "Meiryo", "メイリオ",
        "MS Gothic", "MS Mincho", "MS ゴシック", "MS 明朝",
        "Kozuka", "小塚",
        "Morisawa", "モリサワ",
        "Ryumin", "Shin Go", "新ゴ",
        "Heisei", "平成",
        "Klee", "クレー",
        "Tsukushi", "筑紫",
        "A-OTF", "AP-OTF ", "-OTF",
        "FOT", "Pr6N", "Pr6",
        "Noto Sans JP", "Noto Serif JP",
        "Source Han", "源ノ角", "源ノ明",
        "Min2"
    ];

    /**
     * フォントの名前（name・family・fullName・postScriptName）を取る
     * @param {TextFont} candidateFont - 対象のフォント
     * @returns {string[]|null} 名前の配列（取れないときは null）
     */
    function getFontNames(candidateFont) {
        if (!candidateFont) return null;
        /* 環境にないフォントは名前を取れないことがある / A font missing from the system may not expose its names */
        try {
            return [String(candidateFont.name || ""), String(candidateFont.family || ""), String(candidateFont.fullName || ""), String(candidateFont.postScriptName || "")];
        } catch (e) {
            return null;
        }
    }

    /**
     * 名前のどれかが目印のどれかを含むか判定する
     * @param {string[]} fontNames - getFontNames() の戻り値
     * @param {string[]} markers - 目印の配列
     * @returns {boolean} 含むとき true
     */
    function fontNamesContain(fontNames, markers) {
        for (var i = 0; i < markers.length; i++) {
            for (var j = 0; j < fontNames.length; j++) {
                if (fontNames[j].indexOf(markers[i]) !== -1) return true;
            }
        }
        return false;
    }

    /**
     * 漢字を持たないかなフォントかどうかを名前から判定する
     * @param {TextFont} candidateFont - 判定するフォント
     * @returns {boolean} かなフォントとみなせるとき true
     */
    function isKanaOnlyFont(candidateFont) {
        var fontNames = getFontNames(candidateFont);
        return fontNames ? fontNamesContain(fontNames, KANA_ONLY_FONT_MARKERS) : false;
    }

    /**
     * 和文フォントかどうかを名前から判定する
     * @param {TextFont} candidateFont - 判定するフォント
     * @returns {boolean} 和文とみなせるとき true
     */
    function isJapaneseFont(candidateFont) {
        var fontNames = getFontNames(candidateFont);
        if (!fontNames || fontNamesContain(fontNames, NON_JAPANESE_FONT_MARKERS)) return false;

        /* 名前そのものが和文表記ならそれで判定できる / A Japanese name settles it */
        for (var j = 0; j < 3; j++) {
            if (hasJapaneseCharacters(fontNames[j])) return true;
        }
        return fontNamesContain(fontNames, JAPANESE_FONT_KEYWORDS);
    }

    /* フォントの一覧は作るのが重いので、条件ごとに使い回す / Building a list is heavy, so keep one per condition */
    var fontPoolCache = {};

    /**
     * 入れ替え先のフォント一覧を返す
     * @param {boolean} japaneseOnly - 和文フォントに限るなら true
     * @param {boolean} excludeKana - かなフォントを除くなら true
     * @returns {TextFont[]|TextFonts} フォントの一覧（どちらも false なら app.textFonts そのもの）
     */
    function getFontPool(japaneseOnly, excludeKana) {
        if (!japaneseOnly && !excludeKana) return allFonts;
        var cacheKey = (japaneseOnly ? "japanese" : "all") + (excludeKana ? "-noKana" : "");
        if (fontPoolCache[cacheKey]) return fontPoolCache[cacheKey];
        var fontPool = [];
        for (var i = 0; i < allFonts.length; i++) {
            if (japaneseOnly && !isJapaneseFont(allFonts[i])) continue;
            if (excludeKana && isKanaOnlyFont(allFonts[i])) continue;
            fontPool.push(allFonts[i]);
        }
        fontPoolCache[cacheKey] = fontPool;
        return fontPool;
    }

    // -----------------------------------------
    // 選択テキスト / Selected text
    // -----------------------------------------

    /**
     * 選択オブジェクトから TextRange を集める
     * @param {Object[]|TextRange} selectionItems - 選択オブジェクトの配列（文字ツールで文字を選択中は TextRange そのもの）
     * @returns {TextRange[]} TextRange の配列
     */
    function collectTextRanges(selectionItems) {
        /* 文字の選択中は TextRange が返り、length は文字数で [0] が無い / A character selection is a TextRange whose length counts characters */
        if (selectionItems.typename === "TextRange") return (selectionItems.length > 0) ? [selectionItems] : [];
        var collectedRanges = [];
        for (var i = 0; i < selectionItems.length; i++) {
            var selectedItem = selectionItems[i];
            if (!selectedItem) continue;
            if (selectedItem.typename === "TextRange") collectedRanges.push(selectedItem);
            else if (selectedItem.typename === "TextFrame") collectedRanges.push(selectedItem.textRange);
        }
        return collectedRanges;
    }

    /**
     * ひらがな・カタカナ・漢字を含む TextRange があるか判定する
     * @param {TextRange[]} targetRanges - 判定する TextRange
     * @returns {boolean} 含むとき true
     */
    function containsJapaneseText(targetRanges) {
        for (var i = 0; i < targetRanges.length; i++) {
            if (hasJapaneseCharacters(targetRanges[i].contents)) return true;
        }
        return false;
    }

    /**
     * 手動カーニング値を読む（読めない環境では0）
     * @param {Object} character - 対象の文字
     * @returns {number} カーニング値（1/1000em）
     */
    function getCharacterKerning(character) {
        /* 自動カーニング中の文字では Error 9551 になる / Reading kerning throws 9551 while auto-kerning is on */
        try {
            var kerningValue = character.kerning;
            return (typeof kerningValue === "number") ? kerningValue : 0;
        } catch (e) {
            return 0;
        }
    }

    /**
     * カーニングの方式（自動・オプティカル・なし）を読む
     * @param {Object} character - 対象の文字
     * @returns {AutoKernType|null} 方式（読めなければ null）
     */
    function getCharacterKerningMethod(character) {
        try {
            return character.characterAttributes.kerningMethod;
        } catch (e) {
            return null;
        }
    }

    var textRanges = collectTextRanges(doc.selection);
    var selectedTextFrames = getSelectionTextFrames(doc.selection);
    if (textRanges.length === 0) { alert(getLabel("alert.selectTextRange")); return; }

    // -----------------------------------------
    // 文字属性のスナップショット / Character snapshots
    // -----------------------------------------

    /* 元の文字属性の控え / The attributes each character started with */
    var charSnapshots = [];

    /**
     * 選択中の全文字の属性を控える
     * @returns {void}
     */
    function takeCharSnapshots() {
        charSnapshots = [];
        for (var i = 0; i < textRanges.length; i++) {
            var textRange = textRanges[i];
            for (var j = 0; j < textRange.length; j++) {
                var character = textRange.characters[j];
                var charAttributes = character.characterAttributes;
                charSnapshots.push({
                    character: character,
                    baselineShift: charAttributes.baselineShift,
                    horizontalScale: charAttributes.horizontalScale,
                    verticalScale: charAttributes.verticalScale,
                    rotation: charAttributes.rotation,
                    kerning: getCharacterKerning(character),
                    kerningMethod: getCharacterKerningMethod(character),
                    tracking: (typeof charAttributes.tracking === "number") ? charAttributes.tracking : 0,
                    textFont: charAttributes.textFont
                });
            }
        }
    }

    /**
     * 文字属性の控えを複製する（リセットで書き換わらない控えを別に持つため）
     * @param {Object[]} snapshots - 文字属性の控え
     * @returns {Object[]} 複製した控え
     */
    function copyCharSnapshots(snapshots) {
        var copiedSnapshots = [];
        for (var i = 0; i < snapshots.length; i++) {
            var copiedSnapshot = {};
            for (var key in snapshots[i]) {
                if (snapshots[i].hasOwnProperty(key)) copiedSnapshot[key] = snapshots[i][key];
            }
            copiedSnapshots.push(copiedSnapshot);
        }
        return copiedSnapshots;
    }

    /**
     * 控えた文字属性に戻す
     * @param {Object[]} snapshots - 戻す控え（charSnapshots か originalCharSnapshots）
     * @returns {void}
     */
    function restoreCharSnapshots(snapshots) {
        for (var i = 0; i < snapshots.length; i++) {
            var snapshot = snapshots[i];
            var charAttributes = snapshot.character.characterAttributes;
            charAttributes.baselineShift = snapshot.baselineShift;
            charAttributes.horizontalScale = snapshot.horizontalScale;
            charAttributes.verticalScale = snapshot.verticalScale;
            charAttributes.rotation = snapshot.rotation;
            /* カーニング・トラッキング・フォントは書き込めない環境がある / These three are not writable everywhere */
            try {
                /* 自動・オプティカルだった文字は方式だけ戻す（手動の値は持たない）/ Auto or optical kerning only needs the method back */
                if (snapshot.kerningMethod !== null && snapshot.kerningMethod !== AutoKernType.NOAUTOKERN) {
                    charAttributes.kerningMethod = snapshot.kerningMethod;
                } else {
                    charAttributes.kerningMethod = AutoKernType.NOAUTOKERN;
                    snapshot.character.kerning = snapshot.kerning;
                }
            } catch (e) { }
            try {
                charAttributes.tracking = snapshot.tracking;
            } catch (e) { }
            try {
                if (snapshot.textFont) charAttributes.textFont = snapshot.textFont;
            } catch (e) { }
        }
    }

    // -----------------------------------------
    // 文字回転によるトラッキング補正 / Tracking compensation for rotation
    // -----------------------------------------

    /**
     * 1文字の回転量から、前後に足すトラッキング量を求める
     * @param {number} rotationDeg - 回転角（度）
     * @param {string} charContent - その文字の内容
     * @returns {{previousGap: number, currentGap: number}} 前の文字と自身に足す量（1/1000em）
     */
    function calcRotationTrackingPair(rotationDeg, charContent) {
        var sine = Math.sin(rotationDeg * (Math.PI / 180));
        var factorAfter = (rotationDeg > 0) ? ROTATION_GAP_FACTOR_AFTER_POSITIVE : ROTATION_GAP_FACTOR_AFTER_NEGATIVE;
        var currentGap = Math.abs(sine) * factorAfter * -1;
        var previousGap = sine * ROTATION_GAP_FACTOR_BEFORE * -1;

        /* 大文字は字形が大きいぶん前後の効き方が変わる / Uppercase letters need a different balance */
        if (charContent && charContent === charContent.toUpperCase() && charContent !== charContent.toLowerCase()) {
            previousGap = previousGap * ROTATION_GAP_UPPERCASE_BEFORE;
            currentGap = currentGap * ROTATION_GAP_UPPERCASE_AFTER;
        }
        return { previousGap: previousGap, currentGap: currentGap };
    }

    /**
     * 文字の回転角を読む
     * @param {Object} character - 対象の文字
     * @returns {number} 回転角（度）
     */
    function getCharacterRotation(character) {
        /* バージョンによって rotation を持たないことがある / Some builds do not expose rotation */
        try {
            if (typeof character.rotation === "number") return character.rotation;
            if (character.characterAttributes && typeof character.characterAttributes.rotation === "number") {
                return character.characterAttributes.rotation;
            }
        } catch (e) { }
        return 0;
    }

    /**
     * 1つの TextRange にトラッキング補正をかける
     * @param {TextRange} textRange - 対象の TextRange
     * @returns {void}
     */
    function applyRotationTrackingToRange(textRange) {
        var characters = textRange.characters;
        var charCount = characters.length;
        if (charCount <= 1) return;

        var trackingDeltas = [];
        var i;
        for (i = 0; i < charCount; i++) trackingDeltas[i] = 0;

        /* 1周目：回転している文字が前後に必要とする量を足し合わせる / Pass 1: accumulate the required gaps */
        for (i = 0; i < charCount; i++) {
            var rotationDeg = getCharacterRotation(characters[i]);
            if (Math.abs(rotationDeg) <= 1.0) continue;
            var gapPair = calcRotationTrackingPair(rotationDeg, characters[i].contents);
            trackingDeltas[i] += gapPair.currentGap;
            if (i > 0) trackingDeltas[i - 1] += gapPair.previousGap;
        }

        /* 2周目：まとめて書き込む / Pass 2: write the values */
        for (i = 0; i < charCount; i++) {
            if (Math.abs(trackingDeltas[i]) <= 0.5) continue;
            var charContent = characters[i].contents;
            if (charContent === "\r" || charContent === "\n") continue;
            /* 元のトラッキング（直前に控えの値へ戻してある）に足す。書き込めない環境がある
               Add to the original tracking, which was just restored from the snapshot; not writable everywhere */
            try {
                var trackingAttributes = characters[i].characterAttributes;
                var baseTracking = (typeof trackingAttributes.tracking === "number") ? trackingAttributes.tracking : 0;
                trackingAttributes.tracking = baseTracking + trackingDeltas[i];
            } catch (e) { }
        }
    }

    /**
     * 選択中のすべての TextRange にトラッキング補正をかける
     * @param {TextRange[]} targetRanges - 対象の TextRange
     * @returns {void}
     */
    function applyRotationTrackingToRanges(targetRanges) {
        for (var i = 0; i < targetRanges.length; i++) {
            applyRotationTrackingToRange(targetRanges[i]);
        }
    }

    // -----------------------------------------
    // ランダム適用 / Randomization
    // -----------------------------------------

    /* 水平・垂直比率として Illustrator が受け付ける範囲（%）/ Horizontal and vertical scale range Illustrator accepts (%) */
    var CHAR_SCALE_MIN_PERCENT = 1;
    var CHAR_SCALE_MAX_PERCENT = 10000;

    /**
     * seedから同じ並びを再現できる乱数生成器を作る
     * @param {number} randomSeed - 乱数の種
     * @returns {Function} 0以上1未満の乱数を返す関数
     */
    function createSeededRandom(randomSeed) {
        var rngState = randomSeed >>> 0;
        return function () {
            rngState = (1664525 * rngState + 1013904223) >>> 0;
            return rngState / 4294967296;
        };
    }

    /**
     * -1〜1の乱数を返す
     * @param {Function} nextRandom - 乱数生成器
     * @returns {number} -1以上1未満の値
     */
    function randomSigned(nextRandom) {
        return nextRandom() * 2.0 - 1.0;
    }

    /* 環境にないフォントを引いたときに引き直す回数 / How many times to redraw when a missing font comes up */
    var FONT_PICK_ATTEMPTS = 5;

    /**
     * 環境にないフォントの仮エントリかどうかを判定する。
     * app.textFonts には環境にないフォントも並び、その仮エントリは style が空で family が name と同じになる
     * @param {TextFont} candidateFont - 判定するフォント
     * @returns {boolean} 環境にないフォントなら true
     */
    function isMissingFontEntry(candidateFont) {
        try {
            return candidateFont.style === "" && candidateFont.family === candidateFont.name;
        } catch (e) {
            return true;
        }
    }

    /**
     * フォント一覧から環境にあるフォントを1つ選ぶ（環境にないものを引いたら引き直す）
     * @param {TextFont[]} fontPool - フォントの配列（app.textFonts も可）
     * @param {Function} nextRandom - 乱数生成器
     * @returns {TextFont|null} 選んだフォント（引き直しても見つからなければ null）
     */
    function pickUsableFont(fontPool, nextRandom) {
        for (var attempt = 0; attempt < FONT_PICK_ATTEMPTS; attempt++) {
            var candidateFont = fontPool[Math.floor(nextRandom() * fontPool.length)];
            if (candidateFont && !isMissingFontEntry(candidateFont)) return candidateFont;
        }
        return null;
    }

    /**
     * 入れ替え先のフォント一覧を決める
     * @param {Object} touchOptions - 適用オプション
     * @returns {TextFont[]|null} フォントの配列（入れ替えないときは null）
     */
    function resolveFontPool(touchOptions) {
        if (!touchOptions.randomFont) return null;
        var fontPool = touchOptions.fontPool;
        return (fontPool && fontPool.length > 0) ? fontPool : null;
    }

    /**
     * 選択中の各文字にランダムな文字タッチを適用する
     * @param {{baselinePt: number, scalePercent: number, rotationDeg: number, kerningEm: number}} touchAmounts - 各項目の最大量
     * @param {number} randomSeed - 乱数の種
     * @param {Object} touchOptions - フォント入れ替えや「犯行声明文」風などのオプション
     * @returns {void}
     */
    function applyRandomTouch(touchAmounts, randomSeed, touchOptions) {
        var nextRandom = createSeededRandom(randomSeed);
        var fontPool = resolveFontPool(touchOptions);

        /* 「犯行声明文」風のトラッキングは元の値に固定値を足す（回転の補正の代わりになる）
           Ransom-note tracking adds a fixed amount to the original value, replacing the rotation compensation */
        var ransomTrackEnabled = (touchOptions.ransomTrack !== false);
        var useFixedTracking = (touchOptions.ransom && ransomTrackEnabled) || touchOptions.previewRansomTracking;
        var fixedTracking = (typeof touchOptions.ransomTrackValue === "number") ? touchOptions.ransomTrackValue : RANSOM_TRACKING_DEFAULT;

        for (var i = 0; i < charSnapshots.length; i++) {
            var snapshot = charSnapshots[i];
            var charAttributes = snapshot.character.characterAttributes;
            var charContent = snapshot.character.contents;

            if (fontPool && !(charContent === "\r" || charContent === "\n" || charContent === " ")) {
                var pickedFont = pickUsableFont(fontPool, nextRandom);
                /* 書き込めないフォントがある / Some fonts cannot be applied */
                try {
                    if (pickedFont) charAttributes.textFont = pickedFont;
                } catch (e) { }
            }

            charAttributes.baselineShift = randomSigned(nextRandom) * touchAmounts.baselinePt;
            charAttributes.rotation = snapshot.rotation + (randomSigned(nextRandom) * touchAmounts.rotationDeg);

            /* 量が100%以上だと倍率が0以下になるので、Illustrator が受け付ける範囲に収める
               An amount of 100% or more can drive the factor to zero or below, so clamp to the range Illustrator accepts */
            var scaleFactor = 1.0 + (randomSigned(nextRandom) * (touchAmounts.scalePercent / 100.0));
            charAttributes.horizontalScale = clampToRange(snapshot.horizontalScale * scaleFactor, CHAR_SCALE_MIN_PERCENT, CHAR_SCALE_MAX_PERCENT);
            charAttributes.verticalScale = clampToRange(snapshot.verticalScale * scaleFactor, CHAR_SCALE_MIN_PERCENT, CHAR_SCALE_MAX_PERCENT);

            /* カーニングとトラッキングは書き込めない環境がある / Kerning and tracking are not writable everywhere */
            try {
                charAttributes.kerningMethod = AutoKernType.NOAUTOKERN;
                snapshot.character.kerning = snapshot.kerning + (randomSigned(nextRandom) * touchAmounts.kerningEm);
            } catch (e) { }
            try {
                charAttributes.tracking = useFixedTracking ? snapshot.tracking + fixedTracking : snapshot.tracking;
            } catch (e) { }
        }

        /* 回転で広がった見た目の幅を字間で打ち消す / Offset the width the rotation added */
        if (Math.abs(touchAmounts.rotationDeg) > 0.0001 && touchOptions.rotationTracking !== false && !useFixedTracking) {
            applyRotationTrackingToRanges(textRanges);
        }

        if (!touchOptions.skipRedraw) app.redraw();
    }

    /**
     * 文字列を数値に変換する
     * @param {string} inputText - 入力文字列
     * @returns {number|null} 数値（数値にならないときは null）
     */
    function parseNumber(inputText) {
        var parsedValue = parseFloat(inputText);
        return isNaN(parsedValue) ? null : parsedValue;
    }

    takeCharSnapshots();
    /* リセットは charSnapshots を初期値に書き換えるので、キャンセル用に起動時の控えを別に持つ
       Reset rewrites charSnapshots, so keep the startup state separately for Cancel */
    var originalCharSnapshots = copyCharSnapshots(charSnapshots);
    var randomSeed = (new Date()).getTime() & 0xffffffff;

    // -----------------------------------------
    // プレビュー管理 / Preview state
    // -----------------------------------------

    /* プレビューは取り消し（アンドゥ）ではなく上書きで反映する。キャンセル時だけ控えに戻す
       The preview overwrites the attributes instead of using undo; Cancel restores the snapshots */
    var previewApplied = false;
    /* OKで閉じたときは onClose の後始末をしない / A close via OK must not roll the result back */
    var closedByOK = false;
    /* リセット直後にOKされたら、もう一度ランダム化しない / OK right after Reset must not re-randomize */
    var didReset = false;
    /* ダイアログを開いてから一度でもリセットしたか（キャンセルで起動時の状態へ戻す）/ Whether Reset was used since the dialog opened */
    var resetUsed = false;

    /**
     * プレビューを適用し、キャンセル時に戻せるよう記録する
     * @param {Function} previewFn - 文字属性を書き換える処理
     * @returns {void}
     */
    function runPreview(previewFn) {
        /* 入力のたびに失敗をアラートしない / Do not alert on every keystroke */
        try { previewFn(); } catch (e) { }
        previewApplied = true;
    }

    /**
     * プレビューを取り消して元の文字属性に戻す
     * @returns {void}
     */
    function cancelPreview() {
        if (!previewApplied) return;
        /* 文字が消えるなどして控えが無効になっていることがある / the snapshots may have gone stale */
        try { restoreCharSnapshots(charSnapshots); } catch (e) { }
        previewApplied = false;
    }

    /**
     * プレビューとリセットをすべて取り消し、起動時の文字属性に戻す（キャンセル用）
     * @returns {void}
     */
    function restoreOriginalChars() {
        if (!previewApplied && !resetUsed) return;
        try { restoreCharSnapshots(originalCharSnapshots); } catch (e) { }
        previewApplied = false;
    }

    // -----------------------------------------
    // ダイアログ / Dialog
    // -----------------------------------------

    var touchDialog = new Window("dialog", getLabel("dialog.title"));
    setupWindow(touchDialog);

    /**
     * 縦並びのパネルを追加する
     * @param {Window|Group} parentContainer - 追加先
     * @param {string} titleKey - パネル見出しのキー（LABELS.panel）
     * @param {string} childAlignment - 子の横方向の揃え（"fill" / "left"）
     * @param {number} [spacing] - 要素間隔（省略時は PANEL_SPACING）
     * @returns {Panel} 追加したパネル
     */
    function addColumnPanel(parentContainer, titleKey, childAlignment, spacing) {
        var addedPanel = parentContainer.add("panel", undefined, getLabel("panel." + titleKey));
        setupPanel(addedPanel, spacing);
        addedPanel.alignChildren = [childAlignment, "top"];
        return addedPanel;
    }

    /**
     * チェックボックスかボタンを、LABELS のキーで tooltip 付きで追加する
     * @param {Panel|Group} parentContainer - 追加先
     * @param {string} controlType - "checkbox" / "button"
     * @param {string} labelKey - LABELS.checkbox（または LABELS.button）と LABELS.tooltip のキー
     * @returns {Checkbox|Button} 追加したコントロール
     */
    function addLabeledControl(parentContainer, controlType, labelKey) {
        var addedControl = parentContainer.add(controlType, undefined, getLabel(controlType + "." + labelKey));
        addedControl.helpTip = getLabel("tooltip." + labelKey);
        return addedControl;
    }

    /* 文字タッチ / Touch panel */
    var touchPanel = addColumnPanel(touchDialog, "touch", "fill");

    /* フォントと「犯行声明文」風を横に並べる / Font and ransom-note panels sit side by side */
    var fontRowGroup = touchDialog.add("group");
    fontRowGroup.orientation = "row";
    fontRowGroup.alignChildren = ["fill", "top"];
    fontRowGroup.spacing = COLUMN_SPACING;

    var fontPanel = addColumnPanel(fontRowGroup, "font", "left", 6);
    fontPanel.alignment = ["fill", "top"];

    var chkRandomFont = addLabeledControl(fontPanel, "checkbox", "randomFont");
    var chkJapaneseOnly = addLabeledControl(fontPanel, "checkbox", "japaneseOnly");
    var chkExcludeKana = addLabeledControl(fontPanel, "checkbox", "excludeKana");

    var ransomPanel = addColumnPanel(fontRowGroup, "ransom", "left", 6);
    ransomPanel.alignment = ["fill", "top"];

    var chkRansomEnabled = addLabeledControl(ransomPanel, "checkbox", "ransomEnabled");

    var ransomTrackingGroup = ransomPanel.add("group");
    ransomTrackingGroup.orientation = "row";
    ransomTrackingGroup.alignChildren = ["left", "center"];

    var chkRansomTracking = addLabeledControl(ransomTrackingGroup, "checkbox", "ransomTracking");
    /* ∧∨と入力欄は隙間0で突き合わせる。トラッキングはマイナスも受け付ける
       Butt the stepper against the field; tracking accepts negative values */
    var ransomStepperInputGroup = ransomTrackingGroup.add("group");
    ransomStepperInputGroup.orientation = "row";
    ransomStepperInputGroup.alignChildren = ["left", "center"];
    ransomStepperInputGroup.spacing = 0;
    ransomStepperInputGroup.margins = 0;
    var edtRansomTracking;
    var ransomTrackingStepper = addStepper(ransomStepperInputGroup, function () { return edtRansomTracking; }, {
        onStep: function () { updatePreview(); }
    });
    edtRansomTracking = ransomStepperInputGroup.add("edittext", undefined, String(RANSOM_TRACKING_DEFAULT));
    edtRansomTracking.helpTip = getLabel("tooltip.ransomTrackingValue");
    edtRansomTracking.characters = RANSOM_FIELD_CHARS;
    bindSteppedArrowKeys(edtRansomTracking, ransomTrackingStepper);

    /**
     * トラッキング値の入力欄と∧∨の有効／無効をまとめて切り替え、∧∨を描き直す
     * @param {boolean} isEnabled - 有効にするなら true
     * @returns {void}
     */
    function setRansomTrackingFieldEnabled(isEnabled) {
        edtRansomTracking.enabled = isEnabled;
        ransomTrackingStepper.enabled = isEnabled;
        redrawSteppersIn(ransomTrackingStepper);
    }

    chkRandomFont.value = false;
    chkJapaneseOnly.value = false;
    chkExcludeKana.value = true;
    chkRansomEnabled.value = false;
    /* トラッキング調整は既定でON。ただし「有効」がOFFの間は操作できない
       Tracking is on by default but stays dimmed until the style is enabled */
    chkRansomTracking.value = true;
    chkRansomTracking.enabled = false;
    setRansomTrackingFieldEnabled(false);

    /**
     * 「ランダム」がOFFのときは「和文フォントに限定」「かなフォントを除く」を無効にする
     * @returns {void}
     */
    function updateFontOptionState() {
        chkJapaneseOnly.enabled = chkRandomFont.value;
        chkExcludeKana.enabled = chkRandomFont.value;
        if (!chkRandomFont.value) chkJapaneseOnly.value = false;
    }
    updateFontOptionState();

    /**
     * 和文を含む選択では「和文フォントに限定」を自動でONにする（欧文フォントでは和文が出ないため）
     * @returns {void}
     */
    function autoEnableJapaneseOnly() {
        if (chkJapaneseOnly.enabled && containsJapaneseText(textRanges)) chkJapaneseOnly.value = true;
    }

    /* ベースラインの単位は環境設定の「東アジア言語のオプション」の単位（text/asianunits）に従う
       The baseline unit follows the East Asian type unit preference (text/asianunits) */
    var asianUnit = getUnitInfo("text/asianunits");
    var baselineUnitLabel = asianUnit.label;
    /* 1単位がこれ（pt）より大きい単位では、ベースラインを小数で扱う / Units larger than this (pt) handle the baseline in decimals */
    var FINE_BASELINE_UNIT_MIN_PT = 2;

    /* 初期値は文字サイズの1/12、スライダーの上限は文字サイズ。整数に丸めると0になる単位（mm・in など）は小数第2位まで残す
       The default is 1/12 of the type size and the slider tops out at the type size; units that round to 0 (mm, in) keep two decimals */
    var firstCharSizePt = (charSnapshots.length > 0) ? charSnapshots[0].character.characterAttributes.size : 0;
    var defaultBaselineUnits = firstCharSizePt ? ptToUnit(firstCharSizePt / 12, asianUnit) : 0;
    var defaultBaselineValue = Math.round(defaultBaselineUnits) || Math.round(defaultBaselineUnits * 100) / 100;
    if (isNaN(defaultBaselineValue)) defaultBaselineValue = 0;
    var baselineSliderMax = firstCharSizePt
        ? Math.max(1, Math.round(ptToUnit(Math.max(1, Math.round(firstCharSizePt)), asianUnit)))
        : BASELINE_SLIDER_MAX_FALLBACK;

    /**
     * 「チェックボックス＋項目名＋数値欄＋単位＋スライダー」の行を作る
     * @param {Panel} parentPanel - 行を置くパネル
     * @param {string} labelKey - 項目名のキー（tooltipのキーにも使う）
     * @param {string} unitLabel - 単位の表示文字列
     * @param {number} defaultValue - 数値欄の初期値
     * @param {number} minValue - スライダーの下限
     * @param {number} maxValue - スライダーの上限
     * @param {boolean} [allowNegative] - ∧∨・↑↓キーでマイナス値まで下げてよいか
     * @returns {{toggle: Checkbox, label: StaticText, field: EditText, unit: StaticText, slider: Slider}} 作成したコントロール
     */
    function addTouchRow(parentPanel, labelKey, unitLabel, defaultValue, minValue, maxValue, allowNegative) {
        var rowGroup = parentPanel.add("group");

        var enableCheckbox = rowGroup.add("checkbox", undefined, "");
        enableCheckbox.helpTip = getLabel("tooltip." + labelKey + "Enabled");
        enableCheckbox.value = true;
        enableCheckbox.preferredSize.width = TOGGLE_WIDTH;

        var rowLabel = rowGroup.add("statictext", undefined, labelText("fieldLabel." + labelKey));

        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var stepperInputGroup = rowGroup.add("group");
        stepperInputGroup.orientation = "row";
        stepperInputGroup.alignChildren = ["left", "center"];
        stepperInputGroup.spacing = 0;
        stepperInputGroup.margins = 0;

        var valueField;
        var valueSlider;
        /* 値を変えたらスライダーを追従させ、プレビューを更新する / keep the slider in step and update the preview */
        var valueStepper = addStepper(stepperInputGroup, function () { return valueField; }, {
            min: allowNegative ? undefined : 0,
            onStep: function (numberInput) {
                syncSliderFromField(numberInput, valueSlider);
                updatePreview();
            }
        });
        valueField = stepperInputGroup.add("edittext", undefined, String(defaultValue));
        valueField.characters = VALUE_FIELD_CHARS;
        valueField.helpTip = getLabel("tooltip." + labelKey);
        bindSteppedArrowKeys(valueField, valueStepper);

        var unitText = rowGroup.add("statictext", undefined, unitLabel);

        valueSlider = rowGroup.add("slider", undefined, defaultValue, minValue, maxValue);
        valueSlider.preferredSize.width = SLIDER_WIDTH;
        valueSlider.helpTip = getLabel("tooltip." + labelKey);

        return { toggle: enableCheckbox, label: rowLabel, field: valueField, unit: unitText, slider: valueSlider };
    }

    var baselineRow = addTouchRow(touchPanel, "baseline", baselineUnitLabel, defaultBaselineValue, 0, baselineSliderMax);
    var scaleRow = addTouchRow(touchPanel, "scale", "%", DEFAULT_SCALE_PERCENT, 0, SCALE_SLIDER_MAX);
    var kerningRow = addTouchRow(touchPanel, "kerning", "em", DEFAULT_KERNING_EM, KERNING_SLIDER_MIN, KERNING_SLIDER_MAX, true);
    var rotationRow = addTouchRow(touchPanel, "rotation", "°", DEFAULT_ROTATION_DEG, 0, ROTATION_SLIDER_MAX);
    /* 1単位が大きい単位（mm・in など）のベースラインは、スライダーを0.1刻みにする / Coarse units (mm, in) get 0.1 steps on the baseline slider */
    baselineRow.slider.isFineSlider = unitToPt(1, asianUnit) > FINE_BASELINE_UNIT_MIN_PT;

    /**
     * 複数のラベルの幅を、いちばん広いものに揃える
     * @param {StaticText[]} labelControls - 幅を揃えるラベル
     * @returns {void}
     */
    function alignLabelWidths(labelControls) {
        var widestWidth = 0;
        var i;
        for (i = 0; i < labelControls.length; i++) {
            if (labelControls[i].preferredSize.width > widestWidth) widestWidth = labelControls[i].preferredSize.width;
        }
        for (i = 0; i < labelControls.length; i++) {
            labelControls[i].preferredSize.width = widestWidth;
            labelControls[i].justify = "left";
        }
    }
    alignLabelWidths([baselineRow.label, scaleRow.label, kerningRow.label, rotationRow.label]);
    alignLabelWidths([baselineRow.unit, scaleRow.unit, kerningRow.unit, rotationRow.unit]);

    /* 文字タッチパネル下部：左に一括ON／OFF、右にトラッキング補正
       Bottom of the touch panel: bulk toggles on the left, tracking compensation on the right */
    var touchButtonRow = touchPanel.add("group");
    touchButtonRow.orientation = "row";
    touchButtonRow.alignChildren = ["fill", "center"];
    touchButtonRow.alignment = "fill";
    touchButtonRow.margins = [0, TOUCH_BUTTON_ROW_TOP_MARGIN, 0, 0];

    var touchButtonLeftGroup = touchButtonRow.add("group");
    touchButtonLeftGroup.orientation = "row";
    touchButtonLeftGroup.alignChildren = ["left", "center"];

    var btnAllOn = addLabeledControl(touchButtonLeftGroup, "button", "allOn");
    btnAllOn.preferredSize = SMALL_BUTTON_SIZE;
    var btnAllOff = addLabeledControl(touchButtonLeftGroup, "button", "allOff");
    btnAllOff.preferredSize = SMALL_BUTTON_SIZE;

    var touchButtonSpacer = touchButtonRow.add("group");
    touchButtonSpacer.alignment = ["fill", "fill"];
    touchButtonSpacer.minimumSize.width = 0;

    var touchButtonRightGroup = touchButtonRow.add("group");
    touchButtonRightGroup.orientation = "row";
    touchButtonRightGroup.alignChildren = ["right", "center"];

    var chkRotationTracking = addLabeledControl(touchButtonRightGroup, "checkbox", "rotationTracking");
    chkRotationTracking.value = true;

    /* ズーム / Zoom row */
    var zoomGroup = touchDialog.add("group");
    zoomGroup.orientation = "row";
    zoomGroup.alignChildren = ["center", "center"];
    zoomGroup.margins = [0, 0, 0, 0];

    zoomGroup.add("statictext", undefined, labelText("fieldLabel.zoom"));
    var sldZoom = zoomGroup.add("slider", undefined, clampZoomPercent(originalZoomFactor * 100), ZOOM_MIN_PERCENT, ZOOM_MAX_PERCENT);
    sldZoom.helpTip = getLabel("tooltip.zoom");
    sldZoom.preferredSize.width = ZOOM_SLIDER_WIDTH;

    var chkLightMode = addLabeledControl(zoomGroup, "checkbox", "lightMode");
    chkLightMode.value = false;

    /* ボタンエリア / Button row */
    var buttonRow = addButtonRow(touchDialog);

    var btnRandomize = addLabeledControl(buttonRow.leftGroup, "button", "randomize");
    var btnReset = addLabeledControl(buttonRow.leftGroup, "button", "reset");

    var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
    var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });

    // -----------------------------------------
    // 入力値の同期 / Value syncing
    // -----------------------------------------

    /**
     * 値を範囲内に収める
     * @param {number} inputValue - 対象の値
     * @param {number} minValue - 下限
     * @param {number} maxValue - 上限
     * @returns {number} 範囲内に収めた値
     */
    function clampToRange(inputValue, minValue, maxValue) {
        if (inputValue < minValue) return minValue;
        if (inputValue > maxValue) return maxValue;
        return inputValue;
    }

    /**
     * 数値欄の値をスライダーに反映する
     * @param {EditText} valueField - 数値欄
     * @param {Slider} valueSlider - スライダー
     * @returns {void}
     */
    function syncSliderFromField(valueField, valueSlider) {
        var fieldValue = parseNumber(valueField.text);
        if (fieldValue === null) return;
        valueSlider.value = clampToRange(fieldValue, valueSlider.minvalue, valueSlider.maxvalue);
    }

    /**
     * スライダーの値を数値欄に反映する（isFineSlider を立てたスライダーは小数第1位、それ以外は整数）
     * @param {Slider} valueSlider - スライダー
     * @param {EditText} valueField - 数値欄
     * @returns {void}
     */
    function syncFieldFromSlider(valueSlider, valueField) {
        valueField.text = String(valueSlider.isFineSlider ? Math.round(valueSlider.value * 10) / 10 : Math.round(valueSlider.value));
    }

    // -----------------------------------------
    // プレビューの実行 / Running the preview
    // -----------------------------------------

    /* Illustrator には app.scheduleTask もタイマーも無いので、プレビューは操作のたびにその場で更新する
       Illustrator has no app.scheduleTask or timer, so the preview updates immediately on each change */

    /**
     * 文字タッチ4項目の入力値を読む
     * @returns {{baselinePt: number|null, scalePercent: number|null, rotationDeg: number|null, kerningEm: number|null}} 各項目の最大量（空欄は null）
     */
    function readTouchAmounts() {
        var baselineValue = baselineRow.toggle.value ? parseNumber(baselineRow.field.text) : 0;
        return {
            baselinePt: (baselineValue === null) ? null : unitToPt(baselineValue, asianUnit),
            scalePercent: scaleRow.toggle.value ? parseNumber(scaleRow.field.text) : 0,
            rotationDeg: rotationRow.toggle.value ? parseNumber(rotationRow.field.text) : 0,
            kerningEm: kerningRow.toggle.value ? parseNumber(kerningRow.field.text) : 0
        };
    }

    /**
     * 空欄の項目があるか判定する
     * @param {Object} touchAmounts - readTouchAmounts() の戻り値
     * @returns {boolean} 空欄があるとき true
     */
    function hasEmptyAmount(touchAmounts) {
        return touchAmounts.baselinePt === null || touchAmounts.scalePercent === null ||
            touchAmounts.rotationDeg === null || touchAmounts.kerningEm === null;
    }

    /**
     * 適用オプションを組み立てる
     * @param {boolean} forPreview - プレビュー用かどうか
     * @returns {Object} applyRandomTouch() に渡すオプション
     */
    function buildTouchOptions(forPreview) {
        var ransomTrackingOn = chkRansomEnabled.value && chkRansomTracking.value;
        return {
            randomFont: chkRandomFont.value,
            japaneseOnly: chkJapaneseOnly.value,
            excludeKana: chkExcludeKana.value,
            /* 背景の生成はプレビューしない（OK時のみ）/ The backgrounds are created on OK only */
            ransom: forPreview ? false : chkRansomEnabled.value,
            ransomTrack: chkRansomTracking.value,
            /* プレビューではトラッキングの固定値だけ反映する / The preview only reflects the fixed tracking */
            previewRansomTracking: forPreview && ransomTrackingOn,
            ransomTrackValue: null,
            rotationTracking: chkRotationTracking.value,
            fontPool: null,
            skipRedraw: forPreview
        };
    }

    /**
     * フォントを入れ替えるとき、入れ替え先の一覧をオプションに入れる
     * @param {Object} touchOptions - 適用オプション
     * @returns {boolean} 続行できるとき true（入れ替え先が無いときは false）
     */
    function fillFontPool(touchOptions) {
        if (!touchOptions.randomFont) return true;
        touchOptions.fontPool = getFontPool(touchOptions.japaneseOnly, touchOptions.excludeKana);
        if (touchOptions.fontPool.length > 0) return true;
        alert(getLabel("alert.noJapaneseFonts"));
        return false;
    }

    /**
     * 現在の設定でプレビューを更新する
     * @returns {void}
     */
    function updatePreview() {
        didReset = false;

        var touchAmounts = readTouchAmounts();
        if (hasEmptyAmount(touchAmounts)) return;

        var touchOptions = buildTouchOptions(true);
        if (!fillFontPool(touchOptions)) return;
        if (touchOptions.previewRansomTracking) {
            var trackingValue = parseNumber(edtRansomTracking.text);
            touchOptions.ransomTrackValue = (trackingValue === null) ? RANSOM_TRACKING_DEFAULT : trackingValue;
        }

        runPreview(function () {
            applyRandomTouch(touchAmounts, randomSeed, touchOptions);
        });
        app.redraw();
    }

    // -----------------------------------------
    // イベント / Events
    // -----------------------------------------

    var touchRows = [baselineRow, scaleRow, kerningRow, rotationRow];

    /**
     * 文字タッチ4項目がすべてOFFか判定する
     * @returns {boolean} すべてOFFのとき true
     */
    function isTouchAllOff() {
        for (var i = 0; i < touchRows.length; i++) {
            if (touchRows[i].toggle.value) return false;
        }
        return true;
    }

    /**
     * 変化を生まない設定のときは「ランダム」ボタンを無効にする
     * @returns {void}
     */
    function updateRandomizeEnabled() {
        btnRandomize.enabled = !(isTouchAllOff() && !chkRandomFont.value);
    }

    /**
     * 文字タッチ4項目をまとめて切り替える
     * @param {boolean} enabled - ONにするとき true
     * @returns {void}
     */
    function setAllTouchToggles(enabled) {
        for (var i = 0; i < touchRows.length; i++) {
            touchRows[i].toggle.value = enabled;
        }
        updatePreview();
        updateRandomizeEnabled();
    }

    /* 数値欄・スライダー・チェックボックスの操作をプレビューにつなぐ
       Wire the fields, sliders and toggles to the preview */
    for (var rowIndex = 0; rowIndex < touchRows.length; rowIndex++) {
        (function (touchRow) {
            touchRow.field.onChanging = function () {
                syncSliderFromField(touchRow.field, touchRow.slider);
                updatePreview();
            };
            touchRow.slider.onChanging = function () {
                syncFieldFromSlider(touchRow.slider, touchRow.field);
                updatePreview();
            };
            touchRow.toggle.onClick = function () {
                updatePreview();
                updateRandomizeEnabled();
            };
            syncSliderFromField(touchRow.field, touchRow.slider);
        })(touchRows[rowIndex]);
    }

    edtRansomTracking.onChanging = function () { updatePreview(); };

    chkRotationTracking.onClick = function () { updatePreview(); };

    chkRandomFont.onClick = function () {
        updateFontOptionState();
        autoEnableJapaneseOnly();
        updatePreview();
        updateRandomizeEnabled();
    };

    chkJapaneseOnly.onClick = function () {
        updatePreview();
        updateRandomizeEnabled();
    };

    chkExcludeKana.onClick = function () {
        updatePreview();
        updateRandomizeEnabled();
    };

    chkRansomEnabled.onClick = function () {
        chkRansomTracking.enabled = chkRansomEnabled.value;
        setRansomTrackingFieldEnabled(chkRansomEnabled.value && chkRansomTracking.value);
        updateRandomizeEnabled();
        updatePreview();
    };

    chkRansomTracking.onClick = function () {
        setRansomTrackingFieldEnabled(chkRansomEnabled.value && chkRansomTracking.value);
        updatePreview();
    };

    btnAllOn.onClick = function () { setAllTouchToggles(true); };
    btnAllOff.onClick = function () { setAllTouchToggles(false); };

    /* ドラッグ中の表示倍率の反映は重いので間引く / Applying the zoom while dragging is heavy, so throttle it */
    var lastZoomAppliedMs = 0;

    sldZoom.onChanging = function () {
        /* 軽量モードではドラッグ中は何もしない / Light mode skips the update while dragging */
        if (chkLightMode.value) return;
        var nowMs = (new Date()).getTime();
        if (nowMs - lastZoomAppliedMs < ZOOM_THROTTLE_MS) return;
        lastZoomAppliedMs = nowMs;
        applyZoomPercent(this.value);
    };

    sldZoom.onChange = function () { applyZoomPercent(this.value); };
    chkLightMode.onClick = function () { applyZoomPercent(sldZoom.value); };

    /**
     * 文字属性をリセットし、控えも初期値にそろえる
     * @returns {void}
     */
    function resetCharAttributes() {
        for (var i = 0; i < charSnapshots.length; i++) {
            var snapshot = charSnapshots[i];
            var charAttributes = snapshot.character.characterAttributes;

            charAttributes.baselineShift = 0;
            charAttributes.horizontalScale = 100;
            charAttributes.verticalScale = 100;
            charAttributes.rotation = 0;
            snapshot.baselineShift = 0;
            snapshot.horizontalScale = 100;
            snapshot.verticalScale = 100;
            snapshot.rotation = 0;

            /* カーニングとトラッキングは書き込めない環境がある / Kerning and tracking are not writable everywhere */
            try {
                charAttributes.kerningMethod = AutoKernType.NOAUTOKERN;
                snapshot.character.kerning = 0;
                snapshot.kerning = 0;
                snapshot.kerningMethod = AutoKernType.NOAUTOKERN;
            } catch (e) { }
            try {
                charAttributes.tracking = 0;
                snapshot.tracking = 0;
            } catch (e) { }
        }
    }

    /**
     * すべての文字のフォントを先頭文字のフォントにそろえる
     * @returns {void}
     */
    function unifyFontToFirstChar() {
        if (charSnapshots.length === 0) return;
        var firstFont = charSnapshots[0].character.characterAttributes.textFont;
        if (!firstFont) return;
        for (var i = 0; i < charSnapshots.length; i++) {
            var snapshot = charSnapshots[i];
            var charContent = snapshot.character.contents;
            if (charContent === "\r" || charContent === "\n") continue;
            /* 環境にないフォントは適用できない / A font missing from the system cannot be applied */
            try {
                snapshot.character.characterAttributes.textFont = firstFont;
                snapshot.textFont = firstFont;
            } catch (e) { }
        }
    }

    btnRandomize.onClick = function () {
        didReset = false;
        randomSeed = (new Date()).getTime() & 0xffffffff;
        updatePreview();
        updateRandomizeEnabled();
    };

    btnReset.onClick = function () {
        /* チェックボックスの状態は変えず、文字属性だけ初期化する。背景はOK時に作り直すか消すので、ここでは触らない
           Only the text attributes are reset; the backgrounds are rebuilt or removed on OK, so leave them here */
        cancelPreview();
        resetCharAttributes();
        unifyFontToFirstChar();
        app.redraw();

        updateRandomizeEnabled();
        didReset = true;
        resetUsed = true;
    };

    btnOK.onClick = function () {
        var touchAmounts = readTouchAmounts();
        /* ベースラインの空欄は0として扱う / An empty baseline field counts as zero */
        if (touchAmounts.baselinePt === null) touchAmounts.baselinePt = 0;
        if (hasEmptyAmount(touchAmounts)) {
            alert(getLabel("alert.enterNumber"));
            return;
        }

        var touchOptions = buildTouchOptions(false);
        if (touchOptions.ransom && touchOptions.ransomTrack) {
            touchOptions.ransomTrackValue = parseNumber(edtRansomTracking.text);
            if (touchOptions.ransomTrackValue === null) {
                alert(getLabel("alert.enterNumber"));
                return;
            }
        }
        if (!fillFontPool(touchOptions)) return;

        /* リセット直後でプレビューが無ければ、その結果をそのまま確定する
           Right after Reset with no preview, keep the reset result as is */
        if (!(didReset && !previewApplied)) {
            try {
                applyRandomTouch(touchAmounts, randomSeed, touchOptions);
            } catch (e) {
                /* 途中まで書き換えた文字を元に戻し、ダイアログは開いたままにする
                   Roll back the partly rewritten characters and keep the dialog open */
                try { restoreCharSnapshots(charSnapshots); } catch (e2) { }
                previewApplied = false;
                app.redraw();
                alert(e.message);
                return;
            }
        }

        /* 背景の長方形はOK時だけ作る。オフなら選択したテキストの前の背景を消す
           The backgrounds are created on OK only; when off, remove the selected text's previous ones */
        if (touchOptions.ransom) createRansomBgRects(selectedTextFrames);
        else clearRansomBgRects(selectedTextFrames);

        closedByOK = true;
        didReset = false;
        touchDialog.close(1);
    };

    /* 後始末は onClose にまとめる（Esc で閉じたときも同じ）/ Cleanup lives in onClose, which Esc also reaches */
    btnCancel.onClick = function () {
        touchDialog.close(0);
    };

    touchDialog.onClose = function () {
        /* OKで閉じたときは確定済みなので後始末しない / A close via OK keeps the committed result */
        if (closedByOK) return true;

        /* リセットも含めて起動時の状態に戻す。背景はOK時にしか触らないので、ここで戻すものは無い
           Undo the preview and any Reset; backgrounds are only touched on OK, so nothing to restore there */
        restoreOriginalChars();
        restoreOriginalView();
        return true;
    };

    updatePreview();
    updateRandomizeEnabled();
    alignRightOnlyButtonRow(buttonRow);
    addVersionFooter(touchDialog);
    prepareDialogWindow(touchDialog, SCRIPT_NAME);
    touchDialog.show();
})();
