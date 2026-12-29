#targetengine "SOR_Engine"
#target illustrator
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.SmartObjectResizer
Meta-Default-language=ja
Name=オブジェクトのリサイズ
Name[en]=Resize objects
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.6.3
Release-Date=2025-04-05
Tags=alignment,整列
X-com.swwwitch-Script-Name=SmartObjectResizer
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartObjectResizer.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SmartObjectResizer.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n6f35bd4000ec
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/SmartObjectResizer.jsx
Description-BEGIN
[ja]
選択したオブジェクトを、最大／最小／キーオブジェクト／指定サイズ／基準辺／面積／アートボード／裁ち落としのいずれかの基準でリサイズし、あわせて横位置・縦位置の整列も行えます。
縦横比保持と片辺のみを切り替えでき、操作はリアルタイムにプレビューされます。
[en]
Resizes the selected objects to the largest, the smallest, the key object, a given size, a reference edge, an area, the artboard, or the bleed, and can align them horizontally and vertically at the same time.
You can switch between keeping the aspect ratio and constraining a single edge, with a real-time preview.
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
    "Version": "1.6.3",
    "Name": "オブジェクトのリサイズ",
    "X-com.swwwitch-Script-Name": "SmartObjectResizer",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartObjectResizer.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SmartObjectResizer.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n6f35bd4000ec",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/SmartObjectResizer.jsx"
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

/**
 * @discussion 参考 / Reference
 * キーオブジェクトの取得方法
 * 自分用メモ (@mute_racoon3631)
 * https://note.com/mute_racoon3631/n/n5dfae854988a
 *
 * ロゴなどの大きさ調整（面積を使うアイデア）
 * Gorolib Design
 * https://gorolib.blog.jp/archives/75031515.html
 */

(function () {
    if (!IS_TARGET_APP) return;
    // =========================================
    // ユーザー設定 / User Settings
    // =========================================

    var BLEED_OFFSET_MM = 6;                 /* 裁ち落とし: 片側3mm＝幅/高さそれぞれ+6mm / bleed 3mm per side */

    // =========================================
    // レイアウト / Layout
    // =========================================

    var KEY_CANVAS_SIZE = [360, 270];        /* 基準のオブジェクトを選ぶ模式図の大きさ [幅, 高さ]（px） / size of the schematic for choosing the key object */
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

    var LABEL_WIDTH    = 122;                /* 行ラベルの共通幅（右揃え）/ shared row-label width (right-aligned) */

    /**
     * 縦方向のスペーサー（区切り用の空グループ）を追加する
     * @param {Panel|Group} parentContainer - 追加先
     * @param {number} height - 高さ（px）
     * @returns {Group} 追加したスペーサー
     */
    function addSpacer(parentContainer, height) {
        var spacerGroup = parentContainer.add("group");
        spacerGroup.minimumSize.height = height;
        spacerGroup.maximumSize.height = height;
        return spacerGroup;
    }

    /**
     * helpTip（ツールチップ）を1コントロールまたはコントロール配列へ設定する
     * @param {Object|Object[]} targetControls - コントロール、またはその配列
     * @param {string} tipText - ツールチップの文言
     * @returns {void}
     */
    function setHelpTip(targetControls, tipText) {
        if (!tipText || !targetControls) return;
        if (typeof targetControls !== "string" && typeof targetControls.length === "number") {
            for (var i = 0; i < targetControls.length; i++) {
                if (targetControls[i]) targetControls[i].helpTip = tipText;
            }
        } else {
            targetControls.helpTip = tipText;
        }
    }

    /**
     * 共通幅で右揃えの行ラベルを追加する
     * @param {Group} parentGroup - 追加先のグループ
     * @param {string} rowLabelText - ラベル文字列（空文字なら幅だけのスペーサーになる）
     * @returns {StaticText} 追加したラベル
     */
    function addRowLabel(parentGroup, rowLabelText) {
        var rowLabel = parentGroup.add("statictext", undefined, rowLabelText);
        rowLabel.preferredSize.width = LABEL_WIDTH;
        rowLabel.justify = "right";
        return rowLabel;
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

    /*
    LABELS のカテゴリ規約 / Category rules
      dialog     : ダイアログタイトル / dialog title
      panel      : パネル見出し / panel headers
      fieldLabel : 行ラベル（コロンは含めず、描画時に labelText() が付与） / row labels (colon added by labelText())
      text       : 説明文と札の文字 / messages and badge text
      radio      : ラジオボタン / radio buttons
      checkbox   : チェックボックス / checkboxes
      button     : ボタン（Cancel / Reset。OK は非ローカライズの "OK" 直書き）
      tooltip    : 意味が自明でないコントロールのツールチップ / tooltips for non-obvious controls
      alert      : 警告メッセージ / alerts
    括弧などの記号は言語ごとに直接書く（日本語は全角、英語は半角） / Write symbols such as parentheses per language (full-width JA, half-width EN)
    */
    var LABELS = {
        dialog: {
            title: { ja: "オブジェクトのリサイズ", en: "SmartObjectResizer" },
            keyObject: { ja: "基準にするオブジェクト", en: "Choose the Key Object" }
        },
        text: {
            chooseKey: { ja: "基準にするオブジェクトをクリックしてください。", en: "Click the object to use as the key object." },
            keyBadge: { ja: "基準", en: "Key" }
        },
        panel: {
            base: { ja: "リサイズ基準", en: "Resize base" },
            /* 整列（横）: 左/中央/右 ＋ 縦方向の分配 / horizontal alignment */
            hAlign: { ja: "整列（横）", en: "Align (H)" },
            /* 整列（縦）: 上/中央/下 ＋ 横方向の分配 / vertical alignment */
            vAlign: { ja: "整列（縦）", en: "Align (V)" }
        },
        fieldLabel: {
            max: { ja: "最大", en: "Max" },
            min: { ja: "最小", en: "Min" },
            key: { ja: "キーオブジェクト", en: "Key object" },
            fixed: { ja: "指定サイズ", en: "Fixed Size" },
            base: { ja: "基準辺", en: "Ref. side" },
            area: { ja: "面積", en: "Area" },
            artboard: { ja: "アートボード", en: "Artboard" },
            bleed: { ja: "裁ち落とし", en: "Bleed" }
        },
        radio: {
            keepAspect: { ja: "縦横比保持", en: "Keep aspect" },
            oneSideOnly: { ja: "片辺のみ", en: "One side only" },
            width: { ja: "幅", en: "Width" },
            height: { ja: "高さ", en: "Height" },
            longSide: { ja: "長辺", en: "Long side" },
            shortSide: { ja: "短辺", en: "Short side" },
            areaMax: { ja: "最大", en: "Max" },
            areaMin: { ja: "最小", en: "Min" }
        },
        checkbox: {
            textOutlineBounds: { ja: "テキストをアウトライン境界で計測", en: "Measure text by outline bounds" },
            previewBounds: { ja: "プレビュー境界で計測", en: "Measure by preview bounds" },
            alignLeft: { ja: "左", en: "Left" },
            alignCenter: { ja: "中央", en: "Center" },
            alignRight: { ja: "右", en: "Right" },
            alignEven: { ja: "均等", en: "Distribute evenly" },
            alignZero: { ja: "0間隔", en: "Zero gap" },
            alignTop: { ja: "上", en: "Top" },
            alignMiddle: { ja: "中央", en: "Middle" },
            alignBottom: { ja: "下", en: "Bottom" }
        },
        button: {
            cancel: { ja: "キャンセル", en: "Cancel" },
            reset: { ja: "リセット", en: "Reset" }
        },
        tooltip: {
            keepAspect: { ja: "縦横比を保ったまま拡大／縮小します。", en: "Scale while keeping the aspect ratio." },
            oneSideOnly: {
                ja: "幅または高さの片辺だけを変更します（縦横比は保持しません）。",
                en: "Change only one side (width or height); aspect ratio is not preserved."
            },
            key: {
                ja: "キーオブジェクト（整列の基準に指定したオブジェクト）の幅／高さに、各オブジェクトをそろえます。",
                en: "Match every object to the width / height of the key object (the one set as the align target)."
            },
            keyNone: {
                ja: "キーオブジェクトが設定されていません。クリックすると、基準にするオブジェクトを模式図で選べます。",
                en: "No key object is set. Click to choose one in a schematic of the selection."
            },
            keyUnavailable: {
                ja: "オブジェクトを2つ以上選択しているときに使えます。",
                en: "Available when two or more objects are selected."
            },
            chooseKey: {
                ja: "基準にするオブジェクトは決まっていません。クリックすると、模式図で選べます。",
                en: "No key object yet. Click to choose one in a schematic of the selection."
            },
            changeKey: {
                ja: "基準にするオブジェクトは決まっています。クリックすると、模式図で確かめたり、選び直したりできます。",
                en: "The key object is set. Click to check or change it in a schematic of the selection."
            },
            keyCanvas: {
                ja: "選択しているオブジェクトの模式図です。クリックした図形が基準になります（太い枠と「基準」の札が付きます）。",
                en: "A schematic of the selected objects. The shape you click becomes the key object (marked with a thick outline and a \"Key\" badge)."
            },
            base: {
                ja: "基準となる辺（長辺／短辺）の長さに合わせて、各オブジェクトをリサイズします。",
                en: "Resize each object to match the chosen reference side (long / short)."
            },
            area: {
                ja: "選択オブジェクトの面積を、最大／最小のものにそろえます。",
                en: "Match object areas to the largest / smallest in the selection."
            },
            artboard: {
                ja: "選択全体をアートボードの幅／高さに合わせ、中央に配置します。",
                en: "Fit the whole selection to the artboard width / height and center it."
            },
            bleed: {
                ja: "アートボード＋裁ち落とし（片側3mm）の幅／高さに合わせ、中央に配置します。",
                en: "Fit to the artboard plus bleed (3mm per side) and center it."
            },
            alignEven: {
                ja: "オブジェクトの間隔が均等になるように分配します（3つ以上で有効）。",
                en: "Distribute objects with equal gaps (needs 3+ objects)."
            },
            alignZero: {
                ja: "オブジェクトを間隔0で隙間なく並べます（2つ以上で有効）。",
                en: "Place objects with zero gap, no spacing (needs 2+ objects)."
            },
            textOutline: {
                ja: "テキストをアウトライン化した実際の字形の境界で計測します。",
                en: "Measure text by the actual outlined glyph bounds."
            },
            preview: {
                ja: "線幅や効果を含むプレビュー境界で計測します（オフは幾何境界）。",
                en: "Measure by preview bounds incl. strokes / effects (off = geometric bounds)."
            },
            reset: {
                ja: "サイズ・位置・整列をすべて元の状態に戻します。",
                en: "Revert size, position, and alignment to the original state."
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
        alert: {
            noDocument: { ja: "ドキュメントを開いてください。", en: "Please open a document." },
            selectObject: { ja: "オブジェクトを選択してください。", en: "Please select an object." }
        }
    };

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

    // アイコンのボタン（再利用パーツ） / Icon buttons (reusable)

    var ICON_BUTTON_SIZE = [24, 22]; /* 既定の大きさ / default size */
    var ICON_BUTTON_UI_DARK = isDarkUI();
    var ICON_BUTTON_COLOR     = ICON_BUTTON_UI_DARK ? [1, 1, 1, 1]    : [0, 0, 0, 0.70]; /* 絵の色 / icon color */
    var ICON_BUTTON_DIM_COLOR = ICON_BUTTON_UI_DARK ? [1, 1, 1, 0.20] : [0, 0, 0, 0.25]; /* 無効時の色 / color when disabled */

    /**
     * onDraw で絵を描くアイコンのボタンを追加する。押すと onClick を呼ぶ（無効の間は押せず、薄く描く）
     * @param {Group} parent - 追加先
     * @param {number[]} iconSize - [幅, 高さ]
     * @param {Function} drawIcon - 絵を描く関数 (iconGraphics, iconWidth, iconHeight, iconColor)
     * @returns {Group} アイコン
     */
    function addIconButton(parent, iconSize, drawIcon) {
        var iconButton = parent.add("group");
        iconButton.preferredSize = iconSize;
        iconButton.minimumSize = iconSize;
        iconButton.maximumSize = iconSize;
        iconButton.onDraw = function () {
            var iconColor = isIconButtonEnabledInTree(iconButton) ? ICON_BUTTON_COLOR : ICON_BUTTON_DIM_COLOR;
            drawIcon(iconButton.graphics, iconSize[0], iconSize[1], iconColor);
        };
        iconButton.addEventListener("mousedown", function () {
            if (!isIconButtonEnabledInTree(iconButton)) return;
            if (typeof iconButton.onClick === "function") iconButton.onClick();
        });
        return iconButton;
    }

    /**
     * アイコンのボタンの有効／無効を切り替えて描き直す（変わらないときは描き直さない）
     * @param {Group} iconButton - addIconButton() で作ったアイコン
     * @param {boolean} isEnabled - 有効にするなら true
     * @returns {void}
     */
    function setIconButtonEnabled(iconButton, isEnabled) {
        if (iconButton.enabled === isEnabled) return;
        iconButton.enabled = isEnabled;
        /* group には notify() が無いため、隠して再表示して描き直させる / groups have no notify(), so hide and show to repaint */
        iconButton.hide();
        iconButton.show();
    }

    /**
     * コントロールと親がすべて有効かを判定する（親の無効化は子の enabled に出ないため、親もたどる）
     * @param {Object} control - 判定するコントロール
     * @returns {boolean} すべて有効なら true
     */
    function isIconButtonEnabledInTree(control) {
        for (var node = control; node; node = node.parent) {
            if (!node.enabled) return false;
        }
        return true;
    }

    /**
     * 絵の座標の長方形の並びを、縦横比を保って中央に置いて塗る（ScriptUI は多角形を塗れないため、斜めも長方形の並びで描く）
     * @param {ScriptUIGraphics} iconGraphics - 描画先
     * @param {number} iconWidth - アイコンの幅
     * @param {number} iconHeight - アイコンの高さ
     * @param {number[]} designSize - 絵の [幅, 高さ]
     * @param {number[][]} designRects - 長方形 [左, 上, 右, 下] の並び
     * @param {number[]} iconColor - [r, g, b, a]
     * @returns {void}
     */
    function fillIconButtonRects(iconGraphics, iconWidth, iconHeight, designSize, designRects, iconColor) {
        var iconScale = Math.min(iconWidth / designSize[0], iconHeight / designSize[1]);
        var originX = (iconWidth - designSize[0] * iconScale) / 2;
        var originY = (iconHeight - designSize[1] * iconScale) / 2;
        iconGraphics.newPath();
        for (var i = 0; i < designRects.length; i++) {
            var designRect = designRects[i];
            if (designRect[2] <= designRect[0] || designRect[3] <= designRect[1]) continue;
            iconGraphics.rectPath(originX + designRect[0] * iconScale, originY + designRect[1] * iconScale,
                (designRect[2] - designRect[0]) * iconScale, (designRect[3] - designRect[1]) * iconScale);
        }
        iconGraphics.fillPath(iconGraphics.newBrush(iconGraphics.BrushType.SOLID_COLOR, iconColor));
    }

    /**
     * 保存アイコン（トレイに下向きの矢印）を描く。1223×993 の絵。
     * 矢じりとトレイの V 字の切り欠きは細い長方形を並べ、トレイの四角い穴は塗らずに残す
     * @param {ScriptUIGraphics} iconGraphics - 描画先
     * @param {number} iconWidth - アイコンの幅
     * @param {number} iconHeight - アイコンの高さ
     * @param {number[]} iconColor - [r, g, b, a]
     * @returns {void}
     */
    function drawSaveIcon(iconGraphics, iconWidth, iconHeight, iconColor) {
        var designWidth = 1223;
        var trayHole = [78, 688, 230, 840]; /* トレイの四角い穴 [左, 上, 右, 下] / the tray's square hole */
        var sliceCount = 16;
        var designRects = [[535, 0, 688, 383]]; /* 矢印の軸 / arrow shaft */
        var k;

        /** 穴と重なる部分を除いて長方形を足す / add a rectangle minus the tray hole */
        function addTrayRect(left, top, right, bottom) {
            if (right <= trayHole[0] || left >= trayHole[2] || bottom <= trayHole[1] || top >= trayHole[3]) {
                designRects.push([left, top, right, bottom]);
                return;
            }
            designRects.push([left, top, right, trayHole[1]], [left, trayHole[3], right, bottom],
                [left, Math.max(top, trayHole[1]), trayHole[0], Math.min(bottom, trayHole[3])],
                [trayHole[2], Math.max(top, trayHole[1]), right, Math.min(bottom, trayHole[3])]);
        }

        /* 下向きの矢じり（上の付け根から先端へ細っていく）/ the downward head */
        for (k = 0; k < sliceCount; k++) {
            var headHalf = 251 * (1 - (k + 0.5) / sliceCount);
            var headTop = 383 + (703 - 383) * k / sliceCount;
            designRects.push([612 - headHalf, headTop, 612 + headHalf, headTop + (703 - 383) / sliceCount]);
        }
        /* トレイ：上辺に V 字の切り欠き（幅 458 から下へ細り、856 で閉じる）/ tray with a V notch along the top */
        for (k = 0; k < sliceCount; k++) {
            var notchTop = 612 + (856 - 612) * k / sliceCount;
            var notchBottom = notchTop + (856 - 612) / sliceCount;
            var notchHalf = 229 * (1 - (k + 0.5) / sliceCount);
            addTrayRect(0, notchTop, 612 - notchHalf, notchBottom);
            addTrayRect(612 + notchHalf, notchTop, designWidth, notchBottom);
        }
        addTrayRect(0, 856, designWidth, 993);
        fillIconButtonRects(iconGraphics, iconWidth, iconHeight, [designWidth, 993], designRects, iconColor);
    }

    /**
     * 削除アイコン（ゴミ箱）を描く。756×825 の絵
     * @param {ScriptUIGraphics} iconGraphics - 描画先
     * @param {number} iconWidth - アイコンの幅
     * @param {number} iconHeight - アイコンの高さ
     * @param {number[]} iconColor - [r, g, b, a]
     * @returns {void}
     */
    function drawTrashIcon(iconGraphics, iconWidth, iconHeight, iconColor) {
        fillIconButtonRects(iconGraphics, iconWidth, iconHeight, [756, 825], [
            [206, 0, 550, 70], [206, 70, 275, 137], [481, 70, 550, 137],     /* 取っ手 / handle */
            [0, 137, 756, 207],                                               /* ふた / lid */
            [69, 207, 138, 825], [618, 207, 688, 825], [138, 756, 618, 825], /* 本体 / body */
            [206, 275, 275, 687], [343, 275, 413, 687], [481, 275, 550, 687] /* 縦の線 / ribs */
        ], iconColor);
    }

    /**
     * 自動計算アイコン（魔法の杖と3つのきらめき）を描く。24×22 の絵を、縦横比を保って中央に置く。
     * 行数・列数や比率など、値を自動で求める［自動］ボタンの代わりに使う
     * @param {ScriptUIGraphics} iconGraphics - 描画先
     * @param {number} iconWidth - アイコンの幅
     * @param {number} iconHeight - アイコンの高さ
     * @param {number[]} iconColor - [r, g, b, a]
     * @returns {void}
     */
    function drawAutoIcon(iconGraphics, iconWidth, iconHeight, iconColor) {
        var iconScale = Math.min(iconWidth / 24, iconHeight / 22);
        var originX = (iconWidth - 24 * iconScale) / 2;
        var originY = (iconHeight - 22 * iconScale) / 2;

        /** 絵の座標で線を1本引く / stroke one line in design coordinates */
        function strokeLine(x1, y1, x2, y2, lineWidth) {
            iconGraphics.newPath();
            iconGraphics.moveTo(originX + x1 * iconScale, originY + y1 * iconScale);
            iconGraphics.lineTo(originX + x2 * iconScale, originY + y2 * iconScale);
            iconGraphics.strokePath(iconGraphics.newPen(iconGraphics.PenType.SOLID_COLOR, iconColor, lineWidth * iconScale));
        }

        /** 十字のきらめきを描く / draw a cross-shaped sparkle */
        function drawSparkle(centerX, centerY, radius) {
            strokeLine(centerX - radius, centerY, centerX + radius, centerY, 1.2);
            strokeLine(centerX, centerY - radius, centerX, centerY + radius, 1.2);
        }

        strokeLine(4, 19, 14, 9, 2.2);     /* 杖 / wand */
        strokeLine(14, 9, 16.5, 6.5, 3.2); /* 杖の先 / wand tip */
        drawSparkle(18.5, 12.5, 2.5);
        drawSparkle(9, 5, 2.5);
        drawSparkle(20, 3.5, 1.8);
    }

    // アイコンのボタン（再利用パーツ）ここまで / End of the reusable icon buttons

    var KEY_ICON_SIZE = [22, 18]; /* 鍵のアイコンの大きさ（px） / size of the key icon */
    /* 基準が決まっていないときの色。クリックはできるので、無効のときよりは濃くする / color while no key object is set: still clickable, so stronger than the disabled color */
    var KEY_ICON_UNSET_COLOR = ICON_BUTTON_UI_DARK ? [1, 1, 1, 0.42] : [0, 0, 0, 0.38];

    /**
     * 鍵のアイコン（キーオブジェクトの選択）を描く。22×18 の絵を、縦横比を保って中央に置く
     * @param {ScriptUIGraphics} iconGraphics - 描画先
     * @param {number} iconWidth - アイコンの幅
     * @param {number} iconHeight - アイコンの高さ
     * @param {number[]} iconColor - [r, g, b, a]
     * @returns {void}
     */
    function drawKeyIcon(iconGraphics, iconWidth, iconHeight, iconColor) {
        var iconScale = Math.min(iconWidth / 22, iconHeight / 18);
        var originX = (iconWidth - 22 * iconScale) / 2;
        var originY = (iconHeight - 18 * iconScale) / 2;
        var keyPen = iconGraphics.newPen(iconGraphics.PenType.SOLID_COLOR, iconColor, 1.6 * iconScale);
        /* 持ち手の輪 / the bow */
        iconGraphics.newPath();
        iconGraphics.ellipsePath(originX + 2.5 * iconScale, originY + 4.5 * iconScale, 8 * iconScale, 8 * iconScale);
        iconGraphics.strokePath(keyPen);
        /* 軸と2つの歯 / the shaft and two teeth */
        var keyLines = [[10.5, 8.5, 20, 8.5], [19.2, 8.5, 19.2, 12.5], [15.8, 8.5, 15.8, 11.5]];
        for (var i = 0; i < keyLines.length; i++) {
            iconGraphics.newPath();
            iconGraphics.moveTo(originX + keyLines[i][0] * iconScale, originY + keyLines[i][1] * iconScale);
            iconGraphics.lineTo(originX + keyLines[i][2] * iconScale, originY + keyLines[i][3] * iconScale);
            iconGraphics.strokePath(keyPen);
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

    // 模式図（再利用パーツ） / Schematic (reusable)

    var SCHEMATIC_CURVE_DIVISIONS = 12;       /* 曲線1区間を直線に分ける数 / line segments per curve */
    var SCHEMATIC_MAX_DETAILED_ITEMS = 500;   /* 形まで読むオブジェクトの上限（超えた分は外接矩形） / items drawn in detail; the rest become boxes */
    var SCHEMATIC_HIT_TOLERANCE = 3;          /* 細い線もつかめるよう、当たり判定に足す幅（px） / extra hit area for thin lines */
    var SCHEMATIC_PADDING = 20;               /* 描画域の内側の余白（px） / padding inside the canvas */
    var SCHEMATIC_BADGE_FONT_SIZE = 10;       /* 札の文字サイズ（px） / font size of the badges */
    var SCHEMATIC_BADGE_PADDING = [4, 1];     /* 札の余白 [左右, 上下]（px） / padding of the badges */
    var SCHEMATIC_GROUP_FRAME_OUTSET = 4;     /* グループの枠を、中の図形から離す距離（px） / gap between a group's shapes and its frame */
    var SCHEMATIC_GROUP_FRAME_DASH = [4, 3];  /* グループの枠の破線 [線分, 間隔]（px） / dash and gap of the group frame */
    var SCHEMATIC_TEXT_MAX_SIZE = 24;         /* 文字サイズの上限（px） / largest text size */
    var SCHEMATIC_TEXT_MIN_SIZE = 7;          /* これより小さくなる文字は描かない（px） / smaller text is not drawn */

    /* 部品（shape）は次の形。座標は、読み取ったときはドキュメントの pt（y は上向き）、fitSchematicToCanvas() のあとは描画域の px（y は下向き）
       { kind: "path" / "text" / "image" / "box", outlines: [{ points: [[x, y], …], closed }], filled, text }
       Shape record; document points (y up) when read, canvas pixels (y down) after fitSchematicToCanvas() */

    /**
     * オブジェクトを、背面→前面の順の「まとまり」（オブジェクト1つ分）にする。描くものが無いオブジェクトは外す
     * まとまり（unit）：{ item, itemIndex: items の番号, shapes: 部品, isGroup: クリップグループ以外のグループか, canvasBox: 描画域での範囲（最初は null） }
     * @param {PageItem[]} items - オブジェクト（選択と同じ、前面→背面の順）
     * @returns {Object[]} まとまりの配列
     */
    function collectSchematicUnits(items) {
        var units = [];
        var progress = { itemCount: 0 };
        for (var i = items.length - 1; i >= 0; i--) {
            var shapes = [];
            appendSchematicShapes(items[i], shapes, progress);
            if (shapes.length > 0) units.push({ item: items[i], itemIndex: i, shapes: shapes, isGroup: isPlainSchematicGroup(items[i]), canvasBox: null });
        }
        return units;
    }

    /**
     * クリップグループ以外のグループかを返す（クリップグループはマスクの形1つで描くので、枠を付けない）
     * @param {PageItem} item - 対象のオブジェクト
     * @returns {boolean} グループなら true
     */
    function isPlainSchematicGroup(item) {
        return item.typename === "GroupItem" && !getClipMaskItem(item);
    }

    /**
     * オブジェクト1つを部品にして加える（グループは中をたどり、クリップグループはマスクの形だけにする）
     * @param {PageItem} item - 対象のオブジェクト
     * @param {Object[]} shapes - 加える先
     * @param {{itemCount: number}} progress - 読んだ数
     * @returns {void}
     */
    function appendSchematicShapes(item, shapes, progress) {
        if (item.hidden === true || item.guides === true) return;
        progress.itemCount++;
        if (progress.itemCount > SCHEMATIC_MAX_DETAILED_ITEMS) {
            shapes.push(createSchematicBoxShape(item, "box"));
            return;
        }
        switch (item.typename) {
            case "GroupItem":
                var maskItem = getClipMaskItem(item);
                if (maskItem) {
                    appendSchematicShapes(maskItem, shapes, progress);
                    return;
                }
                for (var i = item.pageItems.length - 1; i >= 0; i--) appendSchematicShapes(item.pageItems[i], shapes, progress);
                return;
            case "PathItem":
                appendSchematicPath([item], shapes);
                return;
            case "CompoundPathItem":
                var childPaths = [];
                for (var j = 0; j < item.pathItems.length; j++) childPaths.push(item.pathItems[j]);
                appendSchematicPath(childPaths, shapes);
                return;
            case "TextFrame":
                var textShape = createSchematicBoxShape(item, "text");
                textShape.text = getSchematicTextLine(item.contents);
                shapes.push(textShape);
                return;
            case "PlacedItem":
            case "RasterItem":
                shapes.push(createSchematicBoxShape(item, "image"));
                return;
            default:
                shapes.push(createSchematicBoxShape(item, "box"));
        }
    }

    /**
     * パス（複合パスなら中のパスすべて）を1つの部品にして加える
     * @param {PathItem[]} pathItems - 対象のパス
     * @param {Object[]} shapes - 加える先
     * @returns {void}
     */
    function appendSchematicPath(pathItems, shapes) {
        var outlines = [];
        for (var i = 0; i < pathItems.length; i++) {
            var points = getSchematicPathPoints(pathItems[i]);
            if (points.length > 1) outlines.push({ points: points, closed: pathItems[i].closed });
        }
        if (outlines.length === 0) return;
        /* マスクは塗りが無くても面として見せる / masks are shown as areas even without a fill */
        shapes.push({ kind: "path", outlines: outlines, filled: pathItems[0].filled || pathItems[0].clipping, text: "" });
    }

    /**
     * 外接矩形の部品を作る
     * @param {PageItem} item - 対象のオブジェクト
     * @param {string} kind - "text" / "image" / "box"
     * @returns {Object} 模式図の部品
     */
    function createSchematicBoxShape(item, kind) {
        var bounds = item.geometricBounds; /* [左, 上, 右, 下] / [left, top, right, bottom] */
        var corners = [[bounds[0], bounds[1]], [bounds[2], bounds[1]], [bounds[2], bounds[3]], [bounds[0], bounds[3]]];
        return { kind: kind, outlines: [{ points: corners, closed: true }], filled: true, text: "" };
    }

    /**
     * 最初の空でない行を返す
     * @param {string} contents - テキストの内容
     * @returns {string} 1行分の文字列
     */
    function getSchematicTextLine(contents) {
        var lines = String(contents).split(/[\r\n\x03]/);
        for (var i = 0; i < lines.length; i++) {
            if (/\S/.test(lines[i])) return lines[i];
        }
        return "";
    }

    /**
     * パスを折れ線の点にする（ScriptUI には曲線を描く命令が無いため）
     * @param {PathItem} pathItem - 対象のパス
     * @returns {Array} [[x, y], …]（クローズパスでも始点は繰り返さない）
     */
    function getSchematicPathPoints(pathItem) {
        var nodes = [];
        var pathPoints = pathItem.pathPoints;
        for (var i = 0; i < pathPoints.length; i++) {
            nodes.push({ anchor: pathPoints[i].anchor, left: pathPoints[i].leftDirection, right: pathPoints[i].rightDirection });
        }
        var points = [];
        if (nodes.length === 0) return points;
        points.push(nodes[0].anchor);
        var segmentCount = pathItem.closed ? nodes.length : nodes.length - 1;
        for (var j = 0; j < segmentCount; j++) {
            var startNode = nodes[j];
            var endNode = nodes[(j + 1) % nodes.length];
            var isStraight = isSameSchematicPoint(startNode.anchor, startNode.right) && isSameSchematicPoint(endNode.anchor, endNode.left);
            var divisions = isStraight ? 1 : SCHEMATIC_CURVE_DIVISIONS;
            for (var k = 1; k <= divisions; k++) {
                /* 閉じる区間の終点は始点と同じなので加えない / skip the end that repeats the start */
                if (pathItem.closed && j === segmentCount - 1 && k === divisions) break;
                points.push(getSchematicCurvePoint(startNode.anchor, startNode.right, endNode.left, endNode.anchor, k / divisions));
            }
        }
        return points;
    }

    /**
     * 2点が同じ位置か
     * @param {number[]} pointA - [x, y]
     * @param {number[]} pointB - [x, y]
     * @returns {boolean} 同じなら true
     */
    function isSameSchematicPoint(pointA, pointB) {
        return isNearlySameCoordinate(pointA[0], pointB[0]) && isNearlySameCoordinate(pointA[1], pointB[1]);
    }

    /**
     * 3次ベジェ曲線の上の点を返す
     * @param {number[]} p0 - 始点
     * @param {number[]} p1 - 始点側のハンドル
     * @param {number[]} p2 - 終点側のハンドル
     * @param {number[]} p3 - 終点
     * @param {number} t - 0〜1
     * @returns {number[]} [x, y]
     */
    function getSchematicCurvePoint(p0, p1, p2, p3, t) {
        var u = 1 - t;
        var w0 = u * u * u, w1 = 3 * u * u * t, w2 = 3 * u * t * t, w3 = t * t * t;
        return [w0 * p0[0] + w1 * p1[0] + w2 * p2[0] + w3 * p3[0], w0 * p0[1] + w1 * p1[1] + w2 * p2[1] + w3 * p3[1]];
    }

    /**
     * 部品の座標を、縦横比を保って描画域の中央に収まる px に書き換える
     * @param {Object[]} shapes - 模式図の部品
     * @param {number[]} canvasSize - 描画域の [幅, 高さ]（px）
     * @param {boolean} [isOnCanvas] - 座標がすでに描画域の px（下向きが正）なら true
     * @returns {{scale: number, originX: number, originY: number}} 倍率（元の座標の1が何 px か）と、元の座標の 0 が来る位置（px）
     */
    function fitSchematicToCanvas(shapes, canvasSize, isOnCanvas) {
        var minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
        eachSchematicOutline(shapes, function (outline) {
            for (var i = 0; i < outline.points.length; i++) {
                minX = Math.min(minX, outline.points[i][0]);
                maxX = Math.max(maxX, outline.points[i][0]);
                minY = Math.min(minY, outline.points[i][1]);
                maxY = Math.max(maxY, outline.points[i][1]);
            }
        });
        /* 水平線・垂直線だけの選択で 0 で割らない / avoid dividing by zero for a single straight line */
        var scale = Math.min((canvasSize[0] - SCHEMATIC_PADDING * 2) / Math.max(maxX - minX, 0.001),
            (canvasSize[1] - SCHEMATIC_PADDING * 2) / Math.max(maxY - minY, 0.001));
        var directionY = isOnCanvas ? 1 : -1; /* ドキュメントの座標は上向きが正 / document coordinates point up */
        var centerX = (minX + maxX) / 2, centerY = (minY + maxY) / 2;
        eachSchematicOutline(shapes, function (outline) {
            for (var i = 0; i < outline.points.length; i++) {
                outline.points[i] = [
                    canvasSize[0] / 2 + (outline.points[i][0] - centerX) * scale,
                    canvasSize[1] / 2 + (outline.points[i][1] - centerY) * scale * directionY
                ];
            }
        });
        return { scale: scale, originX: canvasSize[0] / 2 - centerX * scale, originY: canvasSize[1] / 2 - centerY * scale * directionY };
    }

    /**
     * すべての部品の輪郭に処理をする
     * @param {Object[]} shapes - 模式図の部品
     * @param {function(Object): void} callback - 輪郭を受け取る関数
     * @returns {void}
     */
    function eachSchematicOutline(shapes, callback) {
        for (var i = 0; i < shapes.length; i++) {
            for (var j = 0; j < shapes[i].outlines.length; j++) callback(shapes[i].outlines[j]);
        }
    }

    /**
     * まとまりをすべて囲む、模式図での範囲を返す（グループは枠の分だけ広い）
     * @param {Object[]} shapes - 部品の配列（座標は描画域の px）
     * @param {boolean} isGroup - グループなら true
     * @returns {{left: number, top: number, right: number, bottom: number}} 範囲
     */
    function getSchematicCanvasBox(shapes, isGroup) {
        var canvasBox = { left: Infinity, top: Infinity, right: -Infinity, bottom: -Infinity };
        eachSchematicOutline(shapes, function (outline) {
            for (var i = 0; i < outline.points.length; i++) {
                canvasBox.left = Math.min(canvasBox.left, outline.points[i][0]);
                canvasBox.right = Math.max(canvasBox.right, outline.points[i][0]);
                canvasBox.top = Math.min(canvasBox.top, outline.points[i][1]);
                canvasBox.bottom = Math.max(canvasBox.bottom, outline.points[i][1]);
            }
        });
        var outset = isGroup ? SCHEMATIC_GROUP_FRAME_OUTSET : 0;
        return {
            left: canvasBox.left - outset, top: canvasBox.top - outset,
            right: canvasBox.right + outset, bottom: canvasBox.bottom + outset
        };
    }

    /**
     * 複数の輪郭を、穴が抜ける1本の多角形につなぐ。
     * 穴は向きを逆にし、始点どうしを往復の線（面積 0）で結ぶので、塗りの規則によらず抜ける
     * @param {Object[]} outlines - 輪郭
     * @returns {Array} [[x, y], …]
     */
    function joinSchematicOutlines(outlines) {
        if (outlines.length === 1) return outlines[0].points;
        var joined = [];
        var startPoint = outlines[0].points[0];
        for (var i = 0; i < outlines.length; i++) {
            var points = outlines[i].points;
            var depth = 0;
            for (var j = 0; j < outlines.length; j++) {
                if (j !== i && isPointInSchematicPolygon(points[0], outlines[j].points)) depth++;
            }
            /* 外側と穴を逆回りにそろえる / outer outlines and holes run in opposite directions */
            var isReversed = (getSchematicSignedArea(points) > 0) !== (depth % 2 === 0);
            for (var k = 0; k <= points.length; k++) {
                var pointIndex = k % points.length;
                joined.push(points[isReversed ? (points.length - pointIndex) % points.length : pointIndex]);
            }
            joined.push(startPoint);
        }
        return joined;
    }

    /**
     * 多角形の符号付き面積を返す（符号で回る向きがわかる）
     * @param {Array} points - [[x, y], …]
     * @returns {number} 面積
     */
    function getSchematicSignedArea(points) {
        var area = 0;
        for (var i = 0; i < points.length; i++) {
            var nextPoint = points[(i + 1) % points.length];
            area += points[i][0] * nextPoint[1] - nextPoint[0] * points[i][1];
        }
        return area / 2;
    }

    /**
     * 点が多角形の中にあるか
     * @param {number[]} point - [x, y]
     * @param {Array} polygon - [[x, y], …]
     * @returns {boolean} 中なら true
     */
    function isPointInSchematicPolygon(point, polygon) {
        var isInside = false;
        for (var i = 0, j = polygon.length - 1; i < polygon.length; j = i++) {
            var a = polygon[i], b = polygon[j];
            if ((a[1] > point[1]) !== (b[1] > point[1])) {
                var crossX = (b[0] - a[0]) * (point[1] - a[1]) / (b[1] - a[1]) + a[0];
                if (point[0] < crossX) isInside = !isInside;
            }
        }
        return isInside;
    }

    /**
     * 点が部品の外接矩形の中（SCHEMATIC_HIT_TOLERANCE の余裕つき）にあるか
     * @param {Object} shape - 模式図の部品（座標は px）
     * @param {number} x - 横の位置（px）
     * @param {number} y - 縦の位置（px）
     * @returns {boolean} 中なら true
     */
    function isPointNearSchematicShape(shape, x, y) {
        var minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
        eachSchematicOutline([shape], function (outline) {
            for (var i = 0; i < outline.points.length; i++) {
                minX = Math.min(minX, outline.points[i][0]);
                maxX = Math.max(maxX, outline.points[i][0]);
                minY = Math.min(minY, outline.points[i][1]);
                maxY = Math.max(maxY, outline.points[i][1]);
            }
        });
        return x >= minX - SCHEMATIC_HIT_TOLERANCE && x <= maxX + SCHEMATIC_HIT_TOLERANCE && y >= minY - SCHEMATIC_HIT_TOLERANCE && y <= maxY + SCHEMATIC_HIT_TOLERANCE;
    }

    /**
     * 明暗に合わせた配色を返す
     * @returns {Object} 名前 → RGBA
     */
    function getSchematicColors() {
        if (isDarkUI()) {
            return {
                background: [0.16, 0.16, 0.16, 1], frame: [0.4, 0.4, 0.4, 1], outline: [0.55, 0.75, 0.95, 1],
                groupFrame: [0.95, 0.65, 0.35, 1], groupFill: [0.27, 0.22, 0.17, 1],
                dragged: [1, 0.35, 0.35, 1],
                lineFrame: [0.7, 0.7, 0.7, 1], lineFill: [0.21, 0.21, 0.21, 1], /* 暗い地では K60 が沈むので明るくする / lighter than K60 so it shows on a dark background */
                dropFrame: [0.4, 0.85, 0.5, 1], dropFill: [0.17, 0.29, 0.2, 1],
                path: [0.22, 0.36, 0.5, 1], text: [0.28, 0.28, 0.28, 1], image: [0.33, 0.33, 0.33, 1], box: [0.33, 0.33, 0.33, 1]
            };
        }
        return {
            background: [1, 1, 1, 1], frame: [0.7, 0.7, 0.7, 1], outline: [0.15, 0.4, 0.65, 1],
            groupFrame: [0.85, 0.45, 0.1, 1], groupFill: [1, 0.95, 0.88, 1],
            dragged: [0.9, 0.1, 0.1, 1],
            lineFrame: [0.4, 0.4, 0.4, 1], lineFill: [0.96, 0.96, 0.96, 1], /* 行・列の枠は K60 / rows and columns are framed in K60 */
            dropFrame: [0.1, 0.6, 0.3, 1], dropFill: [0.87, 0.97, 0.89, 1],
            path: [0.78, 0.88, 0.97, 1], text: [0.95, 0.95, 0.95, 1], image: [0.88, 0.88, 0.88, 1], box: [0.88, 0.88, 0.88, 1]
        };
    }

    /**
     * 部品をずらした写しを返す
     * @param {Object} shape - 模式図の部品（座標は px）
     * @param {number} offsetX - 右へずらす量（px）
     * @param {number} offsetY - 下へずらす量（px）
     * @returns {Object} ずらした部品
     */
    function getOffsetSchematicShape(shape, offsetX, offsetY) {
        var outlines = [];
        for (var i = 0; i < shape.outlines.length; i++) {
            var points = [];
            for (var j = 0; j < shape.outlines[i].points.length; j++) {
                points.push([shape.outlines[i].points[j][0] + offsetX, shape.outlines[i].points[j][1] + offsetY]);
            }
            outlines.push({ points: points, closed: shape.outlines[i].closed });
        }
        return { kind: shape.kind, outlines: outlines, filled: shape.filled, text: shape.text };
    }

    /**
     * 点をつないだパスを今のパスにする
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Array} points - [[x, y], …]
     * @param {boolean} isClosed - 始点に戻すか
     * @returns {void}
     */
    function traceSchematicPoints(canvasGraphics, points, isClosed) {
        canvasGraphics.newPath();
        canvasGraphics.moveTo(points[0][0], points[0][1]);
        for (var i = 1; i < points.length; i++) canvasGraphics.lineTo(points[i][0], points[i][1]);
        if (isClosed) canvasGraphics.lineTo(points[0][0], points[0][1]);
    }

    /**
     * 部品1つを描く
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Object} shape - 模式図の部品（座標は px）
     * @param {Object} colors - getSchematicColors() の戻り値
     * @param {number} outlineWidth - 輪郭の太さ（px）
     * @param {number[]} outlineColor - 輪郭の色
     * @returns {void}
     */
    function drawSchematicShape(canvasGraphics, shape, colors, outlineWidth, outlineColor) {
        if (shape.filled) {
            traceSchematicPoints(canvasGraphics, joinSchematicOutlines(shape.outlines), true);
            canvasGraphics.fillPath(canvasGraphics.newBrush(canvasGraphics.BrushType.SOLID_COLOR, colors[shape.kind]));
        }
        var outlinePen = canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, outlineColor, outlineWidth);
        for (var i = 0; i < shape.outlines.length; i++) {
            traceSchematicPoints(canvasGraphics, shape.outlines[i].points, shape.outlines[i].closed);
            canvasGraphics.strokePath(outlinePen);
        }
        var corners = shape.outlines[0].points;
        if (shape.kind === "image") {
            /* 画像は対角線で示す / images are marked with diagonals */
            traceSchematicPoints(canvasGraphics, [corners[0], corners[2]], false);
            canvasGraphics.strokePath(outlinePen);
            traceSchematicPoints(canvasGraphics, [corners[1], corners[3]], false);
            canvasGraphics.strokePath(outlinePen);
        } else if (shape.kind === "text" && shape.text) {
            drawSchematicText(canvasGraphics, shape.text, corners, outlinePen);
        }
    }

    /**
     * 枠に収まる大きさで文字を描く（小さくなりすぎるときは描かない）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {string} text - 文字列
     * @param {Array} corners - 枠の角（左上・右上・右下・左下）
     * @param {ScriptUIPen} textPen - 文字の色
     * @returns {void}
     */
    function drawSchematicText(canvasGraphics, text, corners, textPen) {
        var boxWidth = corners[2][0] - corners[0][0], boxHeight = corners[2][1] - corners[0][1];
        var fontSize = Math.floor(Math.min(SCHEMATIC_TEXT_MAX_SIZE, boxHeight * 0.7));
        while (fontSize >= SCHEMATIC_TEXT_MIN_SIZE) {
            var textFont = getThumbnailFont(canvasGraphics, fontSize);
            var textSize = measureThumbnailText(canvasGraphics, text, textFont);
            if (textSize[0] <= boxWidth - 4 && textSize[1] <= boxHeight) {
                canvasGraphics.drawString(text, textPen, corners[0][0] + (boxWidth - textSize[0]) / 2,
                    corners[0][1] + (boxHeight - textSize[1]) / 2, textFont);
                return;
            }
            fontSize--;
        }
    }

    /**
     * グループの中の図形を、破線の枠で囲む
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Object} unit - まとまり
     * @param {number} shiftX - 右へずらす量（px）
     * @param {number} shiftY - 下へずらす量（px）
     * @param {Object} colors - getSchematicColors() の戻り値
     * @param {number} frameWidth - 枠の太さ（px）
     * @returns {void}
     */
    function drawSchematicGroupFrame(canvasGraphics, unit, shiftX, shiftY, colors, frameWidth) {
        var left = unit.canvasBox.left + shiftX, top = unit.canvasBox.top + shiftY;
        var right = unit.canvasBox.right + shiftX, bottom = unit.canvasBox.bottom + shiftY;
        var framePen = canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, colors.groupFrame, frameWidth);
        var dashStep = SCHEMATIC_GROUP_FRAME_DASH[0] + SCHEMATIC_GROUP_FRAME_DASH[1];
        /* ScriptUI に破線は無いので、短い線を並べる / ScriptUI has no dashed pen, so draw short segments */
        for (var x = left; x < right; x += dashStep) {
            var dashRight = Math.min(x + SCHEMATIC_GROUP_FRAME_DASH[0], right);
            traceSchematicPoints(canvasGraphics, [[x, top], [dashRight, top]], false);
            canvasGraphics.strokePath(framePen);
            traceSchematicPoints(canvasGraphics, [[x, bottom], [dashRight, bottom]], false);
            canvasGraphics.strokePath(framePen);
        }
        for (var y = top; y < bottom; y += dashStep) {
            var dashBottom = Math.min(y + SCHEMATIC_GROUP_FRAME_DASH[0], bottom);
            traceSchematicPoints(canvasGraphics, [[left, y], [left, dashBottom]], false);
            canvasGraphics.strokePath(framePen);
            traceSchematicPoints(canvasGraphics, [[right, y], [right, dashBottom]], false);
            canvasGraphics.strokePath(framePen);
        }
    }

    /**
     * まとまりの左上に、文字の札（番号など）を描く（札より小さい図形には描かない）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Object} unit - まとまり
     * @param {string} badgeText - 札の文字
     * @param {number} shiftX - 右へずらす量（px）
     * @param {number} shiftY - 下へずらす量（px）
     * @param {Object} colors - getSchematicColors() の戻り値
     * @returns {void}
     */
    function drawSchematicBadge(canvasGraphics, unit, badgeText, shiftX, shiftY, colors) {
        var badgeFont = getThumbnailFont(canvasGraphics, SCHEMATIC_BADGE_FONT_SIZE);
        var badgeTextSize = measureThumbnailText(canvasGraphics, badgeText, badgeFont);
        var badgeWidth = badgeTextSize[0] + SCHEMATIC_BADGE_PADDING[0] * 2, badgeHeight = badgeTextSize[1] + SCHEMATIC_BADGE_PADDING[1] * 2;
        if (unit.canvasBox.right - unit.canvasBox.left < badgeWidth && unit.canvasBox.bottom - unit.canvasBox.top < badgeHeight) return;
        var badgeLeft = unit.canvasBox.left + shiftX, badgeTop = unit.canvasBox.top + shiftY;
        fillThumbnailRect(canvasGraphics, badgeLeft, badgeTop, badgeWidth, badgeHeight, unit.isGroup ? colors.groupFrame : colors.outline);
        canvasGraphics.drawString(badgeText, canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, colors.background, 1),
            badgeLeft + SCHEMATIC_BADGE_PADDING[0], badgeTop + SCHEMATIC_BADGE_PADDING[1], badgeFont);
    }

    // 模式図（再利用パーツ）ここまで / End of the reusable schematic

    // 模式図から1つ選ぶ（再利用パーツ） / Schematic picker (reusable)

    /**
     * オブジェクトの模式図を描き、クリックで1つ選べるようにする
     * @param {Window|Panel|Group} parent - 追加先
     * @param {PageItem[]} items - 選ぶ対象（選択と同じ、前面→背面の順）
     * @param {number[]} canvasSize - 描画域の [幅, 高さ]（px）
     * @param {Object} [pickerOptions] - selectedIndex（最初に選んでおく番号）/ badgeText（選んだ図形に付ける札の文字）/ onChange（選び直したときに番号を渡して呼ぶ関数）
     * @returns {{canvas: Group, getIndex: Function, setIndex: Function}} canvas＝描画域、getIndex()＝選んでいる番号（描けるものが無ければ -1）、setIndex(index)＝選び直す（onChange は呼ばない）
     */
    function addSchematicPicker(parent, items, canvasSize, pickerOptions) {
        var settings = pickerOptions || {};
        var colors = getSchematicColors();
        var units = collectSchematicUnits(items);
        var allShapes = [];
        var i;
        for (i = 0; i < units.length; i++) allShapes = allShapes.concat(units[i].shapes);
        if (units.length > 0) fitSchematicToCanvas(allShapes, canvasSize);
        for (i = 0; i < units.length; i++) units[i].canvasBox = getSchematicCanvasBox(units[i].shapes, units[i].isGroup);
        var selectedUnit = findUnitByIndex(settings.selectedIndex) || units[0] || null;

        var pickerCanvas = addThumbnailCanvas(parent, canvasSize, function (canvasGraphics, canvasWidth, canvasHeight) {
            fillThumbnailRect(canvasGraphics, 0, 0, canvasWidth, canvasHeight, colors.background);
            for (var j = 0; j < units.length; j++) {
                /* グループの地色は、ほかの図形を隠さないようにいちばん背面に描く / group fills go at the back so they hide nothing */
                if (units[j].isGroup) fillBox(canvasGraphics, units[j].canvasBox);
            }
            for (var k = 0; k < units.length; k++) {
                if (units[k] !== selectedUnit) drawUnitShapes(canvasGraphics, units[k], 1);
            }
            /* 選んだものは、ほかに隠れないようにいちばん前面に太い輪郭で描く / the chosen one goes on top with a thick outline */
            if (selectedUnit) {
                drawUnitShapes(canvasGraphics, selectedUnit, 3);
                if (settings.badgeText) drawSchematicBadge(canvasGraphics, selectedUnit, settings.badgeText, 0, 0, colors);
            }
            strokeThumbnailRect(canvasGraphics, 0, 0, canvasWidth, canvasHeight, colors.frame);
        });
        pickerCanvas.addEventListener("mousedown", function (mouseEvent) {
            var clickedUnit = findUnitAtPoint(mouseEvent.clientX, mouseEvent.clientY);
            if (!clickedUnit || clickedUnit === selectedUnit) return;
            selectedUnit = clickedUnit;
            redrawThumbnailCanvas(pickerCanvas);
            if (settings.onChange) settings.onChange(selectedUnit.itemIndex);
        });

        function fillBox(canvasGraphics, box) {
            fillThumbnailRect(canvasGraphics, box.left, box.top, box.right - box.left, box.bottom - box.top, colors.groupFill);
        }

        function drawUnitShapes(canvasGraphics, unit, outlineWidth) {
            if (unit.isGroup) drawSchematicGroupFrame(canvasGraphics, unit, 0, 0, colors, outlineWidth);
            for (var n = 0; n < unit.shapes.length; n++) drawSchematicShape(canvasGraphics, unit.shapes[n], colors, outlineWidth, colors.outline);
        }

        function findUnitByIndex(itemIndex) {
            for (var n = 0; n < units.length; n++) {
                if (units[n].itemIndex === itemIndex) return units[n];
            }
            return null;
        }

        /* 前面のものから探す。図形に当たらなければ、グループの枠の中のアキも当たりにする
           Search from the front; if no shape is hit, the space inside a group frame counts too */
        function findUnitAtPoint(x, y) {
            var n;
            for (n = units.length - 1; n >= 0; n--) {
                for (var m = 0; m < units[n].shapes.length; m++) {
                    if (isPointNearSchematicShape(units[n].shapes[m], x, y)) return units[n];
                }
            }
            for (n = units.length - 1; n >= 0; n--) {
                var box = units[n].canvasBox;
                if (units[n].isGroup && x >= box.left && x <= box.right && y >= box.top && y <= box.bottom) return units[n];
            }
            return null;
        }

        return {
            canvas: pickerCanvas,
            getIndex: function () { return selectedUnit ? selectedUnit.itemIndex : -1; },
            setIndex: function (itemIndex) {
                selectedUnit = findUnitByIndex(itemIndex) || selectedUnit;
                redrawThumbnailCanvas(pickerCanvas);
            }
        };
    }

    // 模式図から1つ選ぶ（再利用パーツ）ここまで / End of the reusable schematic picker

    // =========================================
    // 境界の計測 / Bounds measuring
    // =========================================

    /**
     * オブジェクトの境界を { width, height, left, top } で返す（クリップグループはマスクで測る）
     * @param {PageItem} pageItem - 対象
     * @param {boolean} useVisibleBounds - プレビュー境界を使うなら true
     * @returns {{width: number, height: number, left: number, top: number}} 境界
     */
    function getPageItemBoundsObject(pageItem, useVisibleBounds) {
        return boundsArrayToObject(getClipAwareBounds(pageItem, useVisibleBounds));
    }

    /**
     * [左, 上, 右, 下] を { width, height, left, top } にする
     * @param {number[]|null} boundsArray - 境界（null なら 0 の境界）
     * @returns {{width: number, height: number, left: number, top: number}} 境界
     */
    function boundsArrayToObject(boundsArray) {
        if (!boundsArray) return { width: 0, height: 0, left: 0, top: 0 };
        return {
            width: boundsArray[2] - boundsArray[0],
            height: boundsArray[1] - boundsArray[3],
            left: boundsArray[0],
            top: boundsArray[1]
        };
    }

    /**
     * 複数のオブジェクトを包む境界を { width, height, left, top } で返す（クリップグループはマスクで測る）
     * @param {PageItem[]} pageItems - 対象
     * @param {boolean} useVisibleBounds - プレビュー境界を使うなら true
     * @returns {{width: number, height: number, left: number, top: number}} 境界（空なら 0）
     */
    function getBoundsFromItems(pageItems, useVisibleBounds) {
        return boundsArrayToObject(getClipAwareUnionBounds(pageItems, useVisibleBounds));
    }

    /**
     * アウトライン境界で計測すべきテキストを含むか（テキスト、またはテキストを含むグループ）
     * @param {PageItem} pageItem - 対象
     * @returns {boolean} 含むなら true
     */
    function containsTextForOutlineBounds(pageItem) {
        if (!pageItem) return false;
        return collectSelectionTextFrames(pageItem, { textRangeToFrame: false, unique: false }).length > 0;
    }

    /**
     * 計測用に複製したグループの中のテキストをアウトライン化する（グループ自体は残る）
     * @param {GroupItem} groupItem - 複製したグループ
     * @returns {void}
     */
    function outlineTextFramesInGroupDuplicate(groupItem) {
        var textFrames = collectSelectionTextFrames(groupItem.pageItems, { unique: false });
        for (var i = textFrames.length - 1; i >= 0; i--) {
            if (textFrames[i] && textFrames[i].isValid) {
                textFrames[i].createOutline();
            }
        }
    }

    /**
     * 計測用の一時オブジェクトを削除する（ロック・非表示を解いてから）
     * @param {PageItem[]} pageItems - 削除するオブジェクト
     * @returns {void}
     */
    function removeItemsSafe(pageItems) {
        if (!pageItems || pageItems.length === 0) return;
        for (var i = pageItems.length - 1; i >= 0; i--) {
            /* 無効になった参照もあるので1操作ずつ守る / Guard each step; some references may be stale */
            try {
                pageItems[i].locked = false;
            } catch (e) { }
            try {
                pageItems[i].hidden = false;
            } catch (e) { }
            try {
                pageItems[i].remove();
            } catch (e) { }
        }
    }

    /**
     * キャッシュキー用に座標を丸める
     * @param {number} coordinate - 座標
     * @returns {number} 小数第3位までに丸めた値
     */
    function roundCacheCoord(coordinate) {
        return Math.round(coordinate * 1000) / 1000;
    }

    /**
     * ドキュメントの選択を配列にコピーする（doc.selection はライブ参照になりうるため）
     * @param {Document} doc - 対象ドキュメント
     * @returns {PageItem[]} 選択のコピー（選択なしなら空配列）
     */
    function copySelectionItems(doc) {
        var copiedItems = [];
        var currentSelection = doc.selection;
        if (!currentSelection) return copiedItems;
        for (var i = 0; i < currentSelection.length; i++) copiedItems.push(currentSelection[i]);
        return copiedItems;
    }

    /**
     * 各オブジェクトのサイズと位置を控える
     * @param {PageItem[]} pageItems - 対象
     * @returns {Array<{item: PageItem, width: number, height: number, left: number, top: number}>} 控え
     */
    function captureItemStates(pageItems) {
        var itemStates = [];
        for (var i = 0; i < pageItems.length; i++) {
            var pageItem = pageItems[i];
            itemStates.push({
                item: pageItem,
                width: pageItem.width,
                height: pageItem.height,
                left: pageItem.left,
                top: pageItem.top
            });
        }
        return itemStates;
    }

    // =========================================
    // リサイズの基本操作 / Resize primitives
    // =========================================

    /**
     * 現在の長さを目標の長さにする倍率（%）を返す
     * @param {number} currentLength - 現在の長さ
     * @param {number} targetLength - 目標の長さ
     * @returns {number} 倍率（%）
     */
    function getScalePercent(currentLength, targetLength) {
        return (targetLength / currentLength) * 100;
    }

    /**
     * モードに応じて基準とする1辺の長さを返す（長辺／短辺／幅／高さ）
     * @param {{width: number, height: number}} bounds - 境界
     * @param {Object} mode - getSelectedResizeMode() の戻り値
     * @returns {number} 辺の長さ
     */
    function measureSide(bounds, mode) {
        if (mode.isLong) return Math.max(bounds.width, bounds.height);
        if (mode.isShort) return Math.min(bounds.width, bounds.height);
        return mode.isWidth ? bounds.width : bounds.height;
    }

    /**
     * 片辺のみをスケールする（基準点は左上、線幅は変えない）
     * 引数を省略した 2 引数版は基準点が中心になり、他モード（TOPLEFT）と挙動が食い違うため、常に明示指定する。
     * @param {PageItem} pageItem - 対象
     * @param {boolean} isWidth - 幅なら true、高さなら false
     * @param {number} scalePct - 倍率（%）
     * @returns {void}
     */
    function resizeOneSide(pageItem, isWidth, scalePct) {
        var scaleX = isWidth ? scalePct : 100;
        var scaleY = isWidth ? 100 : scalePct;
        pageItem.resize(scaleX, scaleY, true, true, true, true, 100, Transformation.TOPLEFT);
    }

    /**
     * 目標サイズへリサイズする。除数 0（線のみ・空テキスト等）は Infinity 回避のため 100%＝現状維持とする
     * 線幅倍率は呼び出し側が明示する（省略時は 100%＝据え置き）。scaleW を流用すると、
     * 線幅を変えていない片辺のみのリサイズを戻すときに線幅だけが縮んでいく。
     * ※ 幅/高さが 0 の要素は resize では拡大できないため「厳密復元」ではなく現状スキップに近い（実用上は許容）
     * @param {PageItem} pageItem - 対象
     * @param {number} targetWidth - 目標の幅
     * @param {number} targetHeight - 目標の高さ
     * @param {number} [lineScalePct] - 線幅の倍率（%）
     * @returns {void}
     */
    function resizeItemToSize(pageItem, targetWidth, targetHeight, lineScalePct) {
        var scaleW = (targetWidth === 0 || pageItem.width === 0) ? 100 : (targetWidth / pageItem.width) * 100;
        var scaleH = (targetHeight === 0 || pageItem.height === 0) ? 100 : (targetHeight / pageItem.height) * 100;
        var lineScale = (typeof lineScalePct === "number") ? lineScalePct : 100;
        pageItem.resize(scaleW, scaleH, true, true, true, true, lineScale, Transformation.TOPLEFT);
    }

    // =========================================
    // キーオブジェクトの検出 / Key object detection
    // =========================================
    /* Illustrator の DOM にキーオブジェクトを示すプロパティは無いため、整列コマンドで実測して特定する。
       キーオブジェクトが設定されていると、どの向きに整列してもそのオブジェクトだけは動かない。
       左右上下の4方向すべてで動かなかったものだけを採用する。1方向だけだと「たまたま端にいた
       オブジェクト」を拾ってしまうが、4方向すべての端を兼ねることは（同一バウンズでない限り）無い。
       候補が0個または2個以上のときは判定不能として null を返し、UI 側で模式図から選んでもらう。
       Illustrator exposes no key-object property, so probe it: run the align commands and see
       which item stays put in all four directions. Ambiguous results yield null,
       and the user picks one in the schematic instead. */

    /* 整列後の位置差をどこまで「動いていない」とみなすか（pt） / Move tolerance in points */
    var KEY_DETECT_TOLERANCE_PT = 0.001;

    /**
     * 選択オブジェクトからキーオブジェクトを検出する
     * @param {PageItem[]} pageItems - 判定対象のオブジェクト
     * @returns {PageItem|null} キーオブジェクト。判定できないときは null
     */
    function detectKeyObject(pageItems) {
        if (!pageItems || pageItems.length < 2) return null;
        var alignCommands = ["Horizontal Align Left", "Horizontal Align Right", "Vertical Align Top", "Vertical Align Bottom"];
        var stayedPut = [];
        for (var i = 0; i < pageItems.length; i++) stayedPut.push(true);

        for (var commandIndex = 0; commandIndex < alignCommands.length; commandIndex++) {
            var savedPositions = [];
            for (var j = 0; j < pageItems.length; j++) savedPositions.push([pageItems[j].left, pageItems[j].top]);
            app.redraw(); /* executeMenuCommand は直前の DOM 変更が反映されていないと空振りする / the command misfires without a redraw */
            app.executeMenuCommand(alignCommands[commandIndex]);
            for (var k = 0; k < pageItems.length; k++) {
                if (Math.abs(pageItems[k].left - savedPositions[k][0]) > KEY_DETECT_TOLERANCE_PT ||
                    Math.abs(pageItems[k].top - savedPositions[k][1]) > KEY_DETECT_TOLERANCE_PT) {
                    stayedPut[k] = false;
                }
                /* 整列は検出のための試行なので、その場で元の位置へ戻す / Undo the probe move right away */
                pageItems[k].left = savedPositions[k][0];
                pageItems[k].top = savedPositions[k][1];
            }
        }
        app.redraw();

        var keyCandidate = null;
        for (var m = 0; m < pageItems.length; m++) {
            if (!stayedPut[m]) continue;
            if (keyCandidate !== null) return null; /* 複数残った＝判定不能 / more than one left: ambiguous */
            keyCandidate = pageItems[m];
        }
        return keyCandidate;
    }

    // =========================================
    // 整列の座標 / Alignment edges
    // =========================================

    /* 境界から各辺・中心の座標を取り出す関数 / Accessors for each edge and center of a bounds object */
    var EDGE_OF = {
        left: function (bounds) { return bounds.left; },
        right: function (bounds) { return bounds.left + bounds.width; },
        centerX: function (bounds) { return bounds.left + bounds.width / 2; },
        top: function (bounds) { return bounds.top; },
        bottom: function (bounds) { return bounds.top - bounds.height; },
        centerY: function (bounds) { return bounds.top - bounds.height / 2; }
    };

    /* X 座標を動かす辺 / Edges that move along X */
    var HORIZONTAL_EDGES = { left: true, right: true, centerX: true };

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * ダイアログを表示し、選択オブジェクトのリサイズと整列を行う
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }
        var doc = app.activeDocument;
        var rulerUnit = getUnitInfo();
        var unitLabel = rulerUnit.label;

        if (!doc.selection || doc.selection.length === 0) {
            alert(getLabel("alert.selectObject"));
            return;
        }
        /* doc.selection はライブ参照になりうるため、配列にコピーして固定する / Freeze the selection into an array */
        var targetItems = copySelectionItems(doc);
        var originalStates = captureItemStates(targetItems);
        var resizeBaseStates = [];

        /* 直近の変形で線幅に掛けた倍率（%）。並びは originalStates と同じ。
           片辺のみは線幅を変えない（100%）ので、復元時に一律 scaleW を掛けると線幅だけがずれていく。
           Line-width percentage applied by the last transform, per item (same order as originalStates). */
        var appliedLineScales = [];
        resetAppliedLineScales();

        var keyObject = null;
        try {
            keyObject = detectKeyObject(targetItems);
        } catch (e) {
            /* 検出に失敗しても続行する（模式図で選べる）/ Keep going; the key object can be chosen in the schematic */
            $.writeln("SmartObjectResizer: キーオブジェクトの検出に失敗 / key object detection failed — " + e);
            keyObject = null;
        }

        /* アウトライン計測のキャッシュ / Outline measurement cache */
        var outlineBoundsCache = {};
        var outlineBoundsCacheSeq = 1;
        var outlineIdMap = [];

        /* 確定／破棄の判定は dialog.show() の戻り値に一本化する。
           ボタンの onClick だけで復元すると、ESC キーやウィンドウの閉じるボタンでは
           onClick が発火しないため、プレビュー中の変形がそのまま確定してしまう。
           Deciding commit vs. discard from the return value of show() (not from the button
           handlers) is what makes ESC / the window close box behave as a real cancel. */
        var DIALOG_RESULT_OK = 1;
        var DIALOG_RESULT_CANCEL = 2;

        /* ダイアログのコントロール（buildDialog で作る）/ Dialog controls, created in buildDialog() */
        var keepRatioRadio, oneSideOnlyRadio;
        var allRadioButtons = [];       /* 基準ラジオのみ（縦横比保持／片辺のみは含まない）/ base radios only */
        var resizeBaseRadioGroups = []; /* [最大, 最小, キーオブジェクト, 指定サイズ, 基準辺, 面積, アートボード, 裁ち落とし] */
        var keyRadios, chooseKeyIcon, baseRadios, areaRadios;
        var fixedWidthRadio, fixedHeightRadio, fixedSizeInput;
        var textOutlineBoundsCheck, previewBoundsCheck;
        var alignLeftCheck, alignCenterCheck, alignRightCheck, verticalEvenCheck, verticalZeroGapCheck;
        var alignTopCheck, alignMiddleCheck, alignBottomCheck, horizontalEvenCheck, horizontalZeroGapCheck;
        var alignAxes = [];

        var resizeDialog = buildDialog();
        addVersionFooter(resizeDialog);
        prepareDialogWindow(resizeDialog, SCRIPT_NAME);
        var dialogResult = resizeDialog.show();
        if (dialogResult !== DIALOG_RESULT_OK) {
            /* キャンセル／ESC／ウィンドウを閉じる: プレビュー中の変形をすべて破棄 / Discard every preview transform */
            restoreOriginalState();
        }

        // -----------------------------------------
        // ダイアログ / Dialog
        // -----------------------------------------

        /**
         * ダイアログを組み立てる
         * @returns {Window} ダイアログ
         */
        function buildDialog() {
            var dialogWindow = new Window("dialog", getLabel("dialog.title"));
            setupWindow(dialogWindow);

            dialogWindow.onShow = onDialogShow;

            addAspectModeGroup(dialogWindow);

            var columnsGroup = dialogWindow.add("group");
            columnsGroup.orientation = "row";
            columnsGroup.alignChildren = ["top", "top"]; /* 左右ペインを上揃えに / top-align both panes */
            columnsGroup.spacing = COLUMN_SPACING;

            /* 左ペイン（リサイズ基準と計測オプション）。余白は dialogWindow.margins と columnsGroup.spacing で管理 */
            var leftPane = columnsGroup.add("group");
            leftPane.orientation = "column";
            leftPane.alignChildren = ["left", "top"];
            addResizeBasePanel(leftPane);
            addMeasureOptions(leftPane);

            /* 右ペイン（整列）/ Right pane: alignment */
            var rightPane = columnsGroup.add("group");
            rightPane.orientation = "column";
            rightPane.alignChildren = ["fill", "top"];
            addAlignPanels(rightPane);
            bindAlignChecks();

            /* フッター（左=リセット / 右=キャンセル・OK）/ Footer (left: Reset, right: Cancel / OK) */
            var buttonRow = addButtonRow(dialogWindow);
            var btnReset = buttonRow.leftGroup.add("button", undefined, getLabel("button.reset"));
            setHelpTip(btnReset, getLabel("tooltip.reset"));
            btnReset.onClick = resetToOriginal;

            /* Mac 規約で Cancel → OK の順 / Cancel then OK, per macOS convention */
            var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
            btnCancel.onClick = function () {
                dialogWindow.close(DIALOG_RESULT_CANCEL);
            };

            var btnOK = buttonRow.rightGroup.add("button", undefined, "OK", { name: "ok" });
            btnOK.onClick = function () {
                /* 確定（一時グループを使わないので親階層の復元処理は不要）/ Commit; no temporary groups to unwind */
                dialogWindow.close(DIALOG_RESULT_OK);
            };
            return dialogWindow;
        }

        /**
         * 表示時：UI 状態を初期化し、元の状態へ戻す（基準が選択済みならそのモードを1回だけ反映）
         * 基準は初期未選択なので applyResizeBySelection() は何もしない（＝開いた直後は変形しない）。
         * @returns {void}
         */
        function onDialogShow() {
            /* UI 状態の初期化（DOM に触れないので保護不要。失敗したら顕在化させる）/ UI only; failures should surface */
            resetAlignChecks();
            updateInputState();
            updateRadioGroupStates();
            updateTextOutlineOptionState();

            /* 初期プレビュー（DOM 操作）のみ保護。失敗しても表示は継続するが、黙殺せずログに残す / Guard only the DOM work and log failures */
            try {
                resizeFromOriginal();
            } catch (e) {
                $.writeln("SmartObjectResizer: 初期プレビューに失敗 / initial preview failed — " + e);
            }
        }

        /**
         * 「縦横比保持」「片辺のみ」の行を作る
         * @param {Window} dialogWindow - ダイアログ
         * @returns {void}
         */
        function addAspectModeGroup(dialogWindow) {
            var aspectModeGroup = dialogWindow.add("group");
            aspectModeGroup.orientation = "row";
            aspectModeGroup.alignChildren = ["left", "center"];
            aspectModeGroup.margins = [20, 0, 0, 0];
            /* コントロール単体の margins は ScriptUI では無視されるため、間隔は親の spacing で取る
               Per-control margins are ignored in ScriptUI; use the parent group's spacing instead. */
            aspectModeGroup.spacing = 20;
            aspectModeGroup.alignment = ["center", "top"];

            keepRatioRadio = aspectModeGroup.add("radiobutton", undefined, getLabel("radio.keepAspect"));
            oneSideOnlyRadio = aspectModeGroup.add("radiobutton", undefined, getLabel("radio.oneSideOnly"));

            keepRatioRadio.value = true;
            setHelpTip(keepRatioRadio, getLabel("tooltip.keepAspect"));
            setHelpTip(oneSideOnlyRadio, getLabel("tooltip.oneSideOnly"));

            oneSideOnlyRadio.onClick = function () { onRatioModeChanged(true); };
            keepRatioRadio.onClick = function () { onRatioModeChanged(false); };
        }

        /**
         * 「リサイズ基準」パネルを作る
         * @param {Group} leftPane - 追加先の左ペイン
         * @returns {void}
         */
        function addResizeBasePanel(leftPane) {
            var resizeBasePanel = leftPane.add("panel", undefined, getLabel("panel.base"));
            setupPanel(resizeBasePanel, 6);

            var widthHeightLabels = [getLabel("radio.width"), getLabel("radio.height")];
            var maxRadios = addRadioRow(labelText("fieldLabel.max"), widthHeightLabels, resizeBasePanel);
            var minRadios = addRadioRow(labelText("fieldLabel.min"), widthHeightLabels, resizeBasePanel);
            keyRadios = addRadioRow(labelText("fieldLabel.key"), widthHeightLabels, resizeBasePanel);
            var fixedRadios = addFixedSizeRows(labelText("fieldLabel.fixed"), widthHeightLabels, resizeBasePanel);
            baseRadios = addRadioRow(labelText("fieldLabel.base"), [getLabel("radio.longSide"), getLabel("radio.shortSide")], resizeBasePanel);
            areaRadios = addRadioRow(labelText("fieldLabel.area"), [getLabel("radio.areaMax"), getLabel("radio.areaMin")], resizeBasePanel);
            resizeBasePanel.add("statictext", undefined, "  ───────────────  ");
            var artboardRadios = addRadioRow(labelText("fieldLabel.artboard"), widthHeightLabels, resizeBasePanel);
            var bleedRadios = addRadioRow(labelText("fieldLabel.bleed"), widthHeightLabels, resizeBasePanel);

            /* 基準が決まっていれば濃く、決まっていなければ薄く描く / solid when a key object is set, lighter when not */
            chooseKeyIcon = addIconButton(keyRadios[0].parent, KEY_ICON_SIZE, function (iconGraphics, iconWidth, iconHeight, iconColor) {
                var isUnset = !keyObject && isIconButtonEnabledInTree(chooseKeyIcon);
                drawKeyIcon(iconGraphics, iconWidth, iconHeight, isUnset ? KEY_ICON_UNSET_COLOR : iconColor);
            });
            /* mousedown で開くと、離したときのイベントが閉じたあとの欄に届くので mouseup で開く（onClick は mousedown で呼ばれる）
               Open on mouseup so the release does not land on another control; the part calls onClick on mousedown */
            chooseKeyIcon.addEventListener("mouseup", function () {
                if (!isIconButtonEnabledInTree(chooseKeyIcon)) return;
                if (chooseKeyObject() && (keyRadios[0].value || keyRadios[1].value)) reapplyCurrentSelection();
            });
            /* 1つだけの選択では基準を選べないので、この行だけディムする / Dim the key row when only one object is selected */
            keyRadios[0].parent.enabled = targetItems.length > 1;

            resizeBaseRadioGroups.push(maxRadios, minRadios, keyRadios, fixedRadios, baseRadios, areaRadios, artboardRadios, bleedRadios);

            /* 意味が自明でない基準にツールチップを設定（最大／最小／指定サイズは自明なため付けない）/ Tooltips for non-obvious bases */
            updateKeyTooltip();
            setHelpTip(baseRadios, getLabel("tooltip.base"));
            setHelpTip(areaRadios, getLabel("tooltip.area"));
            setHelpTip(artboardRadios, getLabel("tooltip.artboard"));
            setHelpTip(bleedRadios, getLabel("tooltip.bleed"));

            /* 初期状態ではどの基準も選択しない（開いた直後は変形しない）/ No base is selected initially, so opening performs no transform */
            for (var i = 0; i < allRadioButtons.length; i++) {
                allRadioButtons[i].onClick = onResizeBaseRadioClick;
            }
        }

        /**
         * 「キーオブジェクト」のラジオと鍵のアイコンのツールチップを、今の状態に合わせる
         * @returns {void}
         */
        function updateKeyTooltip() {
            var tooltipKey = keyObject ? "key" : (targetItems.length > 1 ? "keyNone" : "keyUnavailable");
            setHelpTip(keyRadios, getLabel("tooltip." + tooltipKey));
            setHelpTip(chooseKeyIcon, getLabel(keyObject ? "tooltip.changeKey" : "tooltip.chooseKey"));
        }

        /**
         * 基準にするオブジェクトを、模式図をクリックして選ぶダイアログを出し、keyObject に入れる
         * @returns {boolean} 選んだら true（キャンセルなら false）
         */
        function chooseKeyObject() {
            var keyDialog = new Window("dialog", getLabel("dialog.keyObject"));
            setupWindow(keyDialog);
            keyDialog.add("statictext", undefined, getLabel("text.chooseKey"));

            var currentIndex = 0;
            for (var i = 0; i < targetItems.length; i++) {
                if (targetItems[i] === keyObject) currentIndex = i;
            }
            var keyPicker = addSchematicPicker(keyDialog, targetItems, KEY_CANVAS_SIZE, {
                selectedIndex: currentIndex,
                badgeText: getLabel("text.keyBadge")
            });
            setHelpTip(keyPicker.canvas, getLabel("tooltip.keyCanvas"));

            var keyButtonRow = addButtonRow(keyDialog);
            var btnKeyCancel = keyButtonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
            btnKeyCancel.onClick = function () { keyDialog.close(DIALOG_RESULT_CANCEL); };
            var btnKeyOK = keyButtonRow.rightGroup.add("button", undefined, "OK", { name: "ok" });
            btnKeyOK.onClick = function () { keyDialog.close(DIALOG_RESULT_OK); };
            alignRightOnlyButtonRow(keyButtonRow);

            prepareDialogWindow(keyDialog, SCRIPT_NAME + "_keyObject");
            if (keyDialog.show() !== DIALOG_RESULT_OK || keyPicker.getIndex() < 0) return false;
            keyObject = targetItems[keyPicker.getIndex()];
            updateKeyTooltip();
            /* 自作描画は隠して再表示しないと描き直されない / a custom-drawn group repaints only after hide and show */
            chooseKeyIcon.hide();
            chooseKeyIcon.show();
            return true;
        }

        /**
         * 「ラベル＋ラジオ複数」の1行を作る
         * @param {string} rowLabelText - 行ラベル
         * @param {string[]} optionLabels - ラジオの文言
         * @param {Panel} parentPanel - 追加先
         * @returns {RadioButton[]} 作ったラジオ
         */
        function addRadioRow(rowLabelText, optionLabels, parentPanel) {
            var rowGroup = parentPanel.add("group");
            rowGroup.orientation = "row";
            rowGroup.alignChildren = ["left", "center"];
            addRowLabel(rowGroup, rowLabelText);
            var rowRadios = [];
            for (var i = 0; i < optionLabels.length; i++) {
                var radioButton = rowGroup.add("radiobutton", undefined, optionLabels[i]);
                rowRadios.push(radioButton);
                allRadioButtons.push(radioButton);
            }
            return rowRadios;
        }

        /**
         * 指定サイズの2行（「ラベル＋幅/高さラジオ」と「数値入力＋単位」）を作る
         * @param {string} rowLabelText - 行ラベル
         * @param {string[]} optionLabels - 幅・高さの文言
         * @param {Panel} parentPanel - 追加先
         * @returns {RadioButton[]} 幅・高さのラジオ
         */
        function addFixedSizeRows(rowLabelText, optionLabels, parentPanel) {
            /* 1行目：ラベルとラジオボタン / Row 1: label and radios */
            var sizeHeaderGroup = parentPanel.add("group");
            sizeHeaderGroup.orientation = "row";
            sizeHeaderGroup.alignChildren = ["left", "center"];
            addRowLabel(sizeHeaderGroup, rowLabelText);
            fixedWidthRadio = sizeHeaderGroup.add("radiobutton", undefined, optionLabels[0]);
            fixedHeightRadio = sizeHeaderGroup.add("radiobutton", undefined, optionLabels[1]);
            allRadioButtons.push(fixedWidthRadio, fixedHeightRadio);

            /* 2行目：空ラベル（入力欄の左端をそろえる）と入力欄 / Row 2: blank label and the field */
            var sizeInputGroup = parentPanel.add("group");
            sizeInputGroup.orientation = "row";
            sizeInputGroup.alignChildren = ["left", "center"];
            addRowLabel(sizeInputGroup, "");

            /* 選択オブジェクトの平均幅を初期値に。getReferenceBounds() は pt を返すが、入力欄は定規単位で扱うため必ず換算する。
               換算を忘れると mm 定規で「283」と表示され、そのまま 283mm にリサイズされる。
               Bounds are in points but this field is in ruler units — always convert. */
            var totalWidth = 0;
            for (var i = 0; i < targetItems.length; i++) {
                totalWidth += getReferenceBounds(targetItems[i], true).width;
            }
            var avgWidthPt = targetItems.length > 0 ? (totalWidth / targetItems.length) : 100;
            var avgWidth = ptToUnit(avgWidthPt, rulerUnit);
            /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
            var sizeStepperGroup = sizeInputGroup.add("group");
            sizeStepperGroup.orientation = "row";
            sizeStepperGroup.alignChildren = ["left", "center"];
            sizeStepperGroup.spacing = 0;
            sizeStepperGroup.margins = 0;
            var sizeStepper = addStepper(sizeStepperGroup, function () { return fixedSizeInput; }, {
                step: 1, min: 0,
                /* ∧∨・↑↓では onChange が発火しないので明示的に呼ぶ。中の DOM 操作が失敗しても操作は止めない
                   Fire onChange explicitly; keep stepping alive even if its DOM work fails */
                onStep: function () {
                    try {
                        if (typeof fixedSizeInput.onChange === "function") fixedSizeInput.onChange();
                    } catch (e) { }
                }
            });
            fixedSizeInput = sizeStepperGroup.add("edittext", undefined, avgWidth.toFixed(0));
            fixedSizeInput.characters = 5;
            fixedSizeInput.stepperGroup = sizeStepper;
            bindSteppedArrowKeys(fixedSizeInput, sizeStepper);
            sizeInputGroup.add("statictext", undefined, unitLabel);

            fixedSizeInput.onChange = function () {
                if ((fixedWidthRadio.value || fixedHeightRadio.value) && !isNaN(parseFloat(fixedSizeInput.text))) {
                    /* 片辺のみ／縦横比保持のどちらも applyResizeBySelection() に集約 / Both modes go through applyResizeBySelection() */
                    resizeFromOriginal();
                }
            };
            return [fixedWidthRadio, fixedHeightRadio];
        }

        /**
         * 計測オプション（アウトライン境界／プレビュー境界）のチェックボックスを作る
         * @param {Group} leftPane - 追加先の左ペイン
         * @returns {void}
         */
        function addMeasureOptions(leftPane) {
            var measureOptionsGroup = leftPane.add("group");
            measureOptionsGroup.orientation = "column";
            measureOptionsGroup.alignChildren = ["left", "top"];
            measureOptionsGroup.margins = [0, 5, 0, 0];

            textOutlineBoundsCheck = measureOptionsGroup.add("checkbox", undefined, getLabel("checkbox.textOutlineBounds"));
            textOutlineBoundsCheck.value = false;
            textOutlineBoundsCheck.onClick = onMeasureOptionChanged;
            setHelpTip(textOutlineBoundsCheck, getLabel("tooltip.textOutline"));

            previewBoundsCheck = measureOptionsGroup.add("checkbox", undefined, getLabel("checkbox.previewBounds"));
            previewBoundsCheck.value = true;
            previewBoundsCheck.onClick = onMeasureOptionChanged;
            setHelpTip(previewBoundsCheck, getLabel("tooltip.preview"));

            updateTextOutlineOptionState();
        }

        /**
         * 整列（横）・整列（縦）のパネルを作る
         * 横位置パネルは左/中央/右＋縦方向の分配、縦位置パネルは上/中央/下＋横方向の分配
         * @param {Group} rightPane - 追加先の右ペイン
         * @returns {void}
         */
        function addAlignPanels(rightPane) {
            var hAlignPanel = rightPane.add("panel", undefined, getLabel("panel.hAlign"));
            setupPanel(hAlignPanel, 6);
            alignLeftCheck = hAlignPanel.add("checkbox", undefined, getLabel("checkbox.alignLeft"));
            alignCenterCheck = hAlignPanel.add("checkbox", undefined, getLabel("checkbox.alignCenter"));
            alignRightCheck = hAlignPanel.add("checkbox", undefined, getLabel("checkbox.alignRight"));
            addSpacer(hAlignPanel, 5); /* 「均等」の上の余白（整列⇔分配の区切り）/ gap between align and distribute */
            verticalEvenCheck = hAlignPanel.add("checkbox", undefined, getLabel("checkbox.alignEven"));
            verticalZeroGapCheck = hAlignPanel.add("checkbox", undefined, getLabel("checkbox.alignZero"));
            setHelpTip(verticalEvenCheck, getLabel("tooltip.alignEven"));
            setHelpTip(verticalZeroGapCheck, getLabel("tooltip.alignZero"));

            var vAlignPanel = rightPane.add("panel", undefined, getLabel("panel.vAlign"));
            setupPanel(vAlignPanel, 6);
            alignTopCheck = vAlignPanel.add("checkbox", undefined, getLabel("checkbox.alignTop"));
            alignMiddleCheck = vAlignPanel.add("checkbox", undefined, getLabel("checkbox.alignMiddle"));
            alignBottomCheck = vAlignPanel.add("checkbox", undefined, getLabel("checkbox.alignBottom"));
            addSpacer(vAlignPanel, 5); /* 「均等」の上の余白（整列⇔分配の区切り）/ gap between align and distribute */
            horizontalEvenCheck = vAlignPanel.add("checkbox", undefined, getLabel("checkbox.alignEven"));
            horizontalZeroGapCheck = vAlignPanel.add("checkbox", undefined, getLabel("checkbox.alignZero"));
            setHelpTip(horizontalEvenCheck, getLabel("tooltip.alignEven"));
            setHelpTip(horizontalZeroGapCheck, getLabel("tooltip.alignZero"));
        }

        /**
         * 整列の定義テーブルを作り、クリック時の処理と有効・無効を設定する
         * テーブルは onClick の割り当てと再適用の唯一のソース。minItems はその整列が成立する最小オブジェクト数
         * （「均等」は両端を固定して間を分けるので3個以上、「0間隔」は2個以上）。
         * minItems を有効・無効にも反映しないと、2個選択で「均等」をチェックできるのに何も起きない。
         * @returns {void}
         */
        function bindAlignChecks() {
            alignAxes = [
                /* 横位置（X座標を変更）: 左 / 中央 / 右 / 横均等 / 横0 / Horizontal (moves X) */
                [
                    { check: alignLeftCheck,         minItems: 1, apply: function () { alignToExtremeEdge("left", false); } },
                    { check: alignCenterCheck,       minItems: 1, apply: function () { alignToSelectionCenter("centerX"); } },
                    { check: alignRightCheck,        minItems: 1, apply: function () { alignToExtremeEdge("right", true); } },
                    { check: horizontalEvenCheck,    minItems: 3, apply: function () { distributeHorizontal(true); } },
                    { check: horizontalZeroGapCheck, minItems: 2, apply: function () { distributeHorizontal(false); } }
                ],
                /* 縦位置（Y座標を変更）: 上 / 中央 / 下 / 均等 / 0 / Vertical (moves Y) */
                [
                    { check: alignTopCheck,        minItems: 1, apply: function () { alignToExtremeEdge("top", true); } },
                    { check: alignMiddleCheck,     minItems: 1, apply: function () { alignToSelectionCenter("centerY"); } },
                    { check: alignBottomCheck,     minItems: 1, apply: function () { alignToExtremeEdge("bottom", false); } },
                    { check: verticalEvenCheck,    minItems: 3, apply: function () { distributeVertical(true); } },
                    { check: verticalZeroGapCheck, minItems: 2, apply: function () { distributeVertical(false); } }
                ]
            ];

            for (var i = 0; i < alignAxes.length; i++) {
                var axisEntries = alignAxes[i];
                for (var j = 0; j < axisEntries.length; j++) {
                    var siblingChecks = [];
                    for (var k = 0; k < axisEntries.length; k++) {
                        if (k !== j) siblingChecks.push(axisEntries[k].check);
                    }
                    axisEntries[j].check.onClick = makeAlignHandler(axisEntries[j].check, siblingChecks);
                    axisEntries[j].check.enabled = targetItems.length >= axisEntries[j].minItems;
                }
            }
        }

        // -----------------------------------------
        // UI の状態 / UI state
        // -----------------------------------------

        /**
         * 整列チェックボックスをすべてオフにする
         * @returns {void}
         */
        function resetAlignChecks() {
            for (var i = 0; i < alignAxes.length; i++) {
                for (var j = 0; j < alignAxes[i].length; j++) alignAxes[i][j].check.value = false;
            }
        }

        /**
         * 「片辺のみ」のとき基準辺（長辺／短辺）と面積をディムする
         * アートボード／裁ち落としは片辺スケールにも対応するため常に有効のままにする。
         * @returns {void}
         */
        function updateRadioGroupStates() {
            var keepAspectOnly = !oneSideOnlyRadio.value;
            baseRadios[0].parent.enabled = keepAspectOnly;
            areaRadios[0].parent.enabled = keepAspectOnly;
        }

        /**
         * 指定サイズ（幅/高さ）が選択されているときだけ入力欄を有効にする
         * @returns {void}
         */
        function updateInputState() {
            var isFixedSize = !!(fixedWidthRadio.value || fixedHeightRadio.value);
            fixedSizeInput.enabled = isFixedSize;
            fixedSizeInput.stepperGroup.enabled = isFixedSize;
            redrawSteppersIn(fixedSizeInput.stepperGroup);
        }

        /**
         * 選択にテキストがあるときだけ「テキストをアウトライン境界で計測」を有効にしてオンにする
         * @returns {void}
         */
        function updateTextOutlineOptionState() {
            var hasText = false;
            for (var i = 0; i < targetItems.length; i++) {
                if (containsTextForOutlineBounds(targetItems[i])) {
                    hasText = true;
                    break;
                }
            }

            if (hasText) {
                textOutlineBoundsCheck.enabled = true;
                textOutlineBoundsCheck.value = true;
            } else {
                textOutlineBoundsCheck.value = false;
                textOutlineBoundsCheck.enabled = false;
            }
        }

        /**
         * 「片辺のみ」でディムされる基準（基準辺／面積）の選択を解除する
         * ディムするだけだと value が残り、getSelectedResizeMode() が enabled を見ないため
         * 「片辺のみのはずが縦横比保持でリサイズされる」状態になる。
         * @returns {void}
         */
        function clearDimmedBaseSelections() {
            var dimmedGroups = [baseRadios, areaRadios];
            for (var groupIndex = 0; groupIndex < dimmedGroups.length; groupIndex++) {
                for (var radioIndex = 0; radioIndex < dimmedGroups[groupIndex].length; radioIndex++) {
                    dimmedGroups[groupIndex][radioIndex].value = false;
                }
            }
        }

        /**
         * 選択中のラジオからリサイズモードをフラグ付きで取得する
         * @returns {Object|null} モード。基準が未選択なら null
         */
        function getSelectedResizeMode() {
            for (var groupIndex = 0; groupIndex < resizeBaseRadioGroups.length; groupIndex++) {
                var sideIndex = -1;
                if (resizeBaseRadioGroups[groupIndex][0].value) sideIndex = 0;
                else if (resizeBaseRadioGroups[groupIndex][1].value) sideIndex = 1;
                if (sideIndex < 0) continue;
                return {
                    isWidth: sideIndex === 0,
                    isMax: groupIndex === 0,
                    isMin: groupIndex === 1,
                    isKey: groupIndex === 2,
                    isFixed: groupIndex === 3,
                    isLong: groupIndex === 4 && sideIndex === 0,
                    isShort: groupIndex === 4 && sideIndex === 1,
                    isArea: groupIndex === 5,
                    isAreaMax: groupIndex === 5 && sideIndex === 0,
                    isArtboard: groupIndex === 6,
                    isBleed: groupIndex === 7
                };
            }
            return null;
        }

        // -----------------------------------------
        // イベント / Events
        // -----------------------------------------

        /**
         * 縦横比保持／片辺のみを切り替える（有効・無効の切り替えは updateRadioGroupStates() が担当）
         * @param {boolean} useOneSideOnly - 片辺のみなら true
         * @returns {void}
         */
        function onRatioModeChanged(useOneSideOnly) {
            keepRatioRadio.value = !useOneSideOnly;
            oneSideOnlyRadio.value = useOneSideOnly;

            if (useOneSideOnly) clearDimmedBaseSelections();
            reapplyCurrentSelection();
        }

        /**
         * 基準ラジオのクリック：他の基準ラジオをオフにしてから再適用する（this はクリックしたラジオ）
         * @returns {void}
         */
        function onResizeBaseRadioClick() {
            /* キーオブジェクトが決まっていなければ、先に模式図で選ぶ。やめたときは、今までの基準のままにする
               Without a key object, choose one first; on cancel, keep the current base */
            if (!keyObject && (this === keyRadios[0] || this === keyRadios[1]) && !chooseKeyObject()) {
                this.value = false;
                return;
            }
            for (var i = 0; i < allRadioButtons.length; i++) {
                if (allRadioButtons[i] !== this) {
                    allRadioButtons[i].value = false;
                }
            }
            reapplyCurrentSelection();
        }

        /**
         * 計測オプション（アウトライン境界／プレビュー境界）の切り替え
         * @returns {void}
         */
        function onMeasureOptionChanged() {
            resetAlignChecks();
            resizeFromOriginal();
        }

        /**
         * 整列チェックのクリック処理を作る
         * ON なら同一軸の兄弟を OFF にし、基準状態へ戻してから、チェック中の整列を両軸まとめて再適用する。
         * restoreResizeBaseState() は left/top を両方戻すため、自分の軸だけ再適用するともう一方の軸の整列が消える。
         * @param {Checkbox} alignCheck - クリックされたチェックボックス
         * @param {Checkbox[]} siblingChecks - 同じ軸の他のチェックボックス
         * @returns {Function} onClick に設定する関数
         */
        function makeAlignHandler(alignCheck, siblingChecks) {
            return function () {
                if (alignCheck.value) {
                    for (var i = 0; i < siblingChecks.length; i++) siblingChecks[i].value = false;
                }
                restoreResizeBaseState();
                reapplyActiveAlignments();
            };
        }

        /**
         * リセット：基準ラジオ・整列チェック・基準状態をすべて解除し、UI と実状態を初期状態にそろえる
         * resizeBaseStates を消さないと、この後に整列をクリックしたとき
         * restoreResizeBaseState() がリセット前のリサイズ結果を復元してしまう。
         * @returns {void}
         */
        function resetToOriginal() {
            for (var i = 0; i < allRadioButtons.length; i++) {
                allRadioButtons[i].value = false;
            }
            resizeBaseStates = [];
            resetAlignChecks();
            updateInputState();
            restoreOriginalState();
        }

        // -----------------------------------------
        // 復元と再適用 / Restore and reapply
        // -----------------------------------------

        /**
         * 線幅倍率の記録を 100% に戻す
         * @returns {void}
         */
        function resetAppliedLineScales() {
            appliedLineScales = [];
            for (var i = 0; i < targetItems.length; i++) appliedLineScales.push(100);
        }

        /**
         * 元のサイズへ戻す（掛けた線幅倍率の逆数で線幅も戻す）
         * @returns {void}
         */
        function restoreOriginalGeometry() {
            for (var i = 0; i < originalStates.length; i++) {
                var appliedLineScale = appliedLineScales[i] || 100;
                resizeItemToSize(originalStates[i].item, originalStates[i].width, originalStates[i].height, 10000 / appliedLineScale);
            }
            resetAppliedLineScales();
        }

        /**
         * 元の位置へ戻す
         * @returns {void}
         */
        function restoreOriginalPosition() {
            for (var i = 0; i < originalStates.length; i++) {
                originalStates[i].item.left = originalStates[i].left;
                originalStates[i].item.top = originalStates[i].top;
            }
        }

        /**
         * キャッシュを捨て、サイズと位置を元に戻して再描画する
         * @returns {void}
         */
        function restoreOriginalState() {
            clearOutlineBoundsCache();
            restoreOriginalGeometry();
            restoreOriginalPosition();
            app.redraw();
        }

        /**
         * 元の状態に戻してから、選択中の基準でリサイズし直す
         * @returns {void}
         */
        function resizeFromOriginal() {
            restoreOriginalState();
            applyResizeBySelection();
        }

        /**
         * 現在の選択モードを再適用する（ラジオはクリアしない）。チェック中の整列も新しいサイズに対して再適用する
         * @returns {void}
         */
        function reapplyCurrentSelection() {
            updateInputState();
            resizeFromOriginal();
            reapplyActiveAlignments();
            updateRadioGroupStates();
        }

        /**
         * リサイズ直後の状態を整列の基準として控える
         * @returns {void}
         */
        function captureResizeBaseState() {
            resizeBaseStates = captureItemStates(targetItems);
        }

        /**
         * 控えたリサイズ直後の状態へ戻す
         * @returns {void}
         */
        function restoreResizeBaseState() {
            if (!resizeBaseStates || resizeBaseStates.length === 0) return;
            for (var i = 0; i < resizeBaseStates.length; i++) {
                var itemState = resizeBaseStates[i];
                resizeItemToSize(itemState.item, itemState.width, itemState.height);
                itemState.item.left = itemState.left;
                itemState.item.top = itemState.top;
            }
            app.redraw();
        }

        /**
         * チェック中の整列を、両軸それぞれ最大1つずつ再適用する
         * @returns {void}
         */
        function reapplyActiveAlignments() {
            var changed = false;
            for (var i = 0; i < alignAxes.length; i++) {
                var axisEntries = alignAxes[i];
                for (var j = 0; j < axisEntries.length; j++) {
                    var alignEntry = axisEntries[j];
                    if (alignEntry.check.value && targetItems.length >= alignEntry.minItems) {
                        alignEntry.apply();
                        changed = true;
                        break; /* 同一軸は1つだけ / one per axis */
                    }
                }
            }
            if (changed) app.redraw();
        }

        // -----------------------------------------
        // 境界 / Bounds
        // -----------------------------------------

        /**
         * リサイズと整列に使う境界を返す
         * 「プレビュー境界で計測」ON のときは visibleBounds（線幅・効果込み＝見た目の端）、OFF のときは geometricBounds。
         * テキストは「アウトライン境界で計測」ON なら、アウトライン化した複製で計測する。
         * @param {PageItem} pageItem - 対象
         * @param {boolean} [forceVisible] - 設定に関係なくプレビュー境界を使うなら true
         * @returns {{width: number, height: number, left: number, top: number}} 境界
         */
        function getReferenceBounds(pageItem, forceVisible) {
            var useVisibleBounds = !!(forceVisible || (previewBoundsCheck && previewBoundsCheck.value));
            if (textOutlineBoundsCheck && textOutlineBoundsCheck.value && containsTextForOutlineBounds(pageItem)) {
                return getOutlinedBoundsCached(pageItem, useVisibleBounds);
            }
            return getPageItemBoundsObject(pageItem, useVisibleBounds);
        }

        /**
         * 選択全体（クラスタ）の合成境界を返す
         * @param {PageItem[]} pageItems - 対象
         * @returns {{left: number, top: number, right: number, bottom: number, width: number, height: number}} 境界
         */
        function getCombinedReferenceBounds(pageItems) {
            var left = null, top = null, right = null, bottom = null;
            for (var i = 0; i < pageItems.length; i++) {
                var itemBounds = getReferenceBounds(pageItems[i]);
                if (left === null || itemBounds.left < left) left = itemBounds.left;
                if (top === null || itemBounds.top > top) top = itemBounds.top;
                if (right === null || (itemBounds.left + itemBounds.width) > right) right = itemBounds.left + itemBounds.width;
                if (bottom === null || (itemBounds.top - itemBounds.height) < bottom) bottom = itemBounds.top - itemBounds.height;
            }
            return { left: left, top: top, right: right, bottom: bottom, width: right - left, height: top - bottom };
        }

        /**
         * アウトライン計測のキャッシュを全消去する（幾何変化はキーでも吸収するが、モード切り替え時は明示的に消す）
         * @returns {void}
         */
        function clearOutlineBoundsCache() {
            outlineBoundsCache = {};
            outlineIdMap = [];
        }

        /**
         * アウトライン計測のキャッシュキーを返す（オブジェクトの ID ＋境界）
         * @param {PageItem} pageItem - 対象
         * @param {boolean} useVisibleBounds - プレビュー境界を使うなら true
         * @returns {string} キー
         */
        function getOutlineCacheKey(pageItem, useVisibleBounds) {
            var boundsArray = useVisibleBounds ? pageItem.visibleBounds : pageItem.geometricBounds;
            return getOutlineId(pageItem) + "_" + (useVisibleBounds ? "v_" : "g_") +
                roundCacheCoord(boundsArray[0]) + "_" +
                roundCacheCoord(boundsArray[1]) + "_" +
                roundCacheCoord(boundsArray[2]) + "_" +
                roundCacheCoord(boundsArray[3]);
        }

        /**
         * キャッシュ用にオブジェクトへ振った ID を返す（無ければ振る）
         * @param {PageItem} pageItem - 対象
         * @returns {string} ID
         */
        function getOutlineId(pageItem) {
            for (var i = 0; i < outlineIdMap.length; i++) {
                if (outlineIdMap[i].item === pageItem) {
                    return outlineIdMap[i].id;
                }
            }
            var newId = "sor_" + (outlineBoundsCacheSeq++);
            outlineIdMap.push({ item: pageItem, id: newId });
            return newId;
        }

        /**
         * アウトライン境界をキャッシュ経由で返す
         * @param {PageItem} pageItem - 対象
         * @param {boolean} useVisibleBounds - プレビュー境界を使うなら true
         * @returns {{width: number, height: number, left: number, top: number}} 境界
         */
        function getOutlinedBoundsCached(pageItem, useVisibleBounds) {
            var cacheKey = getOutlineCacheKey(pageItem, useVisibleBounds);
            if (outlineBoundsCache.hasOwnProperty(cacheKey)) {
                return outlineBoundsCache[cacheKey];
            }
            var measuredBounds = measureOutlinedBoundsByDuplicate(pageItem, useVisibleBounds);
            outlineBoundsCache[cacheKey] = measuredBounds;
            return measuredBounds;
        }

        /**
         * 複製をアウトライン化して境界を計測する（一時オブジェクトは必ず削除）
         * 計測用の一時オブジェクトは、ドキュメント全体の差分ではなく生成物を直接ためて追跡する
         * （全件差分は参照の線形探索と組み合わさって O(N^2) になる）。
         * @param {PageItem} pageItem - 対象
         * @param {boolean} useVisibleBounds - プレビュー境界を使うなら true
         * @returns {{width: number, height: number, left: number, top: number}} 境界（失敗時は元の境界）
         */
        function measureOutlinedBoundsByDuplicate(pageItem, useVisibleBounds) {
            var createdItems = [];
            try {
                var duplicateItem = pageItem.duplicate();
                createdItems.push(duplicateItem);

                /* テキスト計測用の複製では、アウトライン化の前に分割を適用する / Expand appearance before outlining */
                if (containsTextForOutlineBounds(duplicateItem)) {
                    var expandedItems = expandDuplicateAppearance(duplicateItem);
                    if (expandedItems.length > 0) {
                        /* expandStyle は元の複製を作り直すので、追跡対象ごと差し替える / expandStyle rebuilds the duplicate */
                        createdItems = expandedItems;
                        duplicateItem = expandedItems[0];
                    }
                }

                if (duplicateItem.typename === "TextFrame") {
                    /* createOutline() は元のテキストフレームを置き換える / createOutline() replaces the frame */
                    duplicateItem = duplicateItem.createOutline();
                    createdItems = [duplicateItem];
                } else if (duplicateItem.typename === "GroupItem") {
                    /* グループ自体は残り、中のテキストフレームだけが置き換わる / The group stays; only its text is replaced */
                    outlineTextFramesInGroupDuplicate(duplicateItem);
                }

                if (createdItems.length === 0) return getPageItemBoundsObject(pageItem, useVisibleBounds);
                return getBoundsFromItems(createdItems, useVisibleBounds);
            } catch (e) {
                return getPageItemBoundsObject(pageItem, useVisibleBounds);
            } finally {
                removeItemsSafe(createdItems);
            }
        }

        /**
         * 複製に「アピアランスを分割」を適用し、生成された新しいアイテムの配列を返す
         * @param {PageItem} duplicateItem - 計測用の複製
         * @returns {PageItem[]} 生成されたアイテム（失敗時は空配列。呼び出し側は元の複製をそのまま使う）
         */
        function expandDuplicateAppearance(duplicateItem) {
            var expandedItems = [];
            var previousSelection = copySelectionItems(doc);
            try {
                doc.selection = null;
                duplicateItem.selected = true;
                app.executeMenuCommand('expandStyle');
                expandedItems = copySelectionItems(doc);
            } catch (e) {
            } finally {
                restoreSelectionItems(previousSelection);
            }
            return expandedItems;
        }

        /**
         * 選択を復元する（配列を doc.selection に直接代入せず、1件ずつ selected を立てる）
         * @param {PageItem[]} pageItems - 選択し直すオブジェクト
         * @returns {void}
         */
        function restoreSelectionItems(pageItems) {
            try {
                doc.selection = null;
                for (var i = 0; i < pageItems.length; i++) {
                    if (pageItems[i] && pageItems[i].isValid) pageItems[i].selected = true;
                }
            } catch (e) { }
        }

        // -----------------------------------------
        // リサイズ / Resize
        // -----------------------------------------

        /**
         * アクティブアートボードの矩形を返す
         * @returns {number[]} [左, 上, 右, 下]
         */
        function getActiveArtboardRect() {
            return doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
        }

        /**
         * 目標寸法（pt）を求める（面積モードは applyAreaResize で別処理）
         * @param {Object} mode - getSelectedResizeMode() の戻り値
         * @returns {number|null} 目標寸法。求められなければ null
         */
        function computeReferenceValue(mode) {
            if (mode.isKey) {
                if (!keyObject) return null;
                var keyBounds = getReferenceBounds(keyObject);
                return mode.isWidth ? keyBounds.width : keyBounds.height;
            }
            if (mode.isFixed) {
                var parsedSize = parseFloat(fixedSizeInput.text);
                if (isNaN(parsedSize) || parsedSize <= 0) return null;
                return unitToPt(parsedSize, rulerUnit);
            }
            if (mode.isArtboard) {
                var artboardRect = getActiveArtboardRect();
                return mode.isWidth ? (artboardRect[2] - artboardRect[0]) : (artboardRect[1] - artboardRect[3]);
            }
            if (mode.isBleed) {
                var bleedBase = getActiveArtboardRect();
                var sideLength = mode.isWidth ? (bleedBase[2] - bleedBase[0]) : (bleedBase[1] - bleedBase[3]);
                return sideLength + unitToPt(BLEED_OFFSET_MM, UNITS[1]);
            }
            /* 最大／最小／長辺／短辺: 全アイテムから基準値を集計 / Max, min, long, short: aggregate over all items */
            var referenceValue = null;
            for (var i = 0; i < targetItems.length; i++) {
                var measuredLength = measureSide(getReferenceBounds(targetItems[i]), mode);
                if (mode.isMin && measuredLength === 0) continue;
                if (referenceValue === null) referenceValue = measuredLength;
                else if (mode.isMax && measuredLength > referenceValue) referenceValue = measuredLength;
                else if (mode.isMin && measuredLength < referenceValue) referenceValue = measuredLength;
            }
            return referenceValue;
        }

        /**
         * 選択全体をひとまとまりとしてスケールする（アートボード／裁ち落とし基準。グループ化しない）
         * クラスタ左上を原点に、各アイテムのサイズと相対位置を同じ倍率でスケールする。
         * 「片辺のみ」では基準辺の軸だけ倍率を掛け、もう一方の軸は等倍のまま残す。
         * 親階層・重ね順を一切変更しないので、一時グループ方式の復元リスクを構造的に回避する。
         * @param {Object} mode - getSelectedResizeMode() の戻り値
         * @param {number} referenceValue - 目標寸法（pt）
         * @returns {void}
         */
        function applyClusterResize(mode, referenceValue) {
            var clusterBounds = getCombinedReferenceBounds(targetItems);
            var currentLength = mode.isWidth ? clusterBounds.width : clusterBounds.height;
            if (!currentLength) return;
            var scaleFactor = referenceValue / currentLength;
            var isOneSideOnly = oneSideOnlyRadio.value;
            var factorX = (!isOneSideOnly || mode.isWidth) ? scaleFactor : 1;
            var factorY = (!isOneSideOnly || !mode.isWidth) ? scaleFactor : 1;

            /* リサイズで位置がずれる前に、各アイテムの左上と原点（クラスタ左上）を記録 / Record positions before resizing */
            var originLeft = null, originTop = null;
            var originalPositions = [];
            for (var i = 0; i < targetItems.length; i++) {
                var itemLeft = targetItems[i].left, itemTop = targetItems[i].top;
                originalPositions.push({ left: itemLeft, top: itemTop });
                if (originLeft === null || itemLeft < originLeft) originLeft = itemLeft;
                if (originTop === null || itemTop > originTop) originTop = itemTop;
            }

            /* 線幅は等倍のときだけ追従させる（非等倍では resizeOneSide と同じく 100%）/ Line widths follow uniform scaling only */
            var lineScalePct = isOneSideOnly ? 100 : scaleFactor * 100;
            for (var j = 0; j < targetItems.length; j++) {
                var pageItem = targetItems[j];
                pageItem.resize(factorX * 100, factorY * 100, true, true, true, true, lineScalePct, Transformation.TOPLEFT);
                appliedLineScales[j] = lineScalePct;
                /* 原点からの相対位置も同倍率でスケール（クラスタとして拡大縮小）/ Scale the offsets from the origin too */
                pageItem.left = originLeft + (originalPositions[j].left - originLeft) * factorX;
                pageItem.top = originTop - (originTop - originalPositions[j].top) * factorY;
            }
        }

        /**
         * 各アイテムを基準値に合わせてスケールする（縦横比保持／片辺のみ）
         * @param {Object} mode - getSelectedResizeMode() の戻り値
         * @param {number} referenceValue - 目標寸法（pt）
         * @returns {void}
         */
        function resizeItemsToReference(mode, referenceValue) {
            var keepOneSideOnly = oneSideOnlyRadio.value;
            for (var i = 0; i < targetItems.length; i++) {
                var currentLength = measureSide(getReferenceBounds(targetItems[i]), mode);
                if (currentLength === 0) continue;
                var scalePct = getScalePercent(currentLength, referenceValue);

                if (!keepOneSideOnly) {
                    targetItems[i].resize(scalePct, scalePct, true, true, true, true, scalePct, Transformation.TOPLEFT);
                    appliedLineScales[i] = scalePct;
                } else {
                    /* 指定サイズも measureSide() が幅／高さを返すので、ここは共通で扱える / Fixed size shares this path */
                    resizeOneSide(targetItems[i], mode.isWidth, scalePct);
                    appliedLineScales[i] = 100;
                }
            }
        }

        /**
         * 選択全体をアートボードの中心へ移動する（裁ち落としのオフセットは上下左右対称なので、中心はアートボードと一致する）
         * @returns {void}
         */
        function centerItemsOnArtboard() {
            var artboardRect = getActiveArtboardRect();
            var centerX = (artboardRect[0] + artboardRect[2]) / 2;
            var centerY = (artboardRect[1] + artboardRect[3]) / 2;
            var clusterBounds = getCombinedReferenceBounds(targetItems);
            var dx = centerX - (clusterBounds.left + clusterBounds.width / 2);
            var dy = centerY - (clusterBounds.top - clusterBounds.height / 2);
            for (var i = 0; i < targetItems.length; i++) {
                targetItems[i].left += dx;
                targetItems[i].top += dy;
            }
        }

        /**
         * 面積を目標の面積に合わせる
         * @param {PageItem} pageItem - 対象
         * @param {number} targetArea - 目標の面積
         * @returns {number} 適用した線幅倍率（%）。復元時の逆算に使う
         */
        function resizeToMatchArea(pageItem, targetArea) {
            var bounds = getReferenceBounds(pageItem);
            var area = bounds.width * bounds.height;
            if (area === 0) return 100;
            var scalePct = Math.sqrt(targetArea / area) * 100;
            pageItem.resize(scalePct, scalePct, true, true, true, true, scalePct, Transformation.TOPLEFT);
            return scalePct;
        }

        /**
         * 面積基準：全アイテムの面積を最大／最小の面積に合わせる
         * @param {Object} mode - getSelectedResizeMode() の戻り値
         * @returns {void}
         */
        function applyAreaResize(mode) {
            var areas = [];
            for (var i = 0; i < targetItems.length; i++) {
                var itemBounds = getReferenceBounds(targetItems[i]);
                areas.push(itemBounds.width * itemBounds.height);
            }
            var baseArea = mode.isAreaMax ? Math.max.apply(null, areas) : Math.min.apply(null, areas);
            if (!baseArea || baseArea <= 0) return;
            for (var j = 0; j < targetItems.length; j++) {
                appliedLineScales[j] = resizeToMatchArea(targetItems[j], baseArea);
            }
            captureResizeBaseState();
            app.redraw();
        }

        /**
         * 選択中の基準でリサイズする（呼び出し側は元のジオメトリへ戻してから呼ぶ）
         * @returns {void}
         */
        function applyResizeBySelection() {
            /* ここで基準状態も捨てておく。捨てないと、以降の早期 return（基準未選択・指定サイズが 0 など）で古いリサイズ結果が
               resizeBaseStates に残り、整列クリック時の restoreResizeBaseState() がそれを復元してしまう。
               Drop the stale base state first, or an early return would leave a previous resize to be restored. */
            resizeBaseStates = [];

            var mode = getSelectedResizeMode();
            if (!mode) return;
            clearOutlineBoundsCache();

            if (mode.isArea) {
                applyAreaResize(mode);
                return;
            }

            var referenceValue = computeReferenceValue(mode);
            if (referenceValue === null || referenceValue <= 0) return;

            if (mode.isArtboard || mode.isBleed) {
                /* 選択全体をアートボード（＋裁ち落とし）に合わせてスケールし、中心へ配置 / Fit the cluster and center it */
                applyClusterResize(mode, referenceValue);
                centerItemsOnArtboard();
            } else {
                /* 最大／最小／指定サイズ／長辺／短辺: 各アイテムを個別にスケール / Scale each item on its own */
                resizeItemsToReference(mode, referenceValue);
            }
            captureResizeBaseState();
            app.redraw();
        }

        // -----------------------------------------
        // 整列と分配 / Align and distribute
        // -----------------------------------------

        /**
         * 各アイテムの指定の辺（または中心）を targetValue へ動かす（位置は差分で動かす）
         * item.top / item.left は visibleBounds 基準なので、境界の値を直接代入すると
         * 「プレビュー境界で計測」OFF（geometricBounds）のとき線幅の半分ずれる。
         * @param {number} targetValue - 揃える座標
         * @param {string} edgeName - EDGE_OF のキー
         * @returns {void}
         */
        function shiftItemsToEdge(targetValue, edgeName) {
            var isHorizontal = HORIZONTAL_EDGES[edgeName] === true;
            for (var i = 0; i < targetItems.length; i++) {
                var delta = targetValue - EDGE_OF[edgeName](getReferenceBounds(targetItems[i]));
                if (isHorizontal) {
                    targetItems[i].left += delta;
                } else {
                    targetItems[i].top += delta;
                }
            }
        }

        /**
         * いちばん外側の辺に揃える（左・下は最小、右・上は最大）
         * @param {string} edgeName - "left" / "right" / "top" / "bottom"
         * @param {boolean} useMaximum - 最大値に揃えるなら true
         * @returns {void}
         */
        function alignToExtremeEdge(edgeName, useMaximum) {
            var extremeValue = null;
            for (var i = 0; i < targetItems.length; i++) {
                var edgeValue = EDGE_OF[edgeName](getReferenceBounds(targetItems[i]));
                if (extremeValue === null || (useMaximum ? edgeValue > extremeValue : edgeValue < extremeValue)) extremeValue = edgeValue;
            }
            if (extremeValue === null) return;
            shiftItemsToEdge(extremeValue, edgeName);
        }

        /**
         * 選択全体の境界の中心に揃える（各中心の平均ではなく、Illustrator 標準の整列と同じ基準）
         * @param {string} centerName - "centerX" / "centerY"
         * @returns {void}
         */
        function alignToSelectionCenter(centerName) {
            shiftItemsToEdge(EDGE_OF[centerName](getCombinedReferenceBounds(targetItems)), centerName);
        }

        /**
         * 縦方向に分配する（上から順に並べる。useGap=false で 0 間隔）
         * @param {boolean} useGap - 間隔を均等にするなら true、0 間隔なら false
         * @returns {void}
         */
        function distributeVertical(useGap) {
            var sortedItems = targetItems.slice(0).sort(function (itemA, itemB) {
                return getReferenceBounds(itemB).top - getReferenceBounds(itemA).top;
            });
            var topMost = getReferenceBounds(sortedItems[0]).top;
            var gap = 0;
            if (useGap) {
                var lastBounds = getReferenceBounds(sortedItems[sortedItems.length - 1]);
                var bottomMost = lastBounds.top - lastBounds.height;
                var totalHeight = 0;
                for (var i = 0; i < sortedItems.length; i++) totalHeight += getReferenceBounds(sortedItems[i]).height;
                gap = (topMost - bottomMost - totalHeight) / (sortedItems.length - 1);
            }
            var currentY = topMost;
            for (var j = 0; j < sortedItems.length; j++) {
                var bounds = getReferenceBounds(sortedItems[j]);
                sortedItems[j].top += currentY - bounds.top;
                currentY -= (bounds.height + gap);
            }
        }

        /**
         * 横方向に分配する（左から順に並べる。useGap=false で 0 間隔）
         * @param {boolean} useGap - 間隔を均等にするなら true、0 間隔なら false
         * @returns {void}
         */
        function distributeHorizontal(useGap) {
            var sortedItems = targetItems.slice(0).sort(function (itemA, itemB) {
                return getReferenceBounds(itemA).left - getReferenceBounds(itemB).left;
            });
            var leftMost = getReferenceBounds(sortedItems[0]).left;
            var gap = 0;
            if (useGap) {
                var lastBounds = getReferenceBounds(sortedItems[sortedItems.length - 1]);
                var rightMost = lastBounds.left + lastBounds.width;
                var totalWidth = 0;
                for (var i = 0; i < sortedItems.length; i++) totalWidth += getReferenceBounds(sortedItems[i]).width;
                gap = (rightMost - leftMost - totalWidth) / (sortedItems.length - 1);
            }
            var currentX = leftMost;
            for (var j = 0; j < sortedItems.length; j++) {
                var bounds = getReferenceBounds(sortedItems[j]);
                sortedItems[j].left += currentX - bounds.left;
                currentX += (bounds.width + gap);
            }
        }
    }

    main();
})();
