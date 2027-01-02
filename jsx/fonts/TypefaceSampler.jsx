#target illustrator
#targetengine "TypefaceSamplerEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.TypefaceSampler
Meta-Default-language=ja
Name=カテゴリ別ウェイト順にフォントを一覧表示し、フォント見本を一瞬で作成する
Name[en]=List fonts in weight order by category and instantly create font samples
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.4.17
Release-Date=2025-04-20
Tags=font,フォント
X-com.swwwitch-Script-Name=TypefaceSampler
X-com.swwwitch-Updated=2027-01-02
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/TypefaceSampler.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/TypefaceSampler.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n103ac6622657
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fonts/TypefaceSampler.jsx
Description-BEGIN
[ja]
Illustratorで利用できるフォントをウェイト・スタイル順に並べ、ファミリー単位でアートボードへ整列描画します。
キーワード、ウェイト（5段階）、種類で対象を絞り込み、フォント名・PostScript名・サンプル・カスタムテキストから出力内容を選べます。
[en]
Lays out the fonts available in Illustrator on the artboard, grouped by family and ordered by weight and style.
Narrow the list by keyword, weight (5 ranks) or style category, and output the font name, the PostScript name, a sample string, or your own custom text.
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
    "Version": "1.4.17",
    "Name": "カテゴリ別ウェイト順にフォントを一覧表示し、フォント見本を一瞬で作成する",
    "X-com.swwwitch-Script-Name": "TypefaceSampler",
    "X-com.swwwitch-Updated": "2027-01-02",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/TypefaceSampler.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/TypefaceSampler.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n103ac6622657",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fonts/TypefaceSampler.jsx"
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

(function() {
    if (!IS_TARGET_APP) return;

    // =========================================
    // ユーザー設定 / User settings
    // =========================================
    var DEFAULT_COLUMN_COUNT = 3;  /* 列数の初期値 / default column count */
    var SAMPLE_FONT_SIZE     = 10; /* 描画するサンプルの文字サイズ（pt）/ sample font size in points */

    /* ラジオの見出しと描画内容を兼ねるサンプル文字列 / Sample strings used both as radio captions and as drawn text */
    var SAMPLE_ALPHABET_TEXT = "The quick brown fox jumps over the lazy dog.";
    var SAMPLE_NUMBERS_TEXT  = "1234567890";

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

    var KEYWORD_FIELD_CHARS = 30;               /* キーワード欄の最小幅（文字数）/ minimum width of the keyword field */
    var COLUMN_FIELD_CHARS  = 3;                /* 列数欄の最小幅（文字数）/ minimum width of the column field */

    /**
     * ラベル付きパネルを生成する（共通レイアウト適用）
     * @param {Window|Group} parentContainer - 追加先
     * @param {string} panelTitle - パネルの見出し
     * @returns {Panel} 生成したパネル
     */
    function addPanel(parentContainer, panelTitle) {
        var createdPanel = parentContainer.add("panel");
        createdPanel.text = panelTitle;
        setupPanel(createdPanel, 6);
        return createdPanel;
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

    /**
     * 左寄せの縦並びグループを生成する（ラジオ列など）
     * @param {Window|Group|Panel} parentContainer - 追加先
     * @returns {Group} 生成したグループ
     */
    function addLeftAlignedColumn(parentContainer) {
        var createdGroup = parentContainer.add("group");
        createdGroup.orientation = "column";
        createdGroup.alignChildren = ["left", "center"];
        return createdGroup;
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

    /**
     * ラジオボタン群に上下キーでの選択移動を割り当てる
     * @param {RadioButton[]} radioButtons - 対象のラジオボタン
     * @returns {void}
     */
    function enableArrowKeyNavigation(radioButtons) {
        if (!radioButtons || radioButtons.length === 0) return;

        /* addEventListener を持つ祖先までさかのぼる / Walk up to an ancestor that accepts listeners */
        var eventTarget = radioButtons[0].parent;
        while (eventTarget && typeof eventTarget.addEventListener !== "function" && eventTarget.parent) {
            eventTarget = eventTarget.parent;
        }
        if (!eventTarget || typeof eventTarget.addEventListener !== "function") return;

        eventTarget.addEventListener("keydown", function(event) {
            if (event.keyName !== "Up" && event.keyName !== "Down") return;

            var currentIndex = -1;
            for (var i = 0; i < radioButtons.length; i++) {
                if (radioButtons[i].value) {
                    currentIndex = i;
                    break;
                }
            }
            if (currentIndex === -1) return;

            var lastIndex = radioButtons.length - 1;
            var nextIndex;
            if (event.keyName === "Up") {
                nextIndex = (currentIndex === 0) ? lastIndex : currentIndex - 1;
            } else {
                nextIndex = (currentIndex === lastIndex) ? 0 : currentIndex + 1;
            }

            radioButtons[nextIndex].value = true;
            radioButtons[nextIndex].active = true;
            if (typeof radioButtons[nextIndex].onClick === "function") {
                radioButtons[nextIndex].onClick();
            }
            event.preventDefault && event.preventDefault();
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
    // 描画寸法 / Drawing metrics
    // =========================================
    var ARTBOARD_PADDING     = 20; /* アートボード端からの余白（pt）/ padding from the artboard edge */
    var SAMPLE_COLUMN_GAP    = 20; /* ファミリー列どうしのすき間（pt）/ gap between family columns */
    var SAMPLE_ROW_GAP       = 30; /* ファミリー行どうしのすき間（pt）/ gap between family rows */
    var CATEGORY_LINE_HEIGHT = 16; /* カテゴリー一覧の行送り（pt）/ line height of the category list */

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

    /* カテゴリ分けした日英ラベル定義 / Categorized Japanese-English label definitions */
    var LABELS = {
        dialog: {
            title:        { ja: "フォントを一覧表示", en: "Typeface Sampler" },
            confirmTitle: { ja: "確認", en: "Confirmation" }
        },
        panel: {
            output: { ja: "出力内容", en: "Output Content" },
            option: { ja: "表示オプション", en: "Display Options" },
            weight: { ja: "ウェイト", en: "Weight" },
            type:   { ja: "種類", en: "Style" }
        },
        radio: {
            fontNameWeightStyle: { ja: "フォント名＋ウェイト／スタイル", en: "Font Name + Weight/Style" },
            postscriptName:      { ja: "PostScript名", en: "PostScript Name" },
            custom:              { ja: "カスタム", en: "Custom" }
        },
        checkbox: {
            showWeightCount: { ja: "ウェイト数", en: "Weight Count" },
            showWeightList:  { ja: "ウェイト一覧", en: "Weight List" },
            showScore:       { ja: "スコア（検証用）", en: "Debug Score" },
            weightVeryThin:  { ja: "超極細・極細", en: "Hairline / Thin" },
            weightLight:     { ja: "細め", en: "Light" },
            weightRegular:   { ja: "標準", en: "Regular" },
            weightSemiBold:  { ja: "中太", en: "Medium / SemiBold" },
            weightBold:      { ja: "太字・極太", en: "Bold / Black" },
            typeBasic:       { ja: "基本", en: "Basic" },
            typeNarrow:      { ja: "狭める系", en: "Condensed" },
            typeWide:        { ja: "広げる系", en: "Expanded" },
            typeDecor:       { ja: "装飾・特殊用途", en: "Display / Special" },
            typeSizeProp:    { ja: "サイズ・プロポーション系", en: "Size / Proportion" }
        },
        tooltip: {
            keyword:           { ja: "フォント名に含まれる文字で絞り込みます。空欄ならすべて表示します。", en: "Filters the list by text in the font name. Leave it empty to show everything." },
            displayFontName:   { ja: "各行に「フォント名＋ウェイト／スタイル」を表示します。", en: "Shows the font name with its weight and style on each line." },
            displayPostScript: { ja: "各行に PostScript 名を表示します。", en: "Shows the PostScript name on each line." },
            displaySample:     { ja: "各行にこのサンプル文字を表示します。", en: "Shows this sample text on each line." },
            displayCustom:     { ja: "各行に、下の欄に入れた文字を表示します。", en: "Shows the text you type below on each line." },
            customText:        { ja: "「カスタム」で表示する文字です。", en: "The text shown when Custom is selected." },
            showWeightCount:   { ja: "フォントファミリーごとのウェイト数を添えます。", en: "Adds the number of weights in each family." },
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
        fieldLabel: {
            keyword: { ja: "フォント名に含まれるキーワード（空欄→全対象）", en: "Keyword in font name (leave blank for all)" },
            columns: { ja: "列数", en: "Columns" }
        },
        defaultText: {
            customSample: { ja: "愛のあるユニークで豊かな書体ABCabcGg349", en: "Lorem ipsum dolor sit amet, consectetur adipiscing elit" }
        },
        button: {
            cancel:  { ja: "キャンセル", en: "Cancel" },
            ok:      { ja: "OK", en: "OK" },
            stop:    { ja: "中止する", en: "Cancel" },
            proceed: { ja: "続行する", en: "Proceed" }
        },
        alert: {
            noDocument:          { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            noMatchingFont:      { ja: "条件に該当するフォントが見つかりませんでした。", en: "No font matched the given conditions." },
            errorOccurred:       { ja: "エラーが発生しました：", en: "An error occurred:" },
            confirmAllFonts:     { ja: "すべてのフォントを対象に実行しますか？", en: "Do you want to process all fonts?" },
            confirmAllFontsNote: { ja: "非常に時間がかかることがあります。", en: "This may take a long time." }
        }
    };

    // =========================================
    // ダイアログ / Dialogs
    // =========================================

    /* ラジオボタンの並びに対応する出力モード / Output modes matching the radio button order */
    var DISPLAY_MODES = ["family+style", "postscript", "alphabet", "numbers", "custom"];

    /**
     * 列数欄の文字列を1以上の整数に直す
     * @param {string} columnText - 列数欄の文字列
     * @returns {number} 列数。数値として読めなければ DEFAULT_COLUMN_COUNT
     */
    function parseColumnCount(columnText) {
        var columnCount = parseInt(columnText, 10);
        if (isNaN(columnCount)) return DEFAULT_COLUMN_COUNT;
        return Math.max(1, columnCount);
    }

    /**
     * ダイアログを表示してユーザー入力を取得する
     * @returns {object} 入力内容。キャンセル時は null
     */
    function showFontListDialog() {
        var dialogWindow = new Window("dialog", getLabel(LABELS.dialog.title));
        setupWindow(dialogWindow);

        dialogWindow.add("statictext", undefined, labelText(LABELS.fieldLabel.keyword));
        var keywordField = dialogWindow.add("edittext", undefined, "");
        keywordField.helpTip = getLabel(LABELS.tooltip.keyword);
        keywordField.characters = KEYWORD_FIELD_CHARS;
        keywordField.active = true;

        /* 出力内容 / Output content */
        var outputPanel = addPanel(dialogWindow, getLabel(LABELS.panel.output));
        var displayModeColumn = addLeftAlignedColumn(outputPanel);

        var displayModeRadios = [];
        displayModeRadios[0] = displayModeColumn.add("radiobutton", undefined, getLabel(LABELS.radio.fontNameWeightStyle));
        displayModeRadios[0].helpTip = getLabel(LABELS.tooltip.displayFontName);
        displayModeRadios[1] = displayModeColumn.add("radiobutton", undefined, getLabel(LABELS.radio.postscriptName));
        displayModeRadios[1].helpTip = getLabel(LABELS.tooltip.displayPostScript);
        displayModeRadios[2] = displayModeColumn.add("radiobutton", undefined, SAMPLE_ALPHABET_TEXT);
        displayModeRadios[2].helpTip = getLabel(LABELS.tooltip.displaySample);
        displayModeRadios[3] = displayModeColumn.add("radiobutton", undefined, SAMPLE_NUMBERS_TEXT);
        displayModeRadios[3].helpTip = getLabel(LABELS.tooltip.displaySample);
        displayModeRadios[4] = displayModeColumn.add("radiobutton", undefined, getLabel(LABELS.radio.custom));
        displayModeRadios[4].helpTip = getLabel(LABELS.tooltip.displayCustom);
        displayModeRadios[0].value = true;

        var customTextField = outputPanel.add("edittext", undefined, getLabel(LABELS.defaultText.customSample));
        customTextField.helpTip = getLabel(LABELS.tooltip.customText);
        customTextField.characters = KEYWORD_FIELD_CHARS;
        customTextField.enabled = false;

        enableArrowKeyNavigation(displayModeRadios);

        /* 表示オプション / Display options */
        var optionPanel = addPanel(dialogWindow, getLabel(LABELS.panel.option));

        var weightOptionRow = optionPanel.add("group");
        setupRow(weightOptionRow, "left", 6);
        var showWeightCountCheckbox = weightOptionRow.add("checkbox", undefined, getLabel(LABELS.checkbox.showWeightCount));
        showWeightCountCheckbox.helpTip = getLabel(LABELS.tooltip.showWeightCount);
        var showWeightListCheckbox = weightOptionRow.add("checkbox", undefined, getLabel(LABELS.checkbox.showWeightList));
        showWeightListCheckbox.value = true;

        var columnAndScoreRow = optionPanel.add("group");
        setupRow(columnAndScoreRow, "left", 6);
        columnAndScoreRow.add("statictext", undefined, labelText(LABELS.fieldLabel.columns));
        /* ∧∨と入力欄は隙間0で突き合わせる。列数は1以上の整数 / butt the stepper against the field; integer, 1 or more */
        var columnFieldGroup = columnAndScoreRow.add("group");
        columnFieldGroup.orientation = "row";
        columnFieldGroup.alignChildren = ["left", "center"];
        columnFieldGroup.spacing = 0;
        columnFieldGroup.margins = 0;
        var columnField;
        var columnStepper = addStepper(columnFieldGroup, function() { return columnField; }, { integer: true, min: 1 });
        columnField = columnFieldGroup.add("edittext", undefined, DEFAULT_COLUMN_COUNT + "");
        columnField.characters = COLUMN_FIELD_CHARS;

        /**
         * 列数欄を1以上の整数に書き直す
         * @returns {void}
         */
        function normalizeColumnField() {
            columnField.text = parseColumnCount(columnField.text) + "";
        }
        columnField.onChange = normalizeColumnField;
        bindSteppedArrowKeys(columnField, columnStepper);

        var showScoreCheckbox = columnAndScoreRow.add("checkbox", undefined, getLabel(LABELS.checkbox.showScore));

        /* ウェイト・種類による絞り込み / Weight and style filters */
        var filterRow = dialogWindow.add("group");
        filterRow.orientation = "row";
        /* 2つのパネルを同じ幅で並べ、上端をそろえる / Lay both panels out at equal width, aligned at the top */
        filterRow.alignment = ["fill", "top"];
        filterRow.alignChildren = ["fill", "top"];
        filterRow.spacing = COLUMN_SPACING;

        var weightPanel = addPanel(filterRow, getLabel(LABELS.panel.weight));
        var weightVeryThinCheckbox = weightPanel.add("checkbox", undefined, getLabel(LABELS.checkbox.weightVeryThin));
        var weightLightCheckbox    = weightPanel.add("checkbox", undefined, getLabel(LABELS.checkbox.weightLight));
        var weightRegularCheckbox  = weightPanel.add("checkbox", undefined, getLabel(LABELS.checkbox.weightRegular));
        var weightSemiBoldCheckbox = weightPanel.add("checkbox", undefined, getLabel(LABELS.checkbox.weightSemiBold));
        var weightBoldCheckbox     = weightPanel.add("checkbox", undefined, getLabel(LABELS.checkbox.weightBold));

        var typePanel = addPanel(filterRow, getLabel(LABELS.panel.type));
        var typeBasicCheckbox    = typePanel.add("checkbox", undefined, getLabel(LABELS.checkbox.typeBasic));
        var typeNarrowCheckbox   = typePanel.add("checkbox", undefined, getLabel(LABELS.checkbox.typeNarrow));
        var typeWideCheckbox     = typePanel.add("checkbox", undefined, getLabel(LABELS.checkbox.typeWide));
        var typeDecorCheckbox    = typePanel.add("checkbox", undefined, getLabel(LABELS.checkbox.typeDecor));
        var typeSizePropCheckbox = typePanel.add("checkbox", undefined, getLabel(LABELS.checkbox.typeSizeProp));

        /**
         * 「ウェイト一覧」の状態に合わせて各コントロールの有効・無効を更新する
         * @returns {void}
         */
        function updateDialogState() {
            outputPanel.enabled = showWeightListCheckbox.value;
            columnField.enabled = showWeightListCheckbox.value;
            columnStepper.enabled = showWeightListCheckbox.value;
            redrawSteppersIn(columnStepper);

            /* 一覧をやめたときは1列・フォント名表示に戻す / Fall back to a single column of font names */
            if (!showWeightListCheckbox.value) {
                for (var i = 0; i < displayModeRadios.length; i++) {
                    displayModeRadios[i].value = false;
                }
                displayModeRadios[0].value = true;
                columnField.text = "1";
            }

            /* スコアはフォント名＋ウェイト／スタイル表示のときだけ有効 / Score applies to the family+style mode only */
            if (!showWeightListCheckbox.value || !displayModeRadios[0].value) {
                showScoreCheckbox.value = false;
                showScoreCheckbox.enabled = false;
            } else {
                showScoreCheckbox.enabled = true;
            }
        }

        displayModeRadios[4].onClick = function() {
            customTextField.enabled = true;
            updateDialogState();
        };
        for (var i = 0; i < displayModeRadios.length - 1; i++) {
            displayModeRadios[i].onClick = function() {
                customTextField.enabled = false;
                updateDialogState();
            };
        }
        showWeightListCheckbox.onClick = updateDialogState;
        updateDialogState();

        var buttonRow = addButtonRow(dialogWindow);
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel(LABELS.button.cancel), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel(LABELS.button.ok), { name: "ok" });

        alignRightOnlyButtonRow(buttonRow);
        addVersionFooter(dialogWindow);
        prepareDialogWindow(dialogWindow, SCRIPT_NAME);
        if (dialogWindow.show() !== 1) return null;

        var displayMode = DISPLAY_MODES[0];
        for (i = 0; i < displayModeRadios.length; i++) {
            if (displayModeRadios[i].value) {
                displayMode = DISPLAY_MODES[i];
                break;
            }
        }

        return {
            keyword: keywordField.text.replace(/^\s+|\s+$/g, ""),
            displayMode: displayMode,
            customText: customTextField.text,
            columns: parseColumnCount(columnField.text),
            showWeight: showWeightListCheckbox.value,
            showWeightCount: showWeightCountCheckbox.value,
            showScore: showScoreCheckbox.value,
            weightFilters: {
                veryThin: weightVeryThinCheckbox.value,
                light: weightLightCheckbox.value,
                regular: weightRegularCheckbox.value,
                semiBold: weightSemiBoldCheckbox.value,
                bold: weightBoldCheckbox.value
            },
            typeFilters: {
                basic: typeBasicCheckbox.value,
                narrow: typeNarrowCheckbox.value,
                wide: typeWideCheckbox.value,
                decor: typeDecorCheckbox.value,
                sizeProp: typeSizePropCheckbox.value
            }
        };
    }

    /**
     * 全フォントを対象にしてよいか確認する
     * @returns {boolean} 続行する場合は true
     */
    function confirmShowAllFonts() {
        var confirmDialog = new Window("dialog", getLabel(LABELS.dialog.confirmTitle));
        setupWindow(confirmDialog);

        confirmDialog.add("statictext", undefined, getLabel(LABELS.alert.confirmAllFonts));
        confirmDialog.add("statictext", undefined, getLabel(LABELS.alert.confirmAllFontsNote));

        var buttonRow = addButtonRow(confirmDialog);
        var btnStop = buttonRow.rightGroup.add("button", undefined, getLabel(LABELS.button.stop), { name: "cancel" });
        var btnProceed = buttonRow.rightGroup.add("button", undefined, getLabel(LABELS.button.proceed), { name: "ok" });

        prepareDialogWindow(confirmDialog, SCRIPT_NAME + "_confirm");
        return confirmDialog.show() === 1;
    }

    // =========================================
    // ウェイト語句の定義 / Weight term definitions
    // =========================================

    /* ウェイト語句の並び（インデックスが大きいほど太い）/ Weight terms ordered from thin to bold */
    var WEIGHT_GROUPS = [
        ["hairline", "hair"], // +0
        ["ultra thin", "ultrathin", "ut"], // +1
        ["thin", "th", "极细体", "極細體", "얇은체"], // +2
        ["default"], // +3
        ["ultralight", "ultra light", "ultlt", "ul"], // +4
        ["extralight", "extra light", "el", "xlight", "xl", "xlig", "纤细体", "纖細體", "纤黑", "纖黑", "아주옅은체"], // +5
        ["lightsemi"], // +6
        ["light", "lt", "lite", "l", "细体", "細體", "옅은체"], // +7
        ["lb", "semilight", "semi light", "demilight", "demi light"], // +8
        ["book", "bk"], // +9
        ["n", "normal"], // +10
        ["middle"], // +11
        ["regular", "roman", "レギュラー", "r", "rg", "常规体", "標準體", "标准", "標準", "中等", "일반체", "רגיל"], // +12
        ["rb"], // +13
        ["medium", "md", "ミディアム", "m", "med", "中黑体", "中黑體", "中黑", "중간체"], // +14
        ["semibold", "semi bold", "sb", "semi", "中粗体", "中粗體", "세미볼드체"], // +15
        ["demibold", "demi bold", "db", "デミボールド", "demi", "d", "demixtra", "dm"], // +16
        ["bold", "bd", "ボールド", "b", "粗体", "粗體", "볼드체", "עבה"], // +17
        ["extrabold", "extra bold", "xbold", "エクストラボールド", "e", "eb", "xb", "강한볼드체"], // +18
        ["heavy", "h", "hv", "特黑"], // +19
        ["black", "extraheavy", "extra heavy", "eh", "黑体", "무거운"], // +20
        ["xblack", "extra black", "extrablack"], // +21
        ["ultra", "u", "ub", "ultra black", "ultrablack", "ultrabold", "ultra bold", "ultraheavy", "ultra heavy", "uh"] // +22
    ];

    /* 単独で使われたら Regular 扱いする装飾語句 / Decoration-only styles treated as Regular */
    var DECORATION_ONLY_STYLES = [
        "display", "compressed", "comp", "compact", "expanded", "extended", "semiextended",
        "ultracondensed", "extracondensed", "semicondensed", "cond", "condensed", "wide",
        "headline", "text", "low", "micro", "extra compressed",
        "semi expanded", "semiexpanded"
    ];

    /* 幅を表す複合語（Ultra Condensed など）。ultra / extra をウェイト語と取り違えないよう照合前に除く
       Width compounds such as "ultra condensed"; removed first so "ultra" is not read as a weight */
    var WIDTH_COMPOUND_PATTERN = /(^|\s)(ultra|extra|semi)\s+(condensed|cond|compressed|comp|expanded|extended|wide)(?=\s|$)/g;

    /* 大文字の続き書きで、語に分けない幅の複合語（ExtraCondensed は従来どおり1語として扱う）
       Width compounds kept as one word when splitting camel case */
    var WIDTH_CAMEL_COMPOUND_PATTERN = /(Ultra|Extra|Semi)(Condensed|Expanded|Extended|Compressed|Wide)/g;

    /* ファミリー独自の呼び方の上書き（スタイル名から斜体の語を除いた全体で照合し、WEIGHT_GROUPS の語に読み替える）
       Family-specific style names, matched against the whole style without italic words and mapped to a WEIGHT_GROUPS term */
    var FAMILY_TERM_OVERRIDES = [
        /* YoOne・YoOrganic：Ut は Heavy と Black の間、Bk は Black、Ft はさらに太い / Ut sits between Heavy and Black, Bk is Black, Ft is heavier */
        { familyPattern: /^(fot-)?yo(one|organic)/, terms: { "ut": "black", "bk": "xblack", "ft": "ultra" } },
        /* 芯・鉛筆：鉛筆の濃さ H＜F＜HB＜B＜2B / Pencil grades */
        { familyPattern: /芯・鉛筆/, terms: { "h": "light", "f": "regular", "hb": "medium", "b": "bold", "2b": "extrabold" } },
        /* MLチョコレート：Regular＜SemiMelt＜Melt / Melt is the heaviest */
        { familyPattern: /^(ml|moolong)\s*チョコレート/, terms: { "semi melt": "bold", "melt": "black" } },
        /* Othoro Pro：Book は Regular より太い / Book is heavier than Regular */
        { familyPattern: /^othoro/, terms: { "book": "rb" } }
    ];

    /* WEIGHT_GROUPS における Regular のインデックス / Index of "regular" in WEIGHT_GROUPS */
    var REGULAR_GROUP_INDEX = (function() {
        for (var i = 0; i < WEIGHT_GROUPS.length; i++) {
            for (var j = 0; j < WEIGHT_GROUPS[i].length; j++) {
                if (WEIGHT_GROUPS[i][j] === "regular") return i;
            }
        }
        return 12; /* fallback */
    })();

    /* 複合語一致用に、長い語から順に並べた照合テーブル / Match table sorted by term length */
    var WEIGHT_TERM_PATTERNS = (function() {
        var termPatterns = [];
        for (var i = 0; i < WEIGHT_GROUPS.length; i++) {
            for (var j = 0; j < WEIGHT_GROUPS[i].length; j++) {
                var weightTerm = WEIGHT_GROUPS[i][j];
                /* \b は和文の前後で効かないため、英数字以外を境界とみなす / \b fails next to Japanese, so treat any non-alphanumeric as a boundary */
                termPatterns.push({
                    term: weightTerm,
                    groupIndex: i,
                    pattern: new RegExp("(?:^|[^a-z0-9])" + weightTerm.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&') + "(?=[^a-z0-9]|$)")
                });
            }
        }
        /* 同じ長さなら細い方を先に（並べ替えの結果を環境で変えない）/ Break ties by group so the order is deterministic */
        termPatterns.sort(function(a, b) {
            return (b.term.length - a.term.length) || (a.groupIndex - b.groupIndex);
        });
        return termPatterns;
    })();

    /**
     * スタイル文字列を照合用に正規化する
     * 全角英数字を半角にし、BoldItalic・LtIt のような大文字の続き書きを語に分ける
     * @param {string} rawStyle - font.style の値
     * @returns {string} 小文字化し、区切り記号を空白に置き換えた文字列
     */
    function normalizeStyle(rawStyle) {
        var styleText = (rawStyle || "").replace(/[\uFF01-\uFF5E]/g, function(fullWidthChar) {
            return String.fromCharCode(fullWidthChar.charCodeAt(0) - 0xFEE0);
        }).replace(/\u3000/g, " ");
        /* 幅の複合語に目印を挟んで分割から守る / Protect width compounds with a marker */
        styleText = styleText.replace(WIDTH_CAMEL_COMPOUND_PATTERN, "$1\u0001$2");
        styleText = styleText.replace(/([a-z])([A-Z])/g, "$1 $2").replace(/([A-Z]{2,})([A-Z][a-z])/g, "$1 $2");
        styleText = styleText.replace(/\u0001/g, "");
        return styleText.toLowerCase().replace(/[_\-]+/g, " ").replace(/^\s+|\s+$/g, "");
    }

    /**
     * ファミリー独自の呼び方に当たるとき、その WEIGHT_GROUPS のインデックスを返す
     * @param {string} normalizedStyle - 正規化済みのスタイル文字列
     * @param {string} familyName - 小文字化したファミリー名
     * @returns {number} 一致したインデックス。上書きの対象でなければ -1
     */
    function getFamilyOverrideGroupIndex(normalizedStyle, familyName) {
        var weightStyle = normalizedStyle.replace(/(^|\s)(it|italic|oblique)(?=\s|$)/g, " ").replace(/\s+/g, " ").replace(/^\s+|\s+$/g, "");
        for (var i = 0; i < FAMILY_TERM_OVERRIDES.length; i++) {
            var familyOverride = FAMILY_TERM_OVERRIDES[i];
            if (!familyOverride.familyPattern.test(familyName)) continue;
            if (!familyOverride.terms.hasOwnProperty(weightStyle)) return -1;
            var targetTerm = familyOverride.terms[weightStyle];
            for (var j = 0; j < WEIGHT_GROUPS.length; j++) {
                for (var k = 0; k < WEIGHT_GROUPS[j].length; k++) {
                    if (WEIGHT_GROUPS[j][k] === targetTerm) return j;
                }
            }
            return -1;
        }
        return -1;
    }

    /**
     * スタイル文字列に一致する WEIGHT_GROUPS のインデックスを返す
     * 幅の複合語を除いてから、完全一致を優先し、なければ長い語から順に語の境界つきで照合する
     * @param {string} normalizedStyle - 正規化済みのスタイル文字列
     * @returns {number} 一致したインデックス。見つからない場合は -1
     */
    function getWeightGroupIndex(normalizedStyle) {
        var weightStyle = normalizedStyle.replace(WIDTH_COMPOUND_PATTERN, " ").replace(/\s+/g, " ").replace(/^\s+|\s+$/g, "");
        if (weightStyle === "") return -1;

        var i, j;
        for (i = 0; i < WEIGHT_GROUPS.length; i++) {
            for (j = 0; j < WEIGHT_GROUPS[i].length; j++) {
                if (weightStyle === WEIGHT_GROUPS[i][j]) return i;
            }
        }

        for (i = 0; i < WEIGHT_TERM_PATTERNS.length; i++) {
            if (WEIGHT_TERM_PATTERNS[i].pattern.test(weightStyle)) return WEIGHT_TERM_PATTERNS[i].groupIndex;
        }

        return -1;
    }

    /**
     * W3・W600・25 Ultra Light のような数値スタイルを読み取る
     * @param {string} normalizedStyle - 正規化済みのスタイル文字列
     * @returns {object|null} value（数値）と digitCount（桁数）。数値スタイルでなければ null
     */
    function getNumericWeight(normalizedStyle) {
        var numericMatch = normalizedStyle.match(/^w?(\d{1,3})(?=\D|$)/);
        if (!numericMatch) return null;
        /* 09 のような0始まりの2桁以上は通し番号として扱う / Leading-zero numbers are serials, not weights */
        if (numericMatch[1].length > 1 && numericMatch[1].charAt(0) === "0") return null;
        return { value: parseInt(numericMatch[1], 10), digitCount: numericMatch[1].length };
    }

    // =========================================
    // ウェイト評価 / Weight scoring
    // =========================================

    /**
     * スタイル文字列に対する基本ウェイトスコアを取得する
     * @param {string} normalizedStyle - 正規化済みのスタイル文字列
     * @param {string} postscriptName - 小文字化した PostScript 名
     * @param {string} familyName - 小文字化したファミリー名
     * @returns {number} ウェイトの評価値（小さいほど細い）
     */
    function getBaseWeightScore(normalizedStyle, postscriptName, familyName) {
        var styleWords = normalizedStyle.split(/\s+/);
        var i;

        /* ファミリー独自の呼び方を最優先 / Family-specific names come first */
        var overrideGroupIndex = getFamilyOverrideGroupIndex(normalizedStyle, familyName);
        if (overrideGroupIndex !== -1) return 1000 + overrideGroupIndex;

        var applyFrutigerCorrection = (/frutiger/i.test(familyName) && /ultra ?light/.test(normalizedStyle));

        /* W0〜W9、W000〜W999、先頭数値（例：25 Ultra Light）/ Numeric styles */
        var numericWeight = getNumericWeight(normalizedStyle);
        if (numericWeight) return numericWeight.value;

        /* 特例：HelveticaNeue, Tazugane, UniversNextPro + Ultra Light → 999 */
        if (
            (
                /helveticaneue/i.test(postscriptName) ||
                /tazugane/i.test(postscriptName) ||
                /universnextpro/i.test(postscriptName)
            ) &&
            /ultralight|ultra light|ultlt/i.test(normalizedStyle)
        ) {
            return 999;
        }

        /* 単独語が italic / oblique / wide → Regular 扱い */
        if (styleWords.length === 1 && /^(italic|oblique|it|wide)$/.test(styleWords[0])) {
            return 1000 + REGULAR_GROUP_INDEX;
        }

        /* 装飾語だけなら Regular 扱い */
        if (styleWords.length === 1) {
            for (i = 0; i < DECORATION_ONLY_STYLES.length; i++) {
                if (styleWords[0] === DECORATION_ONLY_STYLES[i]) return 1000 + REGULAR_GROUP_INDEX;
            }
        }

        /* 完全一致・複合語一致（長い語優先）/ Exact match, then longest-term match */
        var groupIndex = getWeightGroupIndex(normalizedStyle);
        if (groupIndex !== -1) {
            var weightScore = 1000 + groupIndex;
            if (applyFrutigerCorrection && groupIndex === 4) weightScore -= 5;
            return weightScore;
        }

        /* fallbackScore：Regular 扱い */
        var fallbackScore = 1000 + REGULAR_GROUP_INDEX;
        if (applyFrutigerCorrection) fallbackScore -= 5;
        return fallbackScore;
    }

    /**
     * ウェイトと装飾語をあわせた並べ替え用の評価値を取得する
     * @param {object} fontInfo - readFontInfo() が返したフォント情報
     * @returns {number} 並べ替えに使う評価値
     */
    function getFontSortScore(fontInfo) {
        var styleName = normalizeStyle(fontInfo.style);
        var postscriptName = fontInfo.name.toLowerCase();
        var familyName = fontInfo.family.toLowerCase();

        /* 特例：PostScript名が「FuturaPT-Heavy」なら 1015 固定（加点処理なし）/ Fixed rank, no offsets */
        if (postscriptName === "futurapt-heavy") return 1015;

        var baseScore = getBaseWeightScore(styleName, postscriptName, familyName);
        var decorationOffset = 0;
        var styleWords = styleName.split(/\s+/);

        /* 装飾フラグ初期化 / Initialize decoration flags */
        var decorationFlags = {
            hasText: false,
            hasHeadline: false,
            hasCondensed: false,
            hasCn: false,
            hasExpanded: false,
            hasExtended: false,
            hasUltraCondensed: false,
            hasExtraCondensed: false,
            hasSemiCondensed: false,
            hasCompressed: false,
            hasExtraCompressed: false,
            hasCompact: false,
            hasDisplay: false,
            hasMicro: false,
            hasLow: false,
            hasWide: false
        };

        /* 装飾キーワードに応じたフラグ設定 / Set a flag for each decoration keyword */
        for (var i = 0; i < styleWords.length; i++) {
            var styleWord = styleWords[i];
            if (styleWord === "text") decorationFlags.hasText = true;
            if (styleWord === "headline") decorationFlags.hasHeadline = true;
            if (styleWord === "cond" || styleWord === "condensed") decorationFlags.hasCondensed = true;
            if (styleWord === "cn") decorationFlags.hasCn = true;
            if (styleWord === "expanded") decorationFlags.hasExpanded = true;
            if (styleWord === "extended") decorationFlags.hasExtended = true;
            if (styleWord === "semiextended" || (styleWord === "semi" && styleWords[i + 1] === "extended")) decorationFlags.hasExtended = true;
            if (styleWord === "semiexpanded" || (styleWord === "semi" && styleWords[i + 1] === "expanded")) decorationFlags.hasExpanded = true;
            if (styleWord === "ultracondensed" || (styleWord === "ultra" && styleWords[i + 1] === "condensed")) decorationFlags.hasUltraCondensed = true;
            if (styleWord === "extracondensed" || (styleWord === "extra" && styleWords[i + 1] === "condensed")) decorationFlags.hasExtraCondensed = true;
            if (styleWord === "semicondensed" || (styleWord === "semi" && styleWords[i + 1] === "condensed")) decorationFlags.hasSemiCondensed = true;
            if (styleWord === "compressed" || styleWord === "comp") decorationFlags.hasCompressed = true;
            if (styleWord === "extra" && styleWords[i + 1] === "compressed") decorationFlags.hasExtraCompressed = true;
            if (styleWord === "compact") decorationFlags.hasCompact = true;
            if (styleWord === "display") decorationFlags.hasDisplay = true;
            if (styleWord === "micro") decorationFlags.hasMicro = true;
            if (styleWord === "low") decorationFlags.hasLow = true;
            if (styleWord === "wide") decorationFlags.hasWide = true;
        }

        /* Italic 判定（全体 styleName に対して）/ Detect italic across the whole styleName */
        var isItalic = /italic|oblique|slanted|inclined|kursiv|\bit\b/.test(styleName);

        /* 加点処理（100刻み + 特例あり）/ Offsets in steps of 100, with exceptions */
        if (decorationFlags.hasDisplay) decorationOffset += 100;
        if (decorationFlags.hasCompressed) decorationOffset += 200;
        if (decorationFlags.hasCompact) decorationOffset += 300;
        if (decorationFlags.hasExpanded) decorationOffset += 400;
        if (decorationFlags.hasExtended) decorationOffset += 500;
        if (decorationFlags.hasUltraCondensed) decorationOffset += 600;
        if (decorationFlags.hasExtraCondensed) decorationOffset += 700;
        if (decorationFlags.hasSemiCondensed) decorationOffset += 850;

        /* Condensed系代表加点（複数条件一致でも一度のみ）/ Applied once even on multiple matches */
        if (
            decorationFlags.hasCondensed ||
            decorationFlags.hasCn ||
            decorationFlags.hasWide ||
            decorationFlags.hasSemiCondensed ||
            decorationFlags.hasExtraCompressed
        ) {
            decorationOffset += 900;
        }

        if (decorationFlags.hasHeadline) decorationOffset += 1000;
        if (decorationFlags.hasText) decorationOffset += 1100;
        if (decorationFlags.hasLow) decorationOffset += 1200;
        if (decorationFlags.hasMicro) decorationOffset += 1250;
        if (decorationFlags.hasWide) decorationOffset += 1275;
        if (decorationFlags.hasExtraCompressed) decorationOffset += 150; /* 特別加点 / Extra offset */
        if (isItalic) decorationOffset += 1300;

        return baseScore + decorationOffset;
    }

    /**
     * 数値スタイルのウェイトを5段階カテゴリーに変換する
     * @param {number} numericWeight - 数値ウェイト
     * @param {number} digitCount - 桁数（3=CSS相当、2=Adobe系、1=和文のW0〜W9）
     * @returns {string} 5段階カテゴリーのキー
     */
    function getWeightCategoryFromNumber(numericWeight, digitCount) {
        /* 100〜900（CSS相当）/ CSS-style numeric weight */
        if (digitCount >= 3) {
            if (numericWeight < 200) return "veryThin";
            if (numericWeight < 400) return "light";
            if (numericWeight < 500) return "regular";
            if (numericWeight < 700) return "semiBold";
            return "bold";
        }

        /* 25 Ultra Light 〜 95 Black（Adobe系）/ Adobe-style two-digit weight */
        if (digitCount === 2) {
            if (numericWeight < 40) return "veryThin";
            if (numericWeight < 50) return "light";
            if (numericWeight < 60) return "regular";
            if (numericWeight < 70) return "semiBold";
            return "bold";
        }

        /* W0〜W9（和文）/ Single-digit weight used by Japanese fonts */
        if (numericWeight <= 1) return "veryThin";
        if (numericWeight <= 3) return "light";
        if (numericWeight === 4) return "regular";
        if (numericWeight <= 6) return "semiBold";
        return "bold";
    }

    /**
     * WEIGHT_GROUPS のインデックスを5段階カテゴリーに変換する
     * @param {number} groupIndex - WEIGHT_GROUPS のインデックス
     * @returns {string} 5段階カテゴリーのキー
     */
    function getWeightCategoryFromGroupIndex(groupIndex) {
        if (groupIndex <= 2) return "veryThin";  /* hairline 〜 thin */
        if (groupIndex === 3) return "regular";  /* default（既定ウェイト）/ default weight */
        if (groupIndex <= 8) return "light";     /* ultralight 〜 light */
        if (groupIndex <= 13) return "regular";  /* book 〜 regular */
        if (groupIndex <= 16) return "semiBold"; /* medium 〜 demibold */
        return "bold";                           /* bold 以上 */
    }

    /**
     * フォントのウェイトを5段階カテゴリーに分類する
     * @param {object} fontInfo - readFontInfo() が返したフォント情報
     * @returns {string} veryThin / light / regular / semiBold / bold のいずれか
     */
    function getWeightCategory(fontInfo) {
        var normalizedStyle = normalizeStyle(fontInfo.style);

        var overrideGroupIndex = getFamilyOverrideGroupIndex(normalizedStyle, fontInfo.family.toLowerCase());
        if (overrideGroupIndex !== -1) return getWeightCategoryFromGroupIndex(overrideGroupIndex);

        var numericWeight = getNumericWeight(normalizedStyle);
        if (numericWeight) return getWeightCategoryFromNumber(numericWeight.value, numericWeight.digitCount);

        var groupIndex = getWeightGroupIndex(normalizedStyle);
        if (groupIndex === -1) return "regular";
        return getWeightCategoryFromGroupIndex(groupIndex);
    }

    // =========================================
    // フォント収集 / Font collection
    // =========================================

    /* 種類フィルターの判定に使う語（部分一致）。Compact は「装飾・特殊用途」なので comp から外す
       Words for the style filters (substring match); "compact" belongs to decor, not to "comp" */
    var TYPE_FILTER_PATTERNS = {
        basic:    /text|headline/,
        narrow:   /cond|cn|comp(?!act)/,
        wide:     /expanded|extended/,
        decor:    /compact|display/,
        sizeProp: /micro|low|wide/
    };

    /**
     * フォントの名前情報を1回だけ読み取って控える（DOMの読み直しを避ける）
     * @param {TextFont} textFont - 対象のフォント
     * @returns {object} textFont と name / family / style を持つフォント情報
     */
    function readFontInfo(textFont) {
        return {
            textFont: textFont,
            name: textFont.name || "",
            family: textFont.family || "",
            style: textFont.style || ""
        };
    }

    /**
     * 環境にないフォントの置き換え用の仮エントリか判定する
     * @param {object} fontInfo - readFontInfo() が返したフォント情報
     * @returns {boolean} 仮エントリなら true
     */
    function isPlaceholderFont(fontInfo) {
        /* 仮エントリはスタイルが空で、ファミリー名に PostScript 名が入る / Placeholders have no style and reuse the PostScript name as family */
        return fontInfo.style === "" && fontInfo.family === fontInfo.name;
    }

    /**
     * 引用符つき検索用に文字列を正規化する（空白・ハイフンを除去）
     * @param {string} sourceText - 対象の文字列
     * @returns {string} 正規化した文字列
     */
    function normalizeForSearch(sourceText) {
        return sourceText.toLowerCase().replace(/[\s\-　]/g, "");
    }

    /**
     * 検索語1つを解釈する（^ で先頭一致、引用符で空白・ハイフンを無視した一致）
     * @param {string} tokenText - 検索語の文字列
     * @returns {object|null} keyword / isPrefix / isQuoted を持つ検索語。空なら null
     */
    function parseSearchTerm(tokenText) {
        var termText = tokenText.toLowerCase();

        var isPrefix = (termText.charAt(0) === "^");
        if (isPrefix) termText = termText.substring(1);

        var isQuoted = (termText.length >= 2 && termText.charAt(0) === '"' && termText.charAt(termText.length - 1) === '"');
        if (isQuoted) termText = normalizeForSearch(termText.slice(1, -1));

        if (termText.length === 0) return null;
        return { keyword: termText, isPrefix: isPrefix, isQuoted: isQuoted };
    }

    /**
     * キーワード入力を AND / OR / NOT の検索条件に分解する
     * @param {string} rawKeyword - ダイアログで入力されたキーワード
     * @returns {object} andGroups（ORの配列をANDで並べたもの）と notTerms（除外する検索語）を持つ検索条件
     */
    function parseKeywordQuery(rawKeyword) {
        var keywordQuery = { andGroups: [], notTerms: [] };
        if (!rawKeyword) return keywordQuery;

        /* 全角の空白・カンマを半角に / Full-width space and comma to half-width */
        var normalizedKeyword = rawKeyword.replace(/　/g, " ").replace(/，/g, ",");

        /* 引用符で囲んだ語句は空白を含めて1語、+ は AND の区切り、空白・カンマは OR の区切り
           A quoted phrase is one token; "+" separates AND groups; spaces and commas separate OR terms */
        var tokens = normalizedKeyword.match(/[\-\^]*"[^"]*"|\+|[^\s,+]+/g) || [];

        var orGroup = [];
        for (var i = 0; i < tokens.length; i++) {
            if (tokens[i] === "+") {
                if (orGroup.length > 0) keywordQuery.andGroups.push(orGroup);
                orGroup = [];
                continue;
            }

            /* - 付きは除外。- だけの語は無視する / "-" marks a NOT term; a bare "-" is ignored */
            var isNot = (tokens[i].charAt(0) === "-");
            var searchTerm = parseSearchTerm(isNot ? tokens[i].substring(1) : tokens[i]);
            if (!searchTerm) continue;

            if (isNot) {
                keywordQuery.notTerms.push(searchTerm);
            } else {
                orGroup.push(searchTerm);
            }
        }
        if (orGroup.length > 0) keywordQuery.andGroups.push(orGroup);

        return keywordQuery;
    }

    /**
     * 検索語1つがフォント名・ファミリー名・スタイル名のいずれかに合致するか判定する
     * @param {object} searchTerm - parseSearchTerm() が返した検索語
     * @param {string} postscriptName - 小文字化した PostScript 名
     * @param {string} familyName - 小文字化したファミリー名
     * @param {string} styleName - 小文字化したスタイル名
     * @returns {boolean} 合致すれば true
     */
    function matchesKeywordTerm(searchTerm, postscriptName, familyName, styleName) {
        var candidateNames = [postscriptName, familyName, styleName];
        for (var i = 0; i < candidateNames.length; i++) {
            var candidateText = searchTerm.isQuoted ? normalizeForSearch(candidateNames[i]) : candidateNames[i];
            var matchIndex = candidateText.indexOf(searchTerm.keyword);
            if (searchTerm.isPrefix ? matchIndex === 0 : matchIndex !== -1) return true;
        }
        return false;
    }

    /**
     * フォントが検索条件に合致するか判定する
     * @param {object} keywordQuery - parseKeywordQuery() が返した検索条件
     * @param {string} postscriptName - 小文字化した PostScript 名
     * @param {string} familyName - 小文字化したファミリー名
     * @param {string} styleName - 小文字化したスタイル名
     * @returns {boolean} 合致すれば true
     */
    function matchesKeywordQuery(keywordQuery, postscriptName, familyName, styleName) {
        var i, j;

        /* NOT条件：含まれていたら除外 / Exclude when a NOT term matches */
        for (i = 0; i < keywordQuery.notTerms.length; i++) {
            if (matchesKeywordTerm(keywordQuery.notTerms[i], postscriptName, familyName, styleName)) return false;
        }

        /* AND × OR 条件 / AND groups of OR terms */
        for (i = 0; i < keywordQuery.andGroups.length; i++) {
            var orGroup = keywordQuery.andGroups[i];
            var orGroupMatched = false;

            for (j = 0; j < orGroup.length; j++) {
                if (matchesKeywordTerm(orGroup[j], postscriptName, familyName, styleName)) {
                    orGroupMatched = true;
                    break;
                }
            }

            if (!orGroupMatched) return false;
        }

        return true;
    }

    /**
     * フィルターのいずれかが選択されているか判定する
     * @param {object} filters - チェックボックスの選択状態
     * @returns {boolean} 1つでも選択されていれば true
     */
    function hasAnyFilterSelected(filters) {
        if (!filters) return false;
        for (var filterKey in filters) {
            if (filters.hasOwnProperty(filterKey) && filters[filterKey]) return true;
        }
        return false;
    }

    /**
     * 種類フィルターに合致するか判定する（複数カテゴリーへの該当を許容）
     * @param {string} styleName - 小文字化したスタイル文字列
     * @param {object} typeFilters - 種類フィルターの選択状態
     * @returns {boolean} 選択されたカテゴリーのいずれかに該当すれば true
     */
    function matchesTypeFilters(styleName, typeFilters) {
        for (var filterKey in TYPE_FILTER_PATTERNS) {
            if (!TYPE_FILTER_PATTERNS.hasOwnProperty(filterKey)) continue;
            if (typeFilters[filterKey] && TYPE_FILTER_PATTERNS[filterKey].test(styleName)) return true;
        }
        return false;
    }

    /**
     * 条件に合致するフォントを収集し、ファミリー単位にまとめる
     * @param {object} keywordQuery - parseKeywordQuery() が返した検索条件
     * @param {object} userInput - ダイアログで取得したユーザー入力
     * @returns {object} ファミリー名をキーにしたフォント情報の配列
     */
    function collectFonts(keywordQuery, userInput) {
        var groupedFonts = {};
        var seenNames = {};
        var weightFilters = userInput.weightFilters;
        var typeFilters = userInput.typeFilters;
        var useWeightFilter = hasAnyFilterSelected(weightFilters);
        var useTypeFilter = hasAnyFilterSelected(typeFilters);

        var installedFonts = app.textFonts;
        var fontCount = installedFonts.length;
        for (var i = 0; i < fontCount; i++) {
            var fontInfo = readFontInfo(installedFonts[i]);
            if (isPlaceholderFont(fontInfo)) continue;

            var postscriptName = fontInfo.name.toLowerCase();
            var familyName = fontInfo.family.toLowerCase();
            var styleName = fontInfo.style.toLowerCase();

            if (!matchesKeywordQuery(keywordQuery, postscriptName, familyName, styleName)) continue;

            /* ウェイト・種類フィルター：選択のある項目だけ絞り込む / Apply only the filters in use */
            if (useWeightFilter && !weightFilters[getWeightCategory(fontInfo)]) continue;
            if (useTypeFilter && !matchesTypeFilters(styleName, typeFilters)) continue;

            /* 同じ PostScript 名は1回だけ / Keep each PostScript name once */
            if (seenNames.hasOwnProperty(fontInfo.name)) continue;
            seenNames[fontInfo.name] = true;

            if (!groupedFonts.hasOwnProperty(fontInfo.family)) groupedFonts[fontInfo.family] = [];
            groupedFonts[fontInfo.family].push(fontInfo);
        }

        return groupedFonts;
    }

    /**
     * 各ファミリーをウェイト＋スタイル順に並べ替える（評価値は sortScore に控える）
     * @param {object} groupedFonts - ファミリー名をキーにしたフォント情報の配列
     * @returns {void}
     */
    function sortFontGroups(groupedFonts) {
        for (var familyName in groupedFonts) {
            if (!groupedFonts.hasOwnProperty(familyName)) continue;

            /* 評価値を先に1回だけ求めてから並べ替える / Score each font once, then sort */
            var familyFonts = groupedFonts[familyName];
            for (var i = 0; i < familyFonts.length; i++) {
                familyFonts[i].sortScore = getFontSortScore(familyFonts[i]);
            }
            /* 同点は PostScript 名順（並びを環境で変えない）/ Break ties by PostScript name */
            familyFonts.sort(function(a, b) {
                if (a.sortScore !== b.sortScore) return a.sortScore - b.sortScore;
                if (a.name < b.name) return -1;
                if (a.name > b.name) return 1;
                return 0;
            });
        }
    }

    /**
     * グループの合計フォント数を数える
     * @param {object} groupedFonts - ファミリー名をキーにしたフォント情報の配列
     * @returns {number} フォントの総数
     */
    function countFonts(groupedFonts) {
        var totalCount = 0;
        for (var familyName in groupedFonts) {
            if (!groupedFonts.hasOwnProperty(familyName)) continue;
            totalCount += groupedFonts[familyName].length;
        }
        return totalCount;
    }

    // =========================================
    // 描画 / Drawing
    // =========================================

    /**
     * 表示するテキスト内容を決定する
     * @param {object} fontInfo - readFontInfo() が返したフォント情報
     * @param {object} userInput - ダイアログで取得したユーザー入力
     * @returns {string} 描画する文字列
     */
    function getDisplayText(fontInfo, userInput) {
        var displayMode = userInput.displayMode;
        if (displayMode === "postscript") return fontInfo.name;
        if (displayMode === "alphabet") return SAMPLE_ALPHABET_TEXT;
        if (displayMode === "numbers") return SAMPLE_NUMBERS_TEXT;
        if (displayMode === "custom") return userInput.customText || "";

        /* family+style（既定）/ family+style (default) */
        var displayText = fontInfo.family + (fontInfo.style ? " " + fontInfo.style : "");
        if (userInput.showScore) displayText += " (" + fontInfo.sortScore + ")";
        return displayText;
    }

    /**
     * サンプル用のテキストフレームを作成して配置する
     * @param {Document} doc - 対象ドキュメント
     * @param {string} contents - 流し込む文字列
     * @param {number} left - 左端の座標
     * @param {number} top - 上端の座標
     * @param {TextFont} [textFont] - 適用するフォント（省略時は既定フォント）
     * @returns {TextFrame} 作成したテキストフレーム
     */
    function addSampleFrame(doc, contents, left, top, textFont) {
        var textFrame = doc.textFrames.add();
        textFrame.contents = contents;
        textFrame.textRange.characterAttributes.size = SAMPLE_FONT_SIZE;
        if (textFont) {
            try {
                textFrame.textRange.characterAttributes.textFont = textFont;
            } catch (e) {
                /* 適用できなかった枠は残さない / Do not leave the failed frame behind */
                textFrame.remove();
                throw e;
            }
        }
        textFrame.left = left;
        textFrame.top = top;
        textFrame.selected = true;
        return textFrame;
    }

    /**
     * ファミリー名を並べ替えて取得する（空のファミリーは除く）
     * @param {object} groupedFonts - ファミリー名をキーにしたフォント情報の配列
     * @returns {string[]} 並べ替え済みのファミリー名
     */
    function getSortedGroupLabels(groupedFonts) {
        var groupLabels = [];
        for (var familyName in groupedFonts) {
            if (!groupedFonts.hasOwnProperty(familyName)) continue;
            if (groupedFonts[familyName].length > 0) groupLabels.push(familyName);
        }
        groupLabels.sort();
        return groupLabels;
    }

    /**
     * 1ファミリー分の見出しとウェイト一覧を縦に描画し、占める範囲を測る
     * @param {Document} doc - 対象ドキュメント
     * @param {string} familyName - ファミリー名
     * @param {object[]} familyFonts - 並べ替え済みのフォント情報
     * @param {object} userInput - ダイアログで取得したユーザー入力
     * @param {number} left - 左端の座標
     * @param {number} top - 上端の座標
     * @returns {object} frames（作成した枠）と width / height を持つブロック
     */
    function drawFamilyBlock(doc, familyName, familyFonts, userInput, left, top) {
        var blockFrames = [];
        var blockWidth = 0;
        var currentTop = top;

        var headingText = "[" + familyName + "]" + (userInput.showWeightCount ? " (" + familyFonts.length + ")" : "");
        var headingFrame = addSampleFrame(doc, headingText, left, currentTop);
        blockFrames.push(headingFrame);
        blockWidth = headingFrame.width;
        currentTop -= headingFrame.height + SAMPLE_FONT_SIZE * 0.5;

        for (var i = 0; i < familyFonts.length; i++) {
            var fontInfo = familyFonts[i];
            try {
                var sampleFrame = addSampleFrame(doc, getDisplayText(fontInfo, userInput), left, currentTop, fontInfo.textFont);
                blockFrames.push(sampleFrame);
                blockWidth = Math.max(blockWidth, sampleFrame.width);
                currentTop -= sampleFrame.height;
            } catch (e) {
                /* 適用できないフォントは飛ばして続行 / Skip fonts that cannot be applied */
                $.writeln("描画失敗：" + fontInfo.name + " → " + e);
            }
        }

        return { frames: blockFrames, width: blockWidth, height: top - currentTop };
    }

    /**
     * 同じ位置に描いたファミリーのブロックを、列ごとの最大幅・行ごとの最大高さで格子状に並べ直す
     * @param {object[]} familyBlocks - drawFamilyBlock() が返したブロック
     * @param {number} columnCount - 列数
     * @returns {void}
     */
    function arrangeFamilyBlocks(familyBlocks, columnCount) {
        var columnWidths = [];
        var rowHeights = [];
        var i, j;

        for (i = 0; i < familyBlocks.length; i++) {
            var columnIndex = i % columnCount;
            var rowIndex = Math.floor(i / columnCount);
            columnWidths[columnIndex] = Math.max(columnWidths[columnIndex] || 0, familyBlocks[i].width);
            rowHeights[rowIndex] = Math.max(rowHeights[rowIndex] || 0, familyBlocks[i].height);
        }

        /* 各列・各行の開始位置（描画位置からのずれ）/ Offset of each column and row from the drawing origin */
        var columnOffsets = [0];
        for (i = 1; i < columnWidths.length; i++) {
            columnOffsets[i] = columnOffsets[i - 1] + columnWidths[i - 1] + SAMPLE_COLUMN_GAP;
        }
        var rowOffsets = [0];
        for (i = 1; i < rowHeights.length; i++) {
            rowOffsets[i] = rowOffsets[i - 1] + rowHeights[i - 1] + SAMPLE_ROW_GAP;
        }

        for (i = 0; i < familyBlocks.length; i++) {
            var dx = columnOffsets[i % columnCount];
            var dy = -rowOffsets[Math.floor(i / columnCount)];
            if (dx === 0 && dy === 0) continue;

            var blockFrames = familyBlocks[i].frames;
            for (j = 0; j < blockFrames.length; j++) {
                blockFrames[j].translate(dx, dy);
            }
        }
    }

    /**
     * ファミリーごとにウェイトを一覧描画する
     * @param {Document} doc - 対象ドキュメント
     * @param {object} groupedFonts - ファミリー名をキーにしたフォント情報の配列
     * @param {string[]} groupLabels - 並べ替え済みのファミリー名
     * @param {object} userInput - ダイアログで取得したユーザー入力
     * @param {number} startX - 描画開始位置の左端
     * @param {number} startY - 描画開始位置の上端
     * @returns {void}
     */
    function drawWeightSamples(doc, groupedFonts, groupLabels, userInput, startX, startY) {
        /* いったん同じ位置に描いて寸法を測り、あとで格子に並べる / Draw everything at the origin, measure, then lay out */
        var familyBlocks = [];
        for (var i = 0; i < groupLabels.length; i++) {
            familyBlocks.push(drawFamilyBlock(doc, groupLabels[i], groupedFonts[groupLabels[i]], userInput, startX, startY));
        }
        arrangeFamilyBlocks(familyBlocks, userInput.columns);
    }

    /**
     * ファミリーごとに代表フォント1つだけを1行で描画する
     * @param {Document} doc - 対象ドキュメント
     * @param {object} groupedFonts - ファミリー名をキーにしたフォント情報の配列
     * @param {string[]} groupLabels - 並べ替え済みのファミリー名
     * @param {object} userInput - ダイアログで取得したユーザー入力
     * @param {number} startX - 描画開始位置の左端
     * @param {number} startY - 描画開始位置の上端
     * @returns {void}
     */
    function drawCategorySamples(doc, groupedFonts, groupLabels, userInput, startX, startY) {
        for (var i = 0; i < groupLabels.length; i++) {
            var familyFonts = groupedFonts[groupLabels[i]];

            var headingText = groupLabels[i] + (userInput.showWeightCount ? " (" + familyFonts.length + ")" : "");
            var top = startY - i * CATEGORY_LINE_HEIGHT;

            /* 見出しは最も細いウェイトで組む（並べ替え済みなので先頭が最小）/ Heading uses the lightest weight; groups are pre-sorted */
            try {
                addSampleFrame(doc, headingText, startX, top, familyFonts[0].textFont);
            } catch (e) {
                /* フォントを適用できなくても見出しは残す / Keep the heading even if the font cannot be applied */
                $.writeln("カテゴリフォント適用失敗：" + familyFonts[0].name + " → " + e);
                addSampleFrame(doc, headingText, startX, top);
            }
        }
    }

    /**
     * アートボード上にフォントサンプルを描画する
     * @param {Document} doc - 対象ドキュメント
     * @param {object} groupedFonts - ファミリー名をキーにしたフォント情報の配列
     * @param {object} userInput - ダイアログで取得したユーザー入力
     * @returns {void}
     */
    function drawFontSamples(doc, groupedFonts, userInput) {
        var activeArtboard = doc.artboards[doc.artboards.getActiveArtboardIndex()];
        var artboardRect = activeArtboard.artboardRect;
        var startX = artboardRect[0] + ARTBOARD_PADDING;
        var startY = artboardRect[1] - ARTBOARD_PADDING;

        app.executeMenuCommand("deselectall");

        var groupLabels = getSortedGroupLabels(groupedFonts);

        if (userInput.showWeight) {
            drawWeightSamples(doc, groupedFonts, groupLabels, userInput, startX, startY);
        } else {
            drawCategorySamples(doc, groupedFonts, groupLabels, userInput, startX, startY);
        }
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * スクリプトの入口。ダイアログを表示し、フォントを収集して描画する
     * @returns {void}
     */
    function main() {
        try {
            if (app.documents.length === 0) {
                alert(getLabel(LABELS.alert.noDocument));
                return;
            }

            var doc = app.activeDocument;
            var userInput = showFontListDialog();
            if (!userInput) return;

            var keywordQuery = parseKeywordQuery(userInput.keyword);

            /* キーワード・ウェイト・種類のどれでも絞り込まないときは全フォントが対象になるため確認する
               Confirm when neither the keyword nor any filter narrows the list */
            var isUnfiltered = keywordQuery.andGroups.length === 0 &&
                !hasAnyFilterSelected(userInput.weightFilters) &&
                !hasAnyFilterSelected(userInput.typeFilters);
            if (isUnfiltered && !confirmShowAllFonts()) return;

            var groupedFonts = collectFonts(keywordQuery, userInput);
            sortFontGroups(groupedFonts);

            if (countFonts(groupedFonts) === 0) {
                alert(getLabel(LABELS.alert.noMatchingFont));
                return;
            }

            drawFontSamples(doc, groupedFonts, userInput);
        } catch (e) {
            alert(getLabel(LABELS.alert.errorOccurred) + e.message);
        }
    }

    main(); /* スクリプト実行開始 / Start */

})();
