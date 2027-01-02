#target illustrator
#targetengine "VariableDataImportEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.VariableDataImport
Meta-Default-language=ja
Name=CSVのデータをテンプレートに流し込むデータ結合
Name[en]=Merge CSV/TSV data into an Illustrator template
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.6.14
Release-Date=2026-01-22
Tags=data,データ
X-com.swwwitch-Script-Name=VariableDataImport
X-com.swwwitch-Updated=2027-01-02
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/VariableDataImport.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/VariableDataImport.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n741c9f28d0fd
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/data/VariableDataImport.jsx
Description-BEGIN
[ja]
CSV／タブ区切りテキストのデータを、Illustratorのテンプレートに流し込むデータ結合スクリプトです。
テキストフレーム内の `<変数名>` タグを列の値に置き換え、データ件数ぶんのアートボードを生成します。
[en]
A data-merge script that pours CSV / TSV data into an Illustrator template.
It replaces `<tag>` placeholders inside text frames with values from a column and generates one artboard per data row.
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
    "Version": "1.6.14",
    "Name": "CSVのデータをテンプレートに流し込むデータ結合",
    "X-com.swwwitch-Script-Name": "VariableDataImport",
    "X-com.swwwitch-Updated": "2027-01-02",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/VariableDataImport.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/VariableDataImport.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n741c9f28d0fd",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/data/VariableDataImport.jsx"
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
    var DATA_FILE_PATTERN = /\.(txt|csv)$/i; /* データファイルとして拾う拡張子 / data file extensions */
    var ARTBOARD_NAME_PREFIX = "Data_";      /* 名前が空のときのアートボード名 / fallback artboard name */
    var DEFAULT_FILE_SUFFIX = "";            /* ファイル名に挟む既定の文字列（既定は挟まない）/ default file-name suffix (none) */
    var ARTBOARD_GAP_STEP = 10;              /* アートボード間隔の丸め単位（pt） / gap rounding step in pt */
    var ARTBOARD_GAP_DIVISOR = 5;            /* 間隔の初期値＝雛形幅/この値 / gap default divisor */
    var TAX_RATE = 0.1;                      /* 消費税率（税込金額からの逆算に使う）/ consumption tax rate */
    /* アートボード名に使いたい列名（先に書いたものほど優先）/ Preferred artboard-name columns, most preferred first */
    var ARTBOARD_NAME_KEYWORDS = ["名前", "御中", "宛先", "様", "会社名"];
    /* 税込金額が入っていそうな列名 / Column names that look like a tax-included amount */
    var TAX_INCLUDED_COLUMN_PATTERN = /税込|金額|価格|料金|定価|合計|price|amount|total|cost|fee/i;

    // =========================================
    // 上限と制約 / Limits
    // =========================================
    var MAX_ARTBOARD_COUNT = 1000;   /* 生成できるアートボードの上限 / artboard count limit */
    var CANVAS_MAX_SIZE = 16383;     /* Illustratorのカンバス最大寸法（pt） / max canvas size in pt */
    var MAX_TAG_REPLACEMENTS = 1000; /* 1フレーム内で同一タグを置換する上限 / replacement guard */
    /* ファイル名に使えない文字 / Characters not allowed in a file name */
    var FILE_NAME_FORBIDDEN_PATTERN = /[\\\/:*?"<>|]/g;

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

    var FIELD_LABEL_WIDTH = { ja: 165, en: 195 };   /* 流し込み設定パネルのラベル幅 / settings label width */
    var FILE_DROPDOWN_SIZE = [350, 25];             /* ファイル選択ドロップダウン / file dropdown */
    var COLUMN_DROPDOWN_SIZE = [200, 25];           /* 列選択ドロップダウン / column dropdown */
    var TAG_MAPPING_ROW_SPACING = 6;                /* 変数と列の対応行の行間 / mapping row spacing */
    var SAMPLE_VALUE_WIDTH = 150;                   /* 対応行に出す実データの表示幅 / sample value width */
    var SAMPLE_VALUE_MAX_CHARS = 18;                /* 対応行に出す実データの表示文字数 / sample value length */
    var SAMPLE_VALUE_COLOR = [0.45, 0.45, 0.45, 1]; /* 実データの文字色（補助表示）/ sample value colour */
    var ARTBOARD_GAP_INPUT_SIZE = [60, 25];         /* 間隔入力欄 / gap input field */
    var ARTBOARD_COLUMN_INPUT_SIZE = [60, 25];      /* 列数入力欄 / column count input field */
    var FILE_SUFFIX_INPUT_SIZE = [120, 25];         /* 接尾辞の入力欄 / file suffix input field */
    var DATA_LIST_BOUNDS = [0, 0, 550, 180];        /* データ一覧リスト / data list box */
    var PROGRESS_BAR_WIDTH = 300;                   /* 進捗バーの幅 / progress bar width */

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
        /* ダイアログ / Dialog */
        dialog: {
            title: { ja: "データ結合", en: "Data Merge" }
        },
        /* パネル見出し / Panel titles */
        panel: {
            dataFile: { ja: "データファイル", en: "Data File" },
            tagMapping: { ja: "変数とデータ列の対応", en: "Variable Mapping" },
            fileName: { ja: "ファイル名", en: "File Name" },
            settings: { ja: "アートボード設定", en: "Artboard Settings" },
            settingsCount: { ja: "アートボード設定（#count#）", en: "Artboard Settings (#count#)" }
        },
        /* フィールド見出し（コロンは labelText で付与）/ Field labels (colon added by labelText) */
        fieldLabel: {
            file: { ja: "ファイル", en: "File" },
            artboardNameColumn: { ja: "アートボード名", en: "Artboard name" },
            gap: { ja: "アートボード間隔", en: "Artboard gap" },
            columnCount: { ja: "列数", en: "Columns" },
            fileBaseName: { ja: "ベース名", en: "Base name" },
            fileSuffix: { ja: "接尾辞", en: "Suffix" },
            fileSeparator: { ja: "区切り文字", en: "Separator" },
            fileNameResult: { ja: "保存名", en: "Saved as" }
        },
        /* モード切替のラジオボタン / Mode radio buttons */
        radio: {
            autoMatch: { ja: "列名で自動対応", en: "Match by column name" },
            manualMapping: { ja: "手動で対応づけ", en: "Map manually" },
            hyphen: { ja: "ハイフン", en: "Hyphen" },
            underscore: { ja: "アンダースコア", en: "Underscore" }
        },
        /* ドロップダウン項目 / Dropdown items */
        dropdown: {
            noColumn: { ja: "（対応なし）", en: "(none)" },
            netSuffix: { ja: "（税抜）", en: " (excl. tax)" },
            taxSuffix: { ja: "（税額）", en: " (tax)" }
        },
        /* パネル内の補足表示 / Inline messages */
        message: {
            noTags: { ja: "アートボード1に <変数名> が見つかりません。", en: "No <tag> found on artboard 1." }
        },
        /* チェックボックス / Checkboxes */
        checkbox: {
            preview: { ja: "プレビュー", en: "Preview" },
            taxCalc: { ja: "消費税を自動計算", en: "Calculate consumption tax" },
            fileDate: { ja: "日付を付ける", en: "Append date" },
            fileTime: { ja: "時刻を付ける", en: "Append time" }
        },
        /* ボタン / Buttons */
        button: {
            cancel: { ja: "キャンセル", en: "Cancel" },
            run: { ja: "複製して流し込む", en: "Duplicate and Merge" }
        },
        /* 進捗表示 / Progress window */
        progress: {
            title: { ja: "流し込み中...", en: "Merging..." }
        },
        /* ヘルプチップ / Tooltips */
        tooltip: {
            file: {
                ja: "開いているドキュメントと同じフォルダーにある CSV / TSV ファイルを選びます。",
                en: "Choose a CSV / TSV file in the same folder as the open document."
            },
            tagMapping: {
                ja: "カンバス上の <変数名> に流し込むデータ列を選びます。\n名前が一致する列は自動で選ばれます。\n変更するとプレビューは解除されます。",
                en: "Choose the data column merged into each <tag> on the canvas.\nColumns with a matching name are selected automatically.\nChanging it turns the preview off."
            },
            mappingMode: {
                ja: "列名で自動対応：<変数名> と同じ名前のデータ列をそのまま使います。\n手動で対応づけ：変数ごとに使うデータ列を選びます。",
                en: "Match by column name: use the data column whose name matches each <tag>.\nMap manually: choose the data column for each variable."
            },
            taxCalc: {
                ja: "税込金額の列から、税抜価格と税額を計算した項目をポップアップメニューに足します。\n税抜＝税込÷1.1の四捨五入、税額＝税込−税抜です。\n税込金額の列が1つに絞れないときは使えません。",
                en: "Adds derived items to the popup menus: the amount excluding tax, and the tax itself.\nExcl. tax = round(total / 1.1); tax = total - excl. tax.\nUnavailable unless a single tax-included column can be identified."
            },
            dataList: {
                ja: "読み込んだデータの一覧です。\n1行目がヘッダー行、2行目以降が1件ずつアートボードになります。",
                en: "The imported data.\nLine 1 is the header row; each line after it becomes one artboard."
            },
            artboardNameSample: {
                ja: "各アートボードに実際に付く名前です。\n値が空の行は Data_1、Data_2... になります。",
                en: "The name each artboard actually gets.\nRows with an empty value fall back to Data_1, Data_2, and so on."
            },
            sampleValue: {
                ja: "選んだ列に入っている、データの1件目（ファイルの2行目）の値です。",
                en: "The value of the first data row (line 2 of the file) in the selected column."
            },
            artboardNameColumn: {
                ja: "各アートボード名に使うデータ列を選びます。\n「名前」「御中」「宛先」「様」「会社名」を含む列があれば、それを初期値にします。",
                en: "Choose the data column used for each artboard name.\nA column whose name contains 名前 / 御中 / 宛先 / 様 / 会社名 is preselected."
            },
            columnCount: {
                ja: "横に並べるアートボードの数です。\n空欄にして確定すると、グリッドが正方形に近くなる列数が入ります。\n↑↓キーや∧∨で増減できます（shift併用で10の倍数へ）。\nカンバスに収まらない値は、収まる最大数に丸めます。",
                en: "How many artboards to place side by side.\nLeave it empty and commit to fill in the count that makes the grid closest to a square.\nStep it with the arrow keys or the stepper buttons (hold shift to snap to tens).\nValues that do not fit the canvas are clamped to the maximum that does."
            },
            fileBaseName: {
                ja: "複製して保存するファイル名の本体です。\n空にすると元のファイル名を使います。",
                en: "The base of the duplicated file's name.\nLeave it empty to reuse the original file name."
            },
            fileSuffix: {
                ja: "ベース名の後ろに、区切り文字を挟んで付ける文字列です。\n空にすると付けません。",
                en: "Appended after the base name, joined with the separator.\nLeave it empty to omit it."
            },
            fileDate: {
                ja: "ファイル名の末尾に保存日（YYYYMMDD）を付けます。",
                en: "Appends the save date (YYYYMMDD) to the end of the file name."
            },
            fileTime: {
                ja: "ファイル名の末尾に保存時刻（HHMMSS）を付けます。",
                en: "Appends the save time (HHMMSS) to the end of the file name."
            },
            fileSeparator: {
                ja: "ベース名・接尾辞・日付・時刻をつなぐ文字です。",
                en: "The character that joins the base name, suffix, date, and time."
            },
            fileNameResult: {
                ja: "この名前で、元ファイルと同じフォルダーに複製して保存します。",
                en: "The duplicate is saved under this name, in the original file's folder."
            },
            gap: {
                ja: "複製するアートボード同士の間隔です。縦横とも同じ間隔で、単位はptです。\n↑↓キーや∧∨で10ptずつ増減できます。\n確定時に10pt単位へ丸めます。",
                en: "The gap between duplicated artboards, applied both horizontally and vertically, in points.\nStep it by 10 pt with the arrow keys or the stepper buttons.\nThe value is rounded to 10 pt increments when committed."
            },
            preview: {
                ja: "元ファイルを変更せず、複製ファイルで流し込み結果を確認します。\n保存していない編集は反映されません。",
                en: "Preview the import result in a duplicate file without changing the original.\nUnsaved edits are not reflected."
            },
            cancel: {
                ja: "プレビュー用に作成したファイルを削除して閉じます。",
                en: "Remove the preview file and close the dialog."
            },
            run: {
                ja: "元ドキュメントを別名保存で複製し、複製側にデータを流し込みます。",
                en: "Duplicate the original document with Save As and import the data into the copy."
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
        /* 警告・完了メッセージ / Alerts */
        alert: {
            noDoc: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            needSave: { ja: "ドキュメントを保存してから実行してください。", en: "Please save the document before running." },
            noDataFiles: { ja: "同じフォルダーに.txtまたは.csvファイルが見つかりませんでした。", en: "No .txt or .csv files found in the same folder." },
            noTemplate: { ja: "アートボード1に、ロックも非表示もされていないオブジェクトがありません。", en: "No unlocked, visible objects found on artboard 1." },
            emptyFile: { ja: "選択したファイルにヘッダー行がありません。", en: "The selected file has no header row." },
            fileOpenFailed: { ja: "選択したファイルを開けませんでした。", en: "Could not open the selected file." },
            done: {
                ja: "完了しました。\n#count# 件を処理し、次のファイルに保存しました。\n\n#filename#",
                en: "Done.\nProcessed #count# rows and saved to:\n\n#filename#"
            },
            sameAsOriginal: {
                ja: "保存名が元のファイルと同じです。\n元ファイルを上書きしてしまうため実行できません。\n［ファイル名］で接尾辞・日付・時刻のいずれかを設定してください。",
                en: "The saved name matches the original file.\nRunning would overwrite the original, so it is blocked.\nSet a suffix, date, or time under File Name."
            },
            overwrite: {
                ja: "次のファイルはすでに存在します。上書きしますか？\n\n#filename#",
                en: "This file already exists. Overwrite it?\n\n#filename#"
            },
            dupFailed: {
                ja: "ドキュメントの複製に失敗しました。\n\n#detail#",
                en: "Failed to duplicate the document.\n\n#detail#"
            },
            tooManyData: {
                ja: "データ件数（#count# 件）がカンバスに収まりません。\n現在の設定では最大 #max# 件まで配置できます。\nアートボード間隔を小さくするか、［列数］を空欄に戻すか、データ件数を減らしてください。",
                en: "The number of rows (#count#) does not fit on the canvas.\nUp to #max# artboards can be placed with the current settings.\nReduce the artboard gap, clear the Columns field, or reduce the number of rows."
            }
        }
    };

    // =========================================
    // ユーティリティ / Utilities
    // =========================================

    /**
     * 文字列の前後の空白を取り除き、先頭のBOM（U+FEFF）があれば除去する
     * @param {string} rawText - 対象の文字列
     * @returns {string} BOMと前後の空白を取り除いた文字列
     */
    function trimAndStripBom(rawText) {
        var cleanedText = String(rawText);
        if (cleanedText.length && cleanedText.charCodeAt(0) === 65279) cleanedText = cleanedText.substring(1);
        return cleanedText.replace(/^\s+|\s+$/g, "");
    }

    /**
     * 補助表示用に、長い文字列を切り詰める
     * @param {string} fullText - 対象の文字列
     * @returns {string} 表示用の文字列
     */
    function truncateForDisplay(fullText) {
        var displayText = String(fullText);
        return (displayText.length > SAMPLE_VALUE_MAX_CHARS) ? (displayText.substring(0, SAMPLE_VALUE_MAX_CHARS) + "...") : displayText;
    }

    /**
     * データ行から表示用のセル文字列を取り出す（"0" を空扱いしない）
     * @param {string[]} cellValues - 1行分のデータ値
     * @param {number} cellIndex - 取り出す列の番号
     * @returns {string} セルの文字列（無ければ空文字）
     */
    function cellText(cellValues, cellIndex) {
        return (cellValues[cellIndex] != null) ? String(cellValues[cellIndex]) : "";
    }

    /**
     * 1桁の数値を0詰めで2桁にする
     * @param {number} numberValue - 対象の数値
     * @returns {string} 2桁の文字列
     */
    function padTwoDigits(numberValue) {
        return (numberValue < 10 ? "0" : "") + String(numberValue);
    }

    /**
     * 現在の日付を YYYYMMDD の形にする
     * @returns {string} 日付の文字列
     */
    function buildDateStamp() {
        var now = new Date();
        return String(now.getFullYear()) + padTwoDigits(now.getMonth() + 1) + padTwoDigits(now.getDate());
    }

    /**
     * 現在の時刻を HHMMSS の形にする
     * @returns {string} 時刻の文字列
     */
    function buildTimeStamp() {
        var now = new Date();
        return padTwoDigits(now.getHours()) + padTwoDigits(now.getMinutes()) + padTwoDigits(now.getSeconds());
    }

    /**
     * ファイル名に使えない文字と前後の空白を取り除く
     * @param {string} namePart - 対象の文字列
     * @returns {string} ファイル名に使える文字列
     */
    function sanitizeFileNamePart(namePart) {
        return String(namePart).replace(FILE_NAME_FORBIDDEN_PATTERN, "").replace(/^\s+|\s+$/g, "");
    }

    /**
     * 名前を照合用に正規化する（空白・アンダースコア・ハイフンを除いて小文字化）
     * @param {string} nameText - 対象の文字列
     * @returns {string} 正規化した文字列
     */
    function normalizeNameForMatch(nameText) {
        return String(nameText).replace(/[\s\u3000_\-]/g, "").toLowerCase();
    }

    /**
     * グリッド全体の外形サイズを求める
     * @param {number} columnCount - 列数
     * @param {number} rowCount - 行数
     * @param {number} cellWidth - 1セルの幅（pt）
     * @param {number} cellHeight - 1セルの高さ（pt）
     * @param {number} artboardGap - アートボード間隔（pt）
     * @returns {{width: number, height: number}} グリッド全体の幅と高さ
     */
    function calcGridSize(columnCount, rowCount, cellWidth, cellHeight, artboardGap) {
        return {
            width: columnCount * cellWidth + (columnCount - 1) * artboardGap,
            height: rowCount * cellHeight + (rowCount - 1) * artboardGap
        };
    }

    // =========================================
    // ダイアログ部品 / Dialog helpers
    // =========================================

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

    /**
     * 設定パネル用に、一定幅のコロン付きラベルを追加して項目を縦に揃える
     * @param {Group} parentGroup - ラベルを追加するグループ
     * @param {string} labelKey - ラベルの階層キー
     * @returns {StaticText} 追加したラベル
     */
    function addFieldLabel(parentGroup, labelKey) {
        /* justify は生成時にしか効かない / justify only takes effect at creation time */
        var fieldLabel = parentGroup.add("statictext", undefined, labelText(labelKey), { justify: "right" });
        fieldLabel.preferredSize.width = FIELD_LABEL_WIDTH[uiLang] || FIELD_LABEL_WIDTH.en;
        return fieldLabel;
    }

    /**
     * ∧∨と入力欄を隙間0で突き合わせて並べる group を、行に足す
     * @param {Group} parentGroup - 追加先の行
     * @returns {Group} ∧∨と入力欄を入れる group
     */
    function addStepperFieldGroup(parentGroup) {
        var stepperFieldGroup = parentGroup.add("group");
        stepperFieldGroup.orientation = "row";
        stepperFieldGroup.alignChildren = ["left", "center"];
        stepperFieldGroup.spacing = 0;
        stepperFieldGroup.margins = 0;
        return stepperFieldGroup;
    }

    /**
     * 実データ（データの1件目）を出す補助表示を、行の右端に足す
     * @param {Group} parentGroup - 追加先のグループ
     * @param {string} sampleText - 表示する文字列
     * @param {string} tooltipKey - ヘルプチップの階層キー
     * @returns {StaticText} 追加した補助表示
     */
    function addSampleValueLabel(parentGroup, sampleText, tooltipKey) {
        var sampleValueLabel = parentGroup.add("statictext", undefined, sampleText);
        sampleValueLabel.preferredSize.width = SAMPLE_VALUE_WIDTH;
        sampleValueLabel.helpTip = getLabel(tooltipKey);
        applySampleValueColor(sampleValueLabel);
        return sampleValueLabel;
    }

    /**
     * 補助表示であることが分かるよう、文字色を淡くする
     * @param {StaticText} targetLabel - 対象の表示
     * @returns {void}
     */
    function applySampleValueColor(targetLabel) {
        var labelGraphics = targetLabel.graphics;
        labelGraphics.foregroundColor = labelGraphics.newPen(labelGraphics.PenType.SOLID_COLOR, SAMPLE_VALUE_COLOR, 1);
    }

    /**
     * ドロップダウンの表示を、onChangeを発火させずに選び直す
     * @param {DropDownList} targetDropdown - 対象のドロップダウン
     * @param {number} itemIndex - 選び直す項目の番号
     * @returns {void}
     */
    function setDropdownSelectionSilently(targetDropdown, itemIndex) {
        if (itemIndex == null || itemIndex < 0 || itemIndex >= targetDropdown.items.length) return;
        var savedOnChange = targetDropdown.onChange;
        targetDropdown.onChange = null;
        if (!targetDropdown.selection || targetDropdown.selection.index !== itemIndex) {
            targetDropdown.selection = itemIndex;
        }
        targetDropdown.onChange = savedOnChange;
    }

    // =========================================
    // CSV / TSV の解析 / CSV / TSV parsing
    // =========================================

    /**
     * データ1行を区切り文字で分割する（CSVは引用符・""エスケープも解釈）
     * @param {string} dataLine - 1行分の文字列
     * @param {string} delimiter - 区切り文字（"," または "\t"）
     * @returns {string[]} 分割したフィールド
     */
    function parseDataLine(dataLine, delimiter) {
        if (delimiter === "\t") return dataLine.split("\t");
        var parsedFields = [], currentField = "", inQuotes = false;
        for (var i = 0; i < dataLine.length; i++) {
            var currentChar = dataLine.charAt(i);
            if (inQuotes) {
                if (currentChar !== '"') currentField += currentChar;
                else if (dataLine.charAt(i + 1) === '"') { currentField += '"'; i++; } /* "" は引用符1つ / escaped quote */
                else inQuotes = false;
            } else if (currentChar === '"') {
                inQuotes = true;
            } else if (currentChar === delimiter) {
                parsedFields.push(currentField);
                currentField = "";
            } else {
                currentField += currentChar;
            }
        }
        parsedFields.push(currentField);
        return parsedFields;
    }

    /**
     * バイト列がUTF-8として妥当か判定する
     * @param {string} byteString - 1バイト＝1文字で読み込んだ文字列（BINARY読み）
     * @returns {boolean} UTF-8として解釈できればtrue
     */
    function isValidUtf8(byteString) {
        var i = 0, byteCount = byteString.length;
        while (i < byteCount) {
            var leadByte = byteString.charCodeAt(i);
            if (leadByte <= 0x7F) { i++; continue; }
            var followByteCount;
            if (leadByte >= 0xC2 && leadByte <= 0xDF) followByteCount = 1;
            else if (leadByte >= 0xE0 && leadByte <= 0xEF) followByteCount = 2;
            else if (leadByte >= 0xF0 && leadByte <= 0xF4) followByteCount = 3;
            else return false;
            if (i + followByteCount >= byteCount) return false;
            for (var j = 1; j <= followByteCount; j++) {
                var followByte = byteString.charCodeAt(i + j);
                if (followByte < 0x80 || followByte > 0xBF) return false;
            }
            i += followByteCount + 1;
        }
        return true;
    }

    /**
     * データファイルを読み込む（UTF-8として解釈できなければShift-JISで読み直す）
     * @param {File} dataFile - 読み込むファイル
     * @returns {string} ファイル全体の文字列（読み込めなければnull）
     */
    function readDataFileText(dataFile) {
        /* まずバイト列として読み、エンコーディングを判定 / Read raw bytes to detect the encoding */
        var rawByteString = readFileWithEncoding(dataFile, "BINARY");
        if (rawByteString === null) return null;
        return readFileWithEncoding(dataFile, isValidUtf8(rawByteString) ? "UTF-8" : "SJIS");
    }

    /**
     * 指定のエンコーディングでファイル全体を読む
     * @param {File} dataFile - 読み込むファイル
     * @param {string} encoding - ExtendScriptのエンコーディング名（"BINARY" / "UTF-8" / "SJIS"）
     * @returns {string} ファイル全体の文字列（開けなければnull）
     */
    function readFileWithEncoding(dataFile, encoding) {
        dataFile.encoding = encoding;
        if (!dataFile.open("r")) return null;
        var fileContent = dataFile.read();
        dataFile.close();
        return fileContent;
    }

    /**
     * ヘッダー行を解析し、BOM・前後空白を除いた列名を返す
     * @param {string} headerLine - ヘッダー行の文字列
     * @param {string} delimiter - 区切り文字
     * @returns {string[]} 正規化した列名
     */
    function parseColumnNames(headerLine, delimiter) {
        var columnNames = parseDataLine(headerLine, delimiter);
        for (var i = 0; i < columnNames.length; i++) {
            columnNames[i] = trimAndStripBom(columnNames[i]);
        }
        return columnNames;
    }

    /**
     * 列名がひとつでも入っているか判定する（空ファイル対策）
     * @param {string[]} columnNames - 列名の配列
     * @returns {boolean} ひとつでも空でなければtrue
     */
    function hasAnyColumnName(columnNames) {
        for (var i = 0; i < columnNames.length; i++) {
            if (columnNames[i] !== "") return true;
        }
        return false;
    }

    /**
     * ヘッダー行より後を解析し、前後空白を除いたデータ行の配列を返す
     * @param {string[]} fileLines - ファイルを行分割した配列
     * @param {string} delimiter - 区切り文字
     * @returns {Array<string[]>} データ行の配列
     */
    function parseDataRows(fileLines, delimiter) {
        var parsedRows = [];
        for (var i = 1; i < fileLines.length; i++) {
            if (fileLines[i] === "") continue;
            var cellValues = parseDataLine(fileLines[i], delimiter);
            for (var j = 0; j < cellValues.length; j++) {
                cellValues[j] = String(cellValues[j]).replace(/^\s+|\s+$/g, "");
            }
            parsedRows.push(cellValues);
        }
        return parsedRows;
    }

    // =========================================
    // 金額と消費税 / Amounts and tax
    // =========================================

    /**
     * 金額の文字列を数値にする（3桁区切り・通貨記号・全角数字を許容する）
     * @param {string} amountText - 対象の文字列
     * @returns {number} 金額（数値として読めなければnull）
     */
    function parseAmount(amountText) {
        var normalizedText = String(amountText).replace(/[０-９]/g, function (fullWidthDigit) {
            return String.fromCharCode(fullWidthDigit.charCodeAt(0) - 0xFEE0);
        });
        normalizedText = normalizedText.replace(/[,\s\u3000\u00A5\uFFE5$円]/g, "");
        if (!/^-?\d+(\.\d+)?$/.test(normalizedText)) return null;
        return Number(normalizedText);
    }

    /**
     * 金額を文字列にする（元の値が3桁区切りなら、区切りも付け直す）
     * @param {number} amount - 金額
     * @param {string} sourceText - 元になった文字列
     * @returns {string} 表示用の文字列
     */
    function formatAmount(amount, sourceText) {
        var amountText = String(amount);
        if (String(sourceText).indexOf(",") === -1) return amountText;

        var sign = (amountText.charAt(0) === "-") ? "-" : "";
        var digits = sign ? amountText.substring(1) : amountText;
        var groupedDigits = "";
        while (digits.length > 3) {
            groupedDigits = "," + digits.substring(digits.length - 3) + groupedDigits;
            digits = digits.substring(0, digits.length - 3);
        }
        return sign + digits + groupedDigits;
    }

    /**
     * 列の値を取り出す（本体・税は税込金額から逆算する）
     * 本体は端数を四捨五入し、税は税込との差にするため、本体＋税は必ず税込に一致する
     * @param {{columnIndex: number, valueKind: string}} columnSource - 対応づけた列
     * @param {string[]} rowValues - 1行分のデータ値
     * @returns {string} 流し込む文字列
     */
    function resolveSourceValue(columnSource, rowValues) {
        var rawText = cellText(rowValues, columnSource.columnIndex);
        if (columnSource.valueKind === "raw") return rawText;

        var taxIncludedAmount = parseAmount(rawText);
        if (taxIncludedAmount === null) return rawText; /* 金額として読めなければそのまま / leave as-is */

        var netAmount = Math.round(taxIncludedAmount / (1 + TAX_RATE));
        var resolvedAmount = (columnSource.valueKind === "tax") ? (taxIncludedAmount - netAmount) : netAmount;
        return formatAmount(resolvedAmount, rawText);
    }

    // =========================================
    // ドキュメント操作 / Document helpers
    // =========================================

    /**
     * Illustratorの最大カンバス範囲を取得する（一時レイヤーで原点を測定）
     * @returns {number[]} [left, top, right, bottom]
     */
    function getCanvasBounds() {
        var measuredDocument = app.activeDocument;
        var wasModified = measuredDocument.modified; /* 計測前の変更フラグを退避 / remember the flag before measuring */
        var probeLayer = measuredDocument.layers.add();
        var probeTextFrame = probeLayer.textFrames.add();
        var canvasLeft = probeTextFrame.matrix.mValueTX;
        var canvasTop = probeTextFrame.matrix.mValueTY;
        probeLayer.remove();
        measuredDocument.modified = wasModified; /* 一時レイヤーで立った変更フラグを元に戻す / restore the flag */
        return [canvasLeft, canvasTop, canvasLeft + CANVAS_MAX_SIZE, canvasTop - CANVAS_MAX_SIZE];
    }

    /**
     * アートボード0上の雛形オブジェクトを集める
     * 選択は複製操作で変化しうるので、配列に控えてから返す
     * @param {Document} targetDocument - 対象のドキュメント
     * @returns {PageItem[]} 雛形オブジェクト（見つからなければ空配列）
     */
    function collectTemplateItems(targetDocument) {
        targetDocument.artboards.setActiveArtboardIndex(0);
        targetDocument.selectObjectsOnActiveArtboard();
        var selectedItems = targetDocument.selection;
        var templateItems = [];
        if (!selectedItems) return templateItems;
        for (var i = 0; i < selectedItems.length; i++) {
            templateItems.push(selectedItems[i]);
        }
        return templateItems;
    }

    /**
     * オブジェクトを再帰的に走査し、テキスト内の `<変数名>` を重複なく集める
     * @param {PageItem} pageItem - 走査対象のオブジェクト
     * @param {string[]} tagNames - 見つかった変数名を追加する配列
     * @param {Object} seenTagNames - 既出判定に使う辞書
     * @returns {void}
     */
    function collectTagNamesFromItem(pageItem, tagNames, seenTagNames) {
        if (!pageItem) return;

        if (pageItem.typename === "GroupItem") {
            for (var i = 0; i < pageItem.pageItems.length; i++) {
                collectTagNamesFromItem(pageItem.pageItems[i], tagNames, seenTagNames);
            }
            return;
        }
        if (pageItem.typename !== "TextFrame") return;

        var textContents = pageItem.contents;
        if (textContents == null) return;

        var tagPattern = /<([^<>\r\n]+)>/g;
        var tagMatch;
        while ((tagMatch = tagPattern.exec(String(textContents))) !== null) {
            var tagName = trimAndStripBom(tagMatch[1]);
            if (tagName === "") continue;
            /* Objectの既定プロパティと衝突しないよう接頭辞を付ける / prefix to avoid built-in keys */
            var seenKey = "tag:" + tagName;
            if (seenTagNames[seenKey]) continue;
            seenTagNames[seenKey] = true;
            tagNames.push(tagName);
        }
    }

    /**
     * 雛形（アートボード1）のテキストに含まれる変数名を集める
     * 選択とアクティブアートボードは、走査前の状態へ戻す
     * @param {Document} targetDocument - 走査するドキュメント
     * @returns {string[]} 出現順に並べた変数名
     */
    function collectTemplateTagNames(targetDocument) {
        var savedSelection = [];
        try {
            var currentSelection = targetDocument.selection;
            for (var i = 0; i < currentSelection.length; i++) savedSelection.push(currentSelection[i]);
        } catch (e) {
            /* 選択を読めなければ控えずに進む / Continue without saving the selection */
        }
        var savedArtboardIndex = targetDocument.artboards.getActiveArtboardIndex();
        var wasModified = targetDocument.modified; /* 走査で立つ変更フラグを退避 / remember the flag */

        var tagNames = [];
        var seenTagNames = {};
        var templateItems = collectTemplateItems(targetDocument);
        for (var j = 0; j < templateItems.length; j++) {
            collectTagNamesFromItem(templateItems[j], tagNames, seenTagNames);
        }

        try {
            targetDocument.artboards.setActiveArtboardIndex(savedArtboardIndex);
            targetDocument.selection = (savedSelection.length > 0) ? savedSelection : null;
        } catch (e) {
            /* 戻せなくても走査結果は使う / Keep the result even if restoring fails */
        }
        targetDocument.modified = wasModified; /* 走査で立った変更フラグを元に戻す / restore the flag */
        return tagNames;
    }

    /**
     * 指定ドキュメントを別名保存し、操作対象として複製後ドキュメントを返す
     * @param {Document} sourceDocument - 複製元のドキュメント
     * @param {File} duplicateFile - 保存先のファイル
     * @returns {Document} 別名保存後のドキュメント
     */
    function duplicateDocumentBySaveAs(sourceDocument, duplicateFile) {
        sourceDocument.saveAs(duplicateFile); /* このドキュメント自体が複製ファイルに切り替わる / Illustrator switches this document to the duplicated file */
        return sourceDocument;
    }

    /**
     * 複製（別名保存・ファイルコピー）の失敗を通知する
     * @param {Error} err - 捕捉した例外
     * @returns {void}
     */
    function alertDuplicateFailure(err) {
        alert(getLabel("alert.dupFailed").replace("#detail#", String(err)));
    }

    // =========================================
    // テキストの置換 / Text replacement
    // =========================================

    /**
     * テキストフレーム内のタグを、文字書式を保ったまま置換する
     * タグの1文字目にデータ値を流し込み、残りのタグ文字を削除することで書式を引き継ぐ
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @param {string} placeholderTag - 置換する `<ヘッダー名>` 形式のタグ
     * @param {string} replacementValue - 流し込む値
     * @returns {void}
     */
    function replaceTagKeepingStyle(textFrame, placeholderTag, replacementValue) {
        var guardCount = 0;
        var tagPosition = textFrame.contents.indexOf(placeholderTag);
        while (tagPosition !== -1 && guardCount++ < MAX_TAG_REPLACEMENTS) {
            if (replacementValue === "") {
                for (var i = 0; i < placeholderTag.length; i++) {
                    textFrame.characters[tagPosition].remove();
                }
            } else {
                textFrame.characters[tagPosition].contents = replacementValue; /* 1文字目の書式を引き継ぐ / inherit the style */
                for (var j = 1; j < placeholderTag.length; j++) {
                    textFrame.characters[tagPosition + replacementValue.length].remove();
                }
            }
            tagPosition = textFrame.contents.indexOf(placeholderTag);
        }
    }

    /**
     * オブジェクトを再帰的に走査し、テキスト内の `<タグ>` をデータ値へ置換する
     * @param {PageItem} pageItem - 走査対象のオブジェクト
     * @param {Array<{tag: string, source: object}>} tagMappings - 変数と列の対応
     * @param {string[]} rowValues - 1行分のデータ値
     * @returns {void}
     */
    function replaceTagsRecursive(pageItem, tagMappings, rowValues) {
        if (!pageItem) return;

        if (pageItem.typename === "GroupItem") {
            for (var i = 0; i < pageItem.pageItems.length; i++) {
                replaceTagsRecursive(pageItem.pageItems[i], tagMappings, rowValues);
            }
            return;
        }
        if (pageItem.typename !== "TextFrame") return;

        var originalContents = pageItem.contents;
        if (originalContents == null) return;

        var tagReplacements = collectTagReplacements(String(originalContents), tagMappings, rowValues);
        if (tagReplacements.length === 0) return; /* タグが無いフレームには触らない / leave untagged frames alone */

        try {
            for (var j = 0; j < tagReplacements.length; j++) {
                replaceTagKeepingStyle(pageItem, tagReplacements[j].tag, tagReplacements[j].value);
            }
        } catch (e) {
            /* 文字単位で置換できない場合は一括代入にフォールバック（書式は失われる）/ Fallback: whole-contents assignment */
            pageItem.contents = applyReplacementsToText(originalContents, tagReplacements);
        }
    }

    /**
     * テキストに含まれているタグと、その置換値を集める
     * @param {string} textContents - テキストフレームの内容
     * @param {Array<{tag: string, source: object}>} tagMappings - 変数と列の対応
     * @param {string[]} rowValues - 1行分のデータ値
     * @returns {Array<{tag: string, value: string}>} 置換の組（含まれていないタグは返さない）
     */
    function collectTagReplacements(textContents, tagMappings, rowValues) {
        var tagReplacements = [];
        for (var i = 0; i < tagMappings.length; i++) {
            if (textContents.indexOf(tagMappings[i].tag) === -1) continue;
            tagReplacements.push({ tag: tagMappings[i].tag, value: resolveSourceValue(tagMappings[i].source, rowValues) });
        }
        return tagReplacements;
    }

    /**
     * 集めた置換をすべて文字列に適用する（書式を保てないときのフォールバック用）
     * @param {string} textContents - 置換前のテキスト
     * @param {Array<{tag: string, value: string}>} tagReplacements - 置換の組
     * @returns {string} 置換後のテキスト
     */
    function applyReplacementsToText(textContents, tagReplacements) {
        var mergedContents = String(textContents);
        for (var i = 0; i < tagReplacements.length; i++) {
            /* 全出現を置換（ExtendScript安全）/ Replace every occurrence */
            mergedContents = mergedContents.split(tagReplacements[i].tag).join(tagReplacements[i].value);
        }
        return mergedContents;
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * ダイアログを表示し、データファイルの読み込み・プレビュー・流し込みを行う
     * @returns {void}
     */
    function main() {

        var dataRows = [];               /* 読み込んだデータ行 / Loaded data rows */
        var headerNames = [];            /* ヘッダー（列名）/ Header column names */
        var previewFile = null;          /* プレビュー用に開く複製ファイル / Duplicate file opened for preview */
        var artboardNameColumnIndex = 0; /* アートボード名に使う列の番号 / Column used for artboard names */
        var templateTagNames = [];       /* 雛形に含まれる変数名 / Tag names found in the template */
        var columnSources = [];          /* 選べるデータ列（実データ列と計算列）/ Selectable columns (raw & derived) */
        var tagSourceIndexes = [];       /* 変数ごとの対応列の番号（-1は対応なし）/ Source per tag (-1 = none) */
        var tagSourceDropdowns = [];     /* 変数ごとの対応列ドロップダウン / Column dropdown per tag */
        var tagSampleLabels = [];        /* 変数ごとの実データ表示 / Sample value label per tag */
        var taxCalcEnabled = false;      /* 消費税を自動計算するか / Whether to derive the tax columns */
        var taxCalcAvailable = false;    /* 税込金額の列を特定できたか / Whether a tax-included column exists */

        // =========================================
        // 初期チェックとデータファイル収集 / Initial checks & data file discovery
        // =========================================

        if (app.documents.length === 0) {
            alert(getLabel("alert.noDoc"));
            return;
        }

        var originalDocument = app.activeDocument;
        var documentFolderPath;
        try {
            documentFolderPath = originalDocument.path;
        } catch (e) {
            alert(getLabel("alert.needSave"));
            return;
        }

        var documentFolder = new Folder(documentFolderPath);
        var dataFiles = documentFolder.getFiles(DATA_FILE_PATTERN);
        if (dataFiles.length === 0) {
            alert(getLabel("alert.noDataFiles"));
            return;
        }

        /* カンバス範囲と雛形アートボードのサイズを取得 / Canvas bounds & template artboard size */
        var canvasBounds = getCanvasBounds();
        var templateArtboardRect = originalDocument.artboards[0].artboardRect;
        var originalFileName = decodeURI(originalDocument.fullName.name);
        var extensionDotIndex = originalFileName.lastIndexOf(".");
        var originalBaseName = (extensionDotIndex >= 0) ? originalFileName.substring(0, extensionDotIndex) : originalFileName;

        var templateArtboardWidth = templateArtboardRect[2] - templateArtboardRect[0];
        var templateArtboardHeight = templateArtboardRect[1] - templateArtboardRect[3];

        /* 雛形に含まれる <変数名> を集める / Collect the <tag> names in the template */
        templateTagNames = collectTemplateTagNames(originalDocument);

        // =========================================
        // ダイアログUIの構築 / Build the dialog UI
        // =========================================

        var mainDialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(mainDialog);

        /* 対応づけの方法：自動認識か手動照合か / Mapping mode: automatic or manual */
        var mappingModeGroup = mainDialog.add("group");
        mappingModeGroup.orientation = "row";
        mappingModeGroup.alignment = ["center", "top"];
        mappingModeGroup.alignChildren = ["left", "center"];
        var autoMatchRadio = mappingModeGroup.add("radiobutton", undefined, getLabel("radio.autoMatch"));
        autoMatchRadio.helpTip = getLabel("tooltip.mappingMode");
        var manualMappingRadio = mappingModeGroup.add("radiobutton", undefined, getLabel("radio.manualMapping"));
        manualMappingRadio.helpTip = getLabel("tooltip.mappingMode");
        autoMatchRadio.value = true;

        /* データファイルパネル：ファイル選択とデータ一覧 / Data-file panel: file selector & data list */
        var dataFilePanel = mainDialog.add("panel", undefined, getLabel("panel.dataFile"));
        setupPanel(dataFilePanel);

        var fileSelectGroup = dataFilePanel.add("group");
        fileSelectGroup.add("statictext", undefined, labelText("fieldLabel.file"));
        var dataFileDropdown = fileSelectGroup.add("dropdownlist", undefined, []);
        dataFileDropdown.size = FILE_DROPDOWN_SIZE;
        dataFileDropdown.helpTip = getLabel("tooltip.file");
        for (var i = 0; i < dataFiles.length; i++) dataFileDropdown.add("item", decodeURI(dataFiles[i].name));

        var dataListGroup = dataFilePanel.add("group");
        dataListGroup.alignment = ["fill", "fill"];
        var dataListBox = null;

        /*
           変数と列の対応パネルの置き場所。
           自動認識のときはパネルごと外すので、枠だけを先に作って場所を押さえておく。
           Keep an empty host here: the panel itself is removed in automatic mode so it takes no height.
        */
        var tagMappingHost = mainDialog.add("group");
        tagMappingHost.orientation = "column";
        tagMappingHost.alignment = ["fill", "top"];
        tagMappingHost.alignChildren = ["fill", "top"];
        tagMappingHost.margins = 0;
        tagMappingHost.spacing = 0;

        var tagMappingPanel = null;
        var tagMappingGroup = null;
        var taxCalcCheckbox = null;

        var artboardSettingsPanel = mainDialog.add("panel", undefined, getLabel("panel.settings"));
        setupPanel(artboardSettingsPanel);
        artboardSettingsPanel.alignChildren = ["left", "top"];

        var artboardNameColumnGroup = artboardSettingsPanel.add("group");
        addFieldLabel(artboardNameColumnGroup, "fieldLabel.artboardNameColumn");
        var artboardNameColumnDropdown = artboardNameColumnGroup.add("dropdownlist", undefined, []);
        artboardNameColumnDropdown.size = COLUMN_DROPDOWN_SIZE;
        artboardNameColumnDropdown.helpTip = getLabel("tooltip.artboardNameColumn");
        var artboardNameSampleLabel = addSampleValueLabel(artboardNameColumnGroup, "", "tooltip.artboardNameSample");

        /* グリッド配置設定（アートボード間隔）/ Grid layout settings (artboard gap) */
        var defaultArtboardGap = Math.round(templateArtboardWidth / ARTBOARD_GAP_DIVISOR / ARTBOARD_GAP_STEP) * ARTBOARD_GAP_STEP;

        var artboardGapGroup = artboardSettingsPanel.add("group");
        addFieldLabel(artboardGapGroup, "fieldLabel.gap");
        /* 間隔は確定時に10pt単位へ丸めるので、∧∨・↑↓キーも10ptずつ増減する（0未満にはしない）
           The gap is rounded to 10 pt on commit, so the stepper and arrow keys move by 10 pt (never below 0) */
        var artboardGapStepperGroup = addStepperFieldGroup(artboardGapGroup);
        var artboardGapInput;
        var artboardGapStepper = addStepper(artboardGapStepperGroup, function () { return artboardGapInput; }, {
            step: ARTBOARD_GAP_STEP, min: 0, integer: true,
            onStep: function (numberInput) { numberInput.onChange(); }
        });
        artboardGapInput = artboardGapStepperGroup.add("edittext", undefined, String(defaultArtboardGap));
        artboardGapInput.size = ARTBOARD_GAP_INPUT_SIZE;
        artboardGapInput.helpTip = getLabel("tooltip.gap");
        bindSteppedArrowKeys(artboardGapInput, artboardGapStepper);
        artboardGapGroup.add("statictext", undefined, "pt");

        var artboardColumnCountGroup = artboardSettingsPanel.add("group");
        addFieldLabel(artboardColumnCountGroup, "fieldLabel.columnCount");
        /* 列数は1以上の整数。増減後は確定時と同じく収まる範囲へ丸める / integer, 1 or more; clamped like a commit */
        var artboardColumnStepperGroup = addStepperFieldGroup(artboardColumnCountGroup);
        var artboardColumnCountInput;
        var artboardColumnStepper = addStepper(artboardColumnStepperGroup, function () { return artboardColumnCountInput; }, {
            min: 1, integer: true,
            onStep: function (numberInput) { numberInput.onChange(); }
        });
        artboardColumnCountInput = artboardColumnStepperGroup.add("edittext", undefined, "");
        artboardColumnCountInput.size = ARTBOARD_COLUMN_INPUT_SIZE;
        artboardColumnCountInput.helpTip = getLabel("tooltip.columnCount");
        bindSteppedArrowKeys(artboardColumnCountInput, artboardColumnStepper);

        // =========================================
        // グリッド配置の計算 / Grid layout calculations
        // =========================================

        /**
         * 横方向に並べられるアートボードの最大数をカンバス幅から算出する
         * @param {number} artboardGap - アートボード間隔（pt）
         * @returns {number} 収まる列数（収まらなければ0）
         */
        function calcMaxArtboardColumns(artboardGap) {
            var availableWidth = canvasBounds[2] - canvasBounds[0];
            var maxColumnCount = Math.floor((availableWidth - templateArtboardWidth) / (artboardGap + templateArtboardWidth)) + 1;
            return (maxColumnCount < 0) ? 0 : maxColumnCount;
        }

        /**
         * 縦方向に並べられるアートボードの最大数をカンバス高さから算出する
         * @param {number} artboardGap - アートボード間隔（pt）
         * @returns {number} 収まる行数（収まらなければ0）
         */
        function calcMaxArtboardRows(artboardGap) {
            var availableHeight = canvasBounds[1] - canvasBounds[3];
            var maxRowCount = Math.floor((availableHeight - templateArtboardHeight) / (artboardGap + templateArtboardHeight)) + 1;
            return (maxRowCount < 0) ? 0 : maxRowCount;
        }

        /**
         * アートボード間隔の入力値を取得する（負値は0に補正し、10の倍数へ四捨五入）
         * @returns {number} 丸めた間隔（pt）
         */
        function getArtboardGap() {
            var gapValue = parseFloat(artboardGapInput.text);
            if (isNaN(gapValue) || gapValue < 0) gapValue = 0;
            return Math.round(gapValue / ARTBOARD_GAP_STEP) * ARTBOARD_GAP_STEP;
        }

        /**
         * 列数の入力値を取得する（空欄や不正な値は0＝自動、収まらない値は最大数に丸める）
         * @returns {number} 列数（自動なら0）
         */
        function getArtboardColumnCount() {
            var columnCount = parseInt(artboardColumnCountInput.text, 10);
            if (isNaN(columnCount) || columnCount < 1) return 0;
            var maxFitColumns = calcMaxArtboardColumns(getArtboardGap());
            return (columnCount > maxFitColumns) ? maxFitColumns : columnCount;
        }

        /**
         * アートボードのグリッドを算出する
         * グリッド全体の幅と高さがなるべく等しく（正方形に近く）なる列数を選ぶ
         * @returns {{columnCount: number, rowCount: number, artboardGap: number, fits: boolean}} 配置情報
         */
        function computeArtboardLayout() {
            var artboardGap = getArtboardGap();
            var maxFitColumns = calcMaxArtboardColumns(artboardGap); /* 横に収まる最大列数 / max columns that fit */
            var maxFitRows = calcMaxArtboardRows(artboardGap);       /* 縦に収まる最大行数 / max rows that fit */
            var dataCount = dataRows ? dataRows.length : 0;
            var artboardLayout = { columnCount: maxFitColumns, rowCount: 0, artboardGap: artboardGap, fits: false };
            if (dataCount < 1) return artboardLayout;                     /* 未読込：表示用に最大列数を返す / Not loaded: return the max columns for display */
            if (dataCount > MAX_ARTBOARD_COUNT) return artboardLayout;    /* アートボード数の上限を超過 / Over the artboard limit */

            /* 列数の指定があれば、正方形に近づける探索はせずそのまま使う / an explicit column count wins */
            var requestedColumnCount = getArtboardColumnCount();
            if (requestedColumnCount >= 1) {
                var requestedRowCount = Math.ceil(dataCount / requestedColumnCount);
                if (requestedRowCount <= maxFitRows) {
                    artboardLayout.columnCount = requestedColumnCount;
                    artboardLayout.rowCount = requestedRowCount;
                    artboardLayout.fits = true;
                }
                return artboardLayout;
            }

            var bestColumnCount = 0, smallestDiff = -1;
            for (var columnCount = 1; columnCount <= maxFitColumns; columnCount++) {
                var rowCount = Math.ceil(dataCount / columnCount);
                if (rowCount > maxFitRows) continue;                                       /* 縦に収まらない / Does not fit vertically */
                var occupiedColumns = (columnCount < dataCount) ? columnCount : dataCount; /* 実際に使う列数 / Columns actually used */
                var gridSize = calcGridSize(occupiedColumns, rowCount, templateArtboardWidth, templateArtboardHeight, artboardGap);
                var widthHeightDiff = Math.abs(gridSize.width - gridSize.height);
                if (smallestDiff < 0 || widthHeightDiff < smallestDiff) {
                    smallestDiff = widthHeightDiff;
                    bestColumnCount = columnCount;
                }
            }
            if (bestColumnCount < 1) return artboardLayout; /* どの列数でも収まらない（fits:false）/ No column count fits */

            artboardLayout.columnCount = bestColumnCount;
            artboardLayout.rowCount = Math.ceil(dataCount / bestColumnCount);
            artboardLayout.fits = true;
            return artboardLayout;
        }

        /**
         * 入力確定時に間隔を10の倍数へ四捨五入し、入力欄へ反映する
         * @returns {void}
         */
        function roundArtboardGapInput() {
            artboardGapInput.text = String(getArtboardGap());
        }

        /**
         * アートボード設定パネルの見出しに、作られるアートボード数を出す
         * @returns {void}
         */
        function refreshArtboardSettingsPanelTitle() {
            artboardSettingsPanel.text = (dataRows.length > 0)
                ? getLabel("panel.settingsCount").replace("#count#", String(dataRows.length))
                : getLabel("panel.settings");
        }

        /**
         * データを読み込み直したとき、列数の入力欄を自動計算の値に戻す
         * @returns {void}
         */
        function resetArtboardColumnCountInput() {
            artboardColumnCountInput.text = "";
            if (dataRows.length === 0) return;
            var autoLayout = computeArtboardLayout();
            if (autoLayout.fits) artboardColumnCountInput.text = String(autoLayout.columnCount);
        }

        /**
         * 入力確定時に、列数を収まる範囲へ丸めて入力欄へ反映する（空欄なら自動計算の値に戻す）
         * @returns {void}
         */
        function normalizeArtboardColumnCountInput() {
            var columnCount = getArtboardColumnCount();
            if (columnCount >= 1) {
                artboardColumnCountInput.text = String(columnCount);
                return;
            }
            resetArtboardColumnCountInput();
        }

        artboardGapInput.onChange = function () {
            roundArtboardGapInput();
            normalizeArtboardColumnCountInput();
            refreshPreviewIfActive();
        };

        artboardColumnCountInput.onChange = function () {
            normalizeArtboardColumnCountInput();
            refreshPreviewIfActive();
        };

        /* ファイル名パネル：複製して保存する名前を決める / File-name panel: name of the duplicated file */
        var fileNamePanel = mainDialog.add("panel", undefined, getLabel("panel.fileName"));
        setupPanel(fileNamePanel);

        var fileBaseNameGroup = fileNamePanel.add("group");
        fileBaseNameGroup.alignment = ["fill", "top"];
        fileBaseNameGroup.alignChildren = ["left", "center"];
        addFieldLabel(fileBaseNameGroup, "fieldLabel.fileBaseName");
        var fileBaseNameInput = fileBaseNameGroup.add("edittext", undefined, originalBaseName);
        /* 幅は指定せず、パネル幅に合わせて伸ばす / stretch instead of widening the dialog */
        fileBaseNameInput.alignment = ["fill", "center"];
        fileBaseNameInput.helpTip = getLabel("tooltip.fileBaseName");

        var fileSuffixGroup = fileNamePanel.add("group");
        fileSuffixGroup.alignment = ["left", "top"];
        fileSuffixGroup.alignChildren = ["left", "center"];
        addFieldLabel(fileSuffixGroup, "fieldLabel.fileSuffix");
        var fileSuffixInput = fileSuffixGroup.add("edittext", undefined, DEFAULT_FILE_SUFFIX);
        fileSuffixInput.size = FILE_SUFFIX_INPUT_SIZE;
        fileSuffixInput.helpTip = getLabel("tooltip.fileSuffix");
        var fileDateCheckbox = fileSuffixGroup.add("checkbox", undefined, getLabel("checkbox.fileDate"));
        fileDateCheckbox.helpTip = getLabel("tooltip.fileDate");
        fileDateCheckbox.value = true;
        var fileTimeCheckbox = fileSuffixGroup.add("checkbox", undefined, getLabel("checkbox.fileTime"));
        fileTimeCheckbox.helpTip = getLabel("tooltip.fileTime");
        fileTimeCheckbox.value = true;

        var fileSeparatorGroup = fileNamePanel.add("group");
        fileSeparatorGroup.alignment = ["left", "top"];
        fileSeparatorGroup.alignChildren = ["left", "center"];
        addFieldLabel(fileSeparatorGroup, "fieldLabel.fileSeparator");
        var hyphenSeparatorRadio = fileSeparatorGroup.add("radiobutton", undefined, getLabel("radio.hyphen"));
        hyphenSeparatorRadio.helpTip = getLabel("tooltip.fileSeparator");
        var underscoreSeparatorRadio = fileSeparatorGroup.add("radiobutton", undefined, getLabel("radio.underscore"));
        underscoreSeparatorRadio.helpTip = getLabel("tooltip.fileSeparator");
        underscoreSeparatorRadio.value = true;

        var fileNameResultGroup = fileNamePanel.add("group");
        fileNameResultGroup.alignment = ["fill", "top"];
        fileNameResultGroup.alignChildren = ["left", "center"];
        addFieldLabel(fileNameResultGroup, "fieldLabel.fileNameResult");
        var fileNameResultLabel = fileNameResultGroup.add("statictext", undefined, "");
        fileNameResultLabel.alignment = ["fill", "center"];
        fileNameResultLabel.helpTip = getLabel("tooltip.fileNameResult");
        applySampleValueColor(fileNameResultLabel);

        /**
         * 保存されるファイル名の表示を更新する
         * @returns {void}
         */
        function refreshFileNameResult() {
            fileNameResultLabel.text = decodeURI(buildDuplicateFilePath(originalDocument.fullName, fileSuffixInput.text, fileDateCheckbox.value, fileTimeCheckbox.value).name);
        }

        fileBaseNameInput.onChanging = refreshFileNameResult;
        fileSuffixInput.onChanging = refreshFileNameResult;
        hyphenSeparatorRadio.onClick = refreshFileNameResult;
        underscoreSeparatorRadio.onClick = refreshFileNameResult;
        fileDateCheckbox.onClick = refreshFileNameResult;
        fileTimeCheckbox.onClick = refreshFileNameResult;
        refreshFileNameResult();

        /* ボタンエリア：左＝プレビュー / 中央＝スペーサー / 右＝キャンセル・実行 / Button row: preview, spacer, cancel and run */
        var buttonRow = addButtonRow(mainDialog);
        var previewCheckbox = buttonRow.leftGroup.add("checkbox", undefined, getLabel("checkbox.preview"));
        previewCheckbox.helpTip = getLabel("tooltip.preview");

        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        btnCancel.helpTip = getLabel("tooltip.cancel");
        var btnRun = buttonRow.rightGroup.add("button", undefined, getLabel("button.run"), { name: "ok" });
        btnRun.helpTip = getLabel("tooltip.run");

        // =========================================
        // ドキュメントの複製（別名保存）/ Document duplication (Save As)
        // =========================================

        /**
         * 保存するファイル名の本体（拡張子なし）を組み立てる
         * ベース名が空のときは元のファイル名を使う
         * @param {string} nameSuffix - ベース名の後ろに挟む文字列（空なら挟まない）
         * @param {boolean} useDate - 末尾に日付を付けるか
         * @param {boolean} useTime - 末尾に時刻を付けるか
         * @returns {string} 拡張子を除いたファイル名
         */
        function buildOutputBaseName(nameSuffix, useDate, useTime) {
            var partSeparator = hyphenSeparatorRadio.value ? "-" : "_";
            var baseName = sanitizeFileNamePart(fileBaseNameInput.text);
            if (baseName === "") baseName = originalBaseName;

            var nameParts = [baseName];
            var sanitizedSuffix = sanitizeFileNamePart(nameSuffix);
            if (sanitizedSuffix !== "") nameParts.push(sanitizedSuffix);
            if (useDate) nameParts.push(buildDateStamp());
            if (useTime) nameParts.push(buildTimeStamp());
            return nameParts.join(partSeparator);
        }

        /**
         * 複製ファイルのパスを生成する（元ファイルと同じフォルダー・同じ拡張子）
         * @param {File} originalFile - 元ファイル
         * @param {string} nameSuffix - ベース名の後ろに挟む文字列
         * @param {boolean} useDate - 末尾に日付を付けるか
         * @param {boolean} useTime - 末尾に時刻を付けるか
         * @returns {File} 複製先のファイル
         */
        function buildDuplicateFilePath(originalFile, nameSuffix, useDate, useTime) {
            var sourceFileName = decodeURI(originalFile.name);
            var dotIndex = sourceFileName.lastIndexOf(".");
            var fileExtension = (dotIndex >= 0) ? sourceFileName.substring(dotIndex) : ".ai";
            /* 名前側だけURIエンコードする（fsNameは生のパス）/ encode only the name part; fsName is a raw path */
            return new File(originalFile.parent.fsName + "/" + File.encode(buildOutputBaseName(nameSuffix, useDate, useTime) + fileExtension));
        }

        /**
         * 保存先が元ファイルや既存ファイルを壊さないか確かめる
         * 元ファイルと同じ名前になる場合は中止し、別の既存ファイルなら上書きの可否を尋ねる
         * @param {File} outputFile - 保存先のファイル
         * @returns {boolean} 保存してよければtrue
         */
        function confirmOutputFile(outputFile) {
            if (outputFile.fsName === originalDocument.fullName.fsName) {
                alert(getLabel("alert.sameAsOriginal"));
                return false;
            }
            if (!outputFile.exists) return true;
            return confirm(getLabel("alert.overwrite").replace("#filename#", decodeURI(outputFile.name)), true);
        }

        // =========================================
        // CSV / TSV の解析と読み込み / CSV / TSV parsing & loading
        // =========================================

        /**
         * アートボード名の参照列ドロップダウンを作り直す
         * @returns {void}
         */
        function rebuildColumnDropdown() {
            /* removeAll() は項目の表示が壊れることがあるため末尾から個別に削除する / removeAll() can corrupt item display */
            while (artboardNameColumnDropdown.items.length > 0) {
                artboardNameColumnDropdown.remove(artboardNameColumnDropdown.items[artboardNameColumnDropdown.items.length - 1]);
            }
            for (var i = 0; i < headerNames.length; i++) {
                artboardNameColumnDropdown.add("item", headerNames[i]);
            }
            artboardNameColumnIndex = findPreferredArtboardNameColumnIndex();
            if (headerNames.length > 0) artboardNameColumnDropdown.selection = artboardNameColumnIndex;
            refreshArtboardNameSample();
        }

        /**
         * アートボード名に使う列の初期値を決める
         * 「名前」「御中」などを含む列名を優先し、無ければ先頭の列を使う
         * @returns {number} 列の番号
         */
        function findPreferredArtboardNameColumnIndex() {
            for (var i = 0; i < ARTBOARD_NAME_KEYWORDS.length; i++) {
                for (var j = 0; j < headerNames.length; j++) {
                    if (String(headerNames[j]).indexOf(ARTBOARD_NAME_KEYWORDS[i]) !== -1) return j;
                }
            }
            return 0;
        }

        /**
         * アートボード名に使う列の実データ表示を、実際に付く名前で更新する
         * @returns {void}
         */
        function refreshArtboardNameSample() {
            artboardNameSampleLabel.text = (dataRows.length > 0 && headerNames.length > 0)
                ? truncateForDisplay(resolveArtboardName(0, artboardNameColumnIndex)) : "";
        }

        /**
         * データ一覧リストを作り直す
         * @returns {void}
         */
        function rebuildDataListBox() {
            if (dataListBox !== null) { dataListGroup.remove(dataListBox); dataListBox = null; }
            if (headerNames.length === 0) return;

            /* ScriptUIに渡す配列は複製する（headerNamesを共有するとUI側から書き換わりうる）/ Pass copies to ScriptUI */
            var columnTitles = [];
            for (var titleIndex = 0; titleIndex < headerNames.length; titleIndex++) {
                columnTitles.push(headerNames[titleIndex]);
            }
            dataListBox = dataListGroup.add("listbox", [DATA_LIST_BOUNDS[0], DATA_LIST_BOUNDS[1], DATA_LIST_BOUNDS[2], DATA_LIST_BOUNDS[3]], [], {
                numberOfColumns: columnTitles.length, showHeaders: true, columnTitles: columnTitles
            });
            dataListBox.helpTip = getLabel("tooltip.dataList");
            for (var i = 0; i < dataRows.length; i++) {
                var cellValues = dataRows[i];
                var dataListItem = dataListBox.add("item", cellText(cellValues, 0));
                for (var j = 1; j < cellValues.length && j < headerNames.length; j++) {
                    dataListItem.subItems[j - 1].text = cellText(cellValues, j);
                }
            }
        }

        /**
         * 読み込み済みのヘッダー・データと、それを表示しているUIを空にする
         * @returns {void}
         */
        function clearLoadedData() {
            headerNames = [];
            dataRows = [];
            refreshLoadedDataViews();
        }

        /**
         * 読み込んだヘッダー・データに合わせて、列の一覧・データ一覧・対応行・アートボード設定を作り直す
         * @returns {void}
         */
        function refreshLoadedDataViews() {
            rebuildColumnDropdown();
            rebuildDataListBox();
            rebuildColumnSources();
            applyAutoTagMapping();
            rebuildTagMappingRows();
            resetArtboardColumnCountInput();
            refreshArtboardSettingsPanelTitle();
            mainDialog.layout.layout(true);
        }

        /**
         * 選択ファイルを読み込み、ヘッダー・データ・データ一覧を再構築する
         * @param {File} dataFile - 読み込むデータファイル
         * @returns {void}
         */
        function loadDataFile(dataFile) {
            var fileContent = readDataFileText(dataFile);
            if (fileContent === null) {
                clearLoadedData();
                alert(getLabel("alert.fileOpenFailed"));
                return;
            }

            var fileLines = fileContent.split(/[\r\n]+/);
            var delimiter = dataFile.name.toLowerCase().match(/\.csv$/) ? "," : "\t";
            var columnNames = parseColumnNames(fileLines[0], delimiter);
            if (!hasAnyColumnName(columnNames)) {
                clearLoadedData();
                alert(getLabel("alert.emptyFile"));
                return;
            }

            headerNames = columnNames;
            dataRows = parseDataRows(fileLines, delimiter);
            refreshLoadedDataViews();
        }

        dataFileDropdown.onChange = function () {
            if (dataFileDropdown.selection) loadDataFile(dataFiles[dataFileDropdown.selection.index]);
        };
        dataFileDropdown.selection = 0;

        // =========================================
        // 変数と列の対応 / Tag-to-column mapping
        // =========================================

        /**
         * 列に金額が入っているかを、最初に見つかった空でない値で判定する
         * @param {number} columnIndex - 列の番号
         * @returns {boolean} 金額として読めればtrue
         */
        function isAmountColumn(columnIndex) {
            for (var i = 0; i < dataRows.length; i++) {
                var cellValue = cellText(dataRows[i], columnIndex);
                if (cellValue === "") continue;
                return parseAmount(cellValue) !== null;
            }
            return false;
        }

        /**
         * 税込金額が入っている列を1つだけ特定する
         * 列名が金額らしいものを優先し、それが無ければ金額の列が1つだけのときにその列を使う。
         * 候補が複数あるとどれが税込か決められないため、そのときは特定しない。
         * @returns {number} 税込金額の列の番号（特定できなければ-1）
         */
        function findTaxIncludedColumnIndex() {
            var amountColumns = [];
            for (var i = 0; i < headerNames.length; i++) {
                if (isAmountColumn(i)) amountColumns.push(i);
            }
            if (amountColumns.length === 0) return -1;

            var namedColumns = [];
            for (var j = 0; j < amountColumns.length; j++) {
                if (TAX_INCLUDED_COLUMN_PATTERN.test(headerNames[amountColumns[j]])) namedColumns.push(amountColumns[j]);
            }
            if (namedColumns.length > 0) return (namedColumns.length === 1) ? namedColumns[0] : -1;
            return (amountColumns.length === 1) ? amountColumns[0] : -1;
        }

        /**
         * ドロップダウンに並べる列を作り直す
         * 税込金額の列を特定できて、かつ「消費税を自動計算」がオンのときだけ「本体」「税」も足す
         * @returns {void}
         */
        function rebuildColumnSources() {
            var taxIncludedColumnIndex = findTaxIncludedColumnIndex();
            taxCalcAvailable = (taxIncludedColumnIndex >= 0);
            if (taxCalcCheckbox) taxCalcCheckbox.enabled = taxCalcAvailable;
            columnSources = [];
            for (var i = 0; i < headerNames.length; i++) {
                columnSources.push({ label: headerNames[i], columnIndex: i, valueKind: "raw" });
                if (i !== taxIncludedColumnIndex || !taxCalcEnabled) continue;
                columnSources.push({ label: headerNames[i] + getLabel("dropdown.netSuffix"), columnIndex: i, valueKind: "net" });
                columnSources.push({ label: headerNames[i] + getLabel("dropdown.taxSuffix"), columnIndex: i, valueKind: "tax" });
            }
        }

        /**
         * 変数名に対応する列を探す（完全一致を優先し、無ければ正規化して照合）
         * 計算列は自動では選ばない
         * @param {string} tagName - カンバス上の変数名
         * @returns {number} 列の番号（見つからなければ-1）
         */
        function findMatchingSourceIndex(tagName) {
            for (var i = 0; i < columnSources.length; i++) {
                if (columnSources[i].valueKind === "raw" && columnSources[i].label === tagName) return i;
            }
            var normalizedTagName = normalizeNameForMatch(tagName);
            if (normalizedTagName === "") return -1;
            for (var j = 0; j < columnSources.length; j++) {
                if (columnSources[j].valueKind !== "raw") continue;
                if (normalizeNameForMatch(columnSources[j].label) === normalizedTagName) return j;
            }
            return -1;
        }

        /**
         * 読み込んだ列名をもとに、各変数の対応列を自動で選び直す
         * @returns {void}
         */
        function applyAutoTagMapping() {
            tagSourceIndexes = [];
            for (var i = 0; i < templateTagNames.length; i++) {
                tagSourceIndexes.push(findMatchingSourceIndex(templateTagNames[i]));
            }
        }

        /**
         * 列の番号が、いま選べる列の範囲に入っているか調べる
         * @param {number} sourceIndex - 列の番号（-1は対応なし）
         * @returns {boolean} 範囲内ならtrue
         */
        function isValidSourceIndex(sourceIndex) {
            return sourceIndex != null && sourceIndex >= 0 && sourceIndex < columnSources.length;
        }

        /**
         * 列の番号を、対応列ドロップダウンの項目番号に直す（先頭が「対応なし」なので1つ大きい）
         * @param {number} sourceIndex - 列の番号（-1は対応なし）
         * @returns {number} 項目番号（対応なしは0）
         */
        function sourceIndexToItemIndex(sourceIndex) {
            return isValidSourceIndex(sourceIndex) ? (sourceIndex + 1) : 0;
        }

        /**
         * 選んだ列の実データ（データの1件目）を、表示用に切り詰めて返す
         * @param {number} sourceIndex - 列の番号（-1は対応なし）
         * @returns {string} 表示用の文字列（値が無ければ空文字）
         */
        function sampleValueText(sourceIndex) {
            if (!isValidSourceIndex(sourceIndex)) return "";
            if (dataRows.length === 0) return "";
            return truncateForDisplay(resolveSourceValue(columnSources[sourceIndex], dataRows[0]));
        }

        /**
         * その列が、ほかの変数ですでに使われているかを調べる
         * @param {number} sourceIndex - 調べる列の番号
         * @param {number} tagIndex - 判定の対象外にする変数の番号（自分自身）
         * @returns {boolean} ほかの変数で使われていればtrue
         */
        function isSourceUsedByOtherTag(sourceIndex, tagIndex) {
            for (var i = 0; i < tagSourceIndexes.length; i++) {
                if (i === tagIndex) continue;
                if (tagSourceIndexes[i] === sourceIndex) return true;
            }
            return false;
        }

        /**
         * ほかの変数で使っている列を、ポップアップ内で淡くして選べなくする
         * @returns {void}
         */
        function refreshUsedColumnItems() {
            for (var i = 0; i < tagSourceDropdowns.length; i++) {
                var dropdownItems = tagSourceDropdowns[i].items;
                for (var j = 0; j < columnSources.length && (j + 1) < dropdownItems.length; j++) {
                    /* 先頭の「対応なし」は常に選べる / the "none" item stays selectable */
                    dropdownItems[j + 1].enabled = !isSourceUsedByOtherTag(j, i);
                }
            }
        }

        /**
         * 「変数とデータ列の対応」パネルを組み立てる（すでにあれば何もしない）
         * @returns {void}
         */
        function buildTagMappingPanel() {
            if (tagMappingPanel) return;

            tagMappingPanel = tagMappingHost.add("panel", undefined, getLabel("panel.tagMapping"));
            setupPanel(tagMappingPanel, TAG_MAPPING_ROW_SPACING);

            tagMappingGroup = tagMappingPanel.add("group");
            tagMappingGroup.orientation = "column";
            tagMappingGroup.alignment = ["fill", "top"];
            tagMappingGroup.alignChildren = ["left", "top"];
            tagMappingGroup.spacing = TAG_MAPPING_ROW_SPACING;

            taxCalcCheckbox = tagMappingPanel.add("checkbox", undefined, getLabel("checkbox.taxCalc"));
            taxCalcCheckbox.alignment = ["left", "top"];
            taxCalcCheckbox.helpTip = getLabel("tooltip.taxCalc");
            taxCalcCheckbox.value = taxCalcEnabled;
            taxCalcCheckbox.enabled = taxCalcAvailable;
            taxCalcCheckbox.onClick = applyTaxCalculationToggle;

            tagMappingHost.visible = true;
        }

        /**
         * 「変数とデータ列の対応」パネルを丸ごと外し、置き場所も隠して高さを0にする
         * @returns {void}
         */
        function removeTagMappingPanel() {
            if (!tagMappingPanel) return;
            tagMappingHost.remove(tagMappingPanel);
            tagMappingPanel = null;
            tagMappingGroup = null;
            taxCalcCheckbox = null;
            tagSourceDropdowns = [];
            tagSampleLabels = [];
            tagMappingHost.visible = false;
        }

        /**
         * 変数ごとの対応行（変数名＋データ列ドロップダウン＋実データ）を作り直す
         * パネルが外れている（自動認識）ときは何もしない
         * @returns {void}
         */
        function rebuildTagMappingRows() {
            tagSourceDropdowns = [];
            tagSampleLabels = [];
            if (!tagMappingGroup) return;
            while (tagMappingGroup.children.length > 0) {
                tagMappingGroup.remove(tagMappingGroup.children[0]);
            }
            if (templateTagNames.length === 0) {
                tagMappingGroup.add("statictext", undefined, getLabel("message.noTags"));
                return;
            }

            for (var i = 0; i < templateTagNames.length; i++) {
                var tagRowGroup = tagMappingGroup.add("group");
                tagRowGroup.orientation = "row";
                tagRowGroup.alignment = ["left", "top"];
                tagRowGroup.alignChildren = ["left", "center"];

                var tagNameLabel = tagRowGroup.add("statictext", undefined, "<" + templateTagNames[i] + ">", { justify: "right" });
                tagNameLabel.preferredSize.width = FIELD_LABEL_WIDTH[uiLang] || FIELD_LABEL_WIDTH.en;

                var tagSourceDropdown = tagRowGroup.add("dropdownlist", undefined, []);
                tagSourceDropdown.size = COLUMN_DROPDOWN_SIZE;
                tagSourceDropdown.helpTip = getLabel("tooltip.tagMapping");
                tagSourceDropdown.add("item", getLabel("dropdown.noColumn"));
                for (var j = 0; j < columnSources.length; j++) {
                    tagSourceDropdown.add("item", columnSources[j].label);
                }
                var sourceIndex = tagSourceIndexes[i];
                tagSourceDropdown.selection = sourceIndexToItemIndex(sourceIndex);
                tagSourceDropdowns.push(tagSourceDropdown);

                /* 選んだ列に実際に入っている値（データの1件目）を並べて出す / Show the first data row's value */
                tagSampleLabels.push(addSampleValueLabel(tagRowGroup, sampleValueText(sourceIndex), "tooltip.sampleValue"));

                /*
                   行番号はコントロール自身に持たせる（ループ変数を参照すると全行が最後の値を見てしまう）。
                   Store the row index on the control: a closure over the loop variable would share the last value.
                */
                tagSourceDropdown.tagIndex = i;
                tagSourceDropdown.onChange = function () {
                    if (!this.selection) return;
                    tagSourceIndexes[this.tagIndex] = this.selection.index - 1;
                    tagSampleLabels[this.tagIndex].text = sampleValueText(tagSourceIndexes[this.tagIndex]);
                    refreshUsedColumnItems();
                    dropPreviewForMappingChange();
                };
            }

            refreshUsedColumnItems();
        }

        /**
         * 作り直した一覧から、以前と同じ列を探す
         * 計算列が無くなったときは対応なしに戻す（税抜の変数へ税込の値が黙って入るのを避けるため）
         * @param {object} previousSource - 以前に対応づけていた列
         * @returns {number} 列の番号（見つからなければ-1）
         */
        function findSameSourceIndex(previousSource) {
            if (!previousSource) return -1;
            for (var i = 0; i < columnSources.length; i++) {
                if (columnSources[i].columnIndex === previousSource.columnIndex && columnSources[i].valueKind === previousSource.valueKind) return i;
            }
            return -1;
        }

        /**
         * 「消費税を自動計算」の切り替えを反映する
         * 計算列が増減して番号がずれるので、対応づけは列そのもので引き継ぐ
         * @returns {void}
         */
        function applyTaxCalculationToggle() {
            taxCalcEnabled = taxCalcCheckbox.value;

            var previousSources = [];
            for (var i = 0; i < tagSourceIndexes.length; i++) {
                var sourceIndex = tagSourceIndexes[i];
                previousSources.push(isValidSourceIndex(sourceIndex) ? columnSources[sourceIndex] : null);
            }

            rebuildColumnSources();
            tagSourceIndexes = [];
            for (var j = 0; j < previousSources.length; j++) {
                tagSourceIndexes.push(findSameSourceIndex(previousSources[j]));
            }

            rebuildTagMappingRows();
            mainDialog.layout.layout(true);
            dropPreviewForMappingChange();
        }

        /**
         * 自動認識か手動照合かを反映する
         * 自動認識では名前が一致する列に戻し、対応パネルは隠す
         * @returns {void}
         */
        function applyMappingMode() {
            if (autoMatchRadio.value) applyAutoTagMapping();
            if (manualMappingRadio.value) {
                buildTagMappingPanel();
                rebuildTagMappingRows();
            } else {
                removeTagMappingPanel();
            }
            mainDialog.layout.layout(true);
            dropPreviewForMappingChange();
        }

        autoMatchRadio.onClick = applyMappingMode;
        manualMappingRadio.onClick = applyMappingMode;
        /* フッターは、ウィンドウの大きさを決めるレイアウトより前に足す（後だと表示されない） / Add the footer before the layout that fixes the window size, or it will not show */
        addVersionFooter(mainDialog);
        applyMappingMode();

        /**
         * 対応づけ済みの変数から、置換に使う組を作る
         * @returns {Array<{tag: string, source: object}>} タグ文字列と対応列の組
         */
        function buildActiveTagMappings() {
            var tagMappings = [];
            for (var i = 0; i < templateTagNames.length; i++) {
                var sourceIndex = tagSourceIndexes[i];
                if (!isValidSourceIndex(sourceIndex)) continue;
                tagMappings.push({ tag: "<" + templateTagNames[i] + ">", source: columnSources[sourceIndex] });
            }
            return tagMappings;
        }

        // =========================================
        // 実行処理（流し込み）/ Run handler (data import)
        // =========================================

        /**
         * 流し込み用の配置情報を確定する（収まらなければ警告してnullを返す）
         * @returns {{columnCount: number, rowCount: number, artboardGap: number, nameColumnIndex: number}} 配置情報（収まらなければnull）
         */
        function resolveImportLayout() {
            var artboardLayout = computeArtboardLayout();
            if (!artboardLayout.fits) {
                var maxArtboardCapacity = Math.min(
                    calcMaxArtboardColumns(artboardLayout.artboardGap) * calcMaxArtboardRows(artboardLayout.artboardGap),
                    MAX_ARTBOARD_COUNT
                );
                alert(getLabel("alert.tooManyData").replace("#count#", String(dataRows.length)).replace("#max#", String(maxArtboardCapacity)));
                return null;
            }
            artboardLayout.nameColumnIndex = artboardNameColumnIndex;
            return artboardLayout;
        }

        /**
         * 雛形アートボードと中身を、グリッドの左上（カンバス中央寄せ）へ移動する
         * @param {Artboard} templateArtboard - 雛形のアートボード
         * @param {PageItem[]} templateItems - 雛形オブジェクト
         * @param {{columnCount: number, artboardGap: number}} importLayout - 配置情報
         * @returns {number[]} 移動後の雛形アートボード矩形（グリッド配置の基準）
         */
        function moveTemplateToGridOrigin(templateArtboard, templateItems, importLayout) {
            var placementRect = templateArtboard.artboardRect;
            var cellWidth = placementRect[2] - placementRect[0];
            var cellHeight = placementRect[1] - placementRect[3];
            var dataCount = dataRows.length;
            var occupiedColumns = (importLayout.columnCount < dataCount) ? importLayout.columnCount : dataCount;
            var gridRowCount = Math.ceil(dataCount / importLayout.columnCount);
            var gridSize = calcGridSize(occupiedColumns, gridRowCount, cellWidth, cellHeight, importLayout.artboardGap);

            var gridLeft = canvasBounds[0] + Math.round(((canvasBounds[2] - canvasBounds[0]) - gridSize.width) / 2);
            var gridTop = canvasBounds[1] - Math.round(((canvasBounds[1] - canvasBounds[3]) - gridSize.height) / 2);
            var dx = gridLeft - placementRect[0];
            var dy = gridTop - placementRect[1];

            templateArtboard.artboardRect = [gridLeft, gridTop, gridLeft + cellWidth, gridTop - cellHeight];
            for (var i = 0; i < templateItems.length; i++) {
                templateItems[i].translate(dx, dy);
            }
            return templateArtboard.artboardRect;
        }

        /**
         * データ行からアートボード名を決める（値が空なら連番の既定名）
         * @param {number} dataIndex - データ行の番号（0始まり）
         * @param {number} nameColumnIndex - アートボード名に使う列の番号
         * @returns {string} アートボード名
         */
        function resolveArtboardName(dataIndex, nameColumnIndex) {
            var rowValues = dataRows[dataIndex];
            /* "0" を空扱いしないよう、|| ではなく明示的に空文字を判定する / "0" must not be treated as empty */
            var nameValue = rowValues ? cellText(rowValues, nameColumnIndex) : "";
            return (nameValue !== "") ? nameValue : (ARTBOARD_NAME_PREFIX + (dataIndex + 1));
        }

        /**
         * 1データ行ぶんのアートボードと、流し込み済みオブジェクトを生成する
         * @param {Document} targetDocument - 流し込み先のドキュメント
         * @param {PageItem[]} templateItems - 雛形オブジェクト
         * @param {number[]} gridOriginRect - グリッド左上の基準矩形
         * @param {{columnCount: number, artboardGap: number, nameColumnIndex: number}} importLayout - 配置情報
         * @param {Array<{tag: string, source: object}>} tagMappings - 変数と列の対応
         * @param {number} dataIndex - データ行の番号（0始まり）
         * @returns {void}
         */
        function buildVariation(targetDocument, templateItems, gridOriginRect, importLayout, tagMappings, dataIndex) {
            var cellWidth = gridOriginRect[2] - gridOriginRect[0];
            var cellHeight = gridOriginRect[1] - gridOriginRect[3];
            var offsetX = (cellWidth + importLayout.artboardGap) * (dataIndex % importLayout.columnCount);
            var offsetY = -(cellHeight + importLayout.artboardGap) * Math.floor(dataIndex / importLayout.columnCount);

            var variationArtboard = targetDocument.artboards.add([
                gridOriginRect[0] + offsetX, gridOriginRect[1] + offsetY,
                gridOriginRect[2] + offsetX, gridOriginRect[3] + offsetY
            ]);
            variationArtboard.name = resolveArtboardName(dataIndex, importLayout.nameColumnIndex);

            /* 雛形オブジェクトを複製し、対応するアートボードへ移動して流し込み / Duplicate and merge */
            for (var i = 0; i < templateItems.length; i++) {
                var duplicatedItem = templateItems[i].duplicate();
                duplicatedItem.translate(offsetX, offsetY);
                replaceTagsRecursive(duplicatedItem, tagMappings, dataRows[dataIndex]);
            }
        }

        /**
         * 雛形を複製してデータを流し込む
         * @param {Document} targetDocument - 流し込み先のドキュメント
         * @param {{columnCount: number, rowCount: number, artboardGap: number, nameColumnIndex: number}} importLayout - 配置情報
         * @param {boolean} isPreview - プレビュー実行ならtrue（完了メッセージを出さない）
         * @returns {boolean} 流し込めたらtrue
         */
        function mergeDataIntoDocument(targetDocument, importLayout, isPreview) {
            targetDocument.activate();

            var templateArtboard = targetDocument.artboards[0];
            var tagMappings = buildActiveTagMappings();
            var templateItems = collectTemplateItems(targetDocument);
            if (templateItems.length === 0) {
                alert(getLabel("alert.noTemplate"));
                return false;
            }
            var gridOriginRect = moveTemplateToGridOrigin(templateArtboard, templateItems, importLayout);

            var progressWindow = new Window("palette", getLabel("progress.title"), undefined);
            var progressBar = progressWindow.add("progressbar", undefined, 0, dataRows.length);
            progressBar.preferredSize.width = PROGRESS_BAR_WIDTH;
            progressWindow.show();

            try {
                /* 重要：2件目(i=1)から先に処理する（雛形のタグを維持するため）/ Start at row 1 to keep the template tags */
                for (var i = 1; i < dataRows.length; i++) {
                    progressBar.value = i;
                    progressWindow.update();
                    buildVariation(targetDocument, templateItems, gridOriginRect, importLayout, tagMappings, i);
                }

                /* 最後に1件目を雛形自身へ書き込む / Finally, merge row 0 into the template itself */
                progressBar.value = dataRows.length;
                progressWindow.update();
                templateArtboard.name = resolveArtboardName(0, importLayout.nameColumnIndex);
                for (var j = 0; j < templateItems.length; j++) {
                    replaceTagsRecursive(templateItems[j], tagMappings, dataRows[0]);
                }

                targetDocument.selection = null;
            } finally {
                progressWindow.close(); /* 途中でエラーが出てもパレットを残さない / never leave the palette on screen */
            }

            app.redraw();
            if (!isPreview) {
                alert(getLabel("alert.done")
                    .replace("#count#", String(dataRows.length))
                    .replace("#filename#", String(targetDocument.name)));
            }
            return true;
        }

        /* 「実行」：ドキュメントを別名保存で複製し、流し込んでダイアログを閉じる / Run: duplicate via Save As, merge, then close */
        btnRun.onClick = function () {
            if (dataRows.length === 0) return;
            var importLayout = resolveImportLayout();
            if (!importLayout) return;

            var outputFile = buildDuplicateFilePath(originalDocument.fullName, fileSuffixInput.text, fileDateCheckbox.value, fileTimeCheckbox.value);
            if (!confirmOutputFile(outputFile)) return;

            /* プレビュー用ドキュメント・ファイルが残っていれば破棄してから実行 / Discard any leftover preview first */
            discardPreview();

            var importDocument;
            try {
                importDocument = duplicateDocumentBySaveAs(originalDocument, outputFile);
            } catch (e) {
                alertDuplicateFailure(e);
                return;
            }
            mainDialog.close();
            mergeDataIntoDocument(importDocument, importLayout, false);
        };

        /**
         * 既に開いているプレビュー用ドキュメントを探す
         * @returns {Document} 見つかったドキュメント（無ければnull）
         */
        function getOpenPreviewDocument() {
            if (!previewFile) return null;
            for (var i = 0; i < app.documents.length; i++) {
                try {
                    if (app.documents[i].fullName.fsName === previewFile.fsName) return app.documents[i];
                } catch (e) {
                    /* 未保存のドキュメントは fullName が例外になる / Unsaved documents throw on fullName */
                }
            }
            return null;
        }

        /**
         * 開いているプレビュー用ドキュメントを、保存せずに閉じる
         * @returns {void}
         */
        function closePreviewDocument() {
            var openedPreviewDocument = getOpenPreviewDocument();
            if (!openedPreviewDocument) return;
            /* 閉じられなくても続行 / Continue even if closing fails */
            try { openedPreviewDocument.close(SaveOptions.DONOTSAVECHANGES); } catch (e) { }
        }

        /**
         * プレビュー用ドキュメントを閉じ、プレビュー用ファイルを削除する
         * @returns {void}
         */
        function discardPreview() {
            closePreviewDocument();
            try {
                if (previewFile && previewFile.exists) previewFile.remove();
            } catch (e) {
                /* 削除できなくても続行 / Continue even if the file cannot be removed */
            }
            previewFile = null;
        }

        /**
         * プレビューを作り直す
         * 既存のプレビュードキュメントがあれば一旦閉じ、元ドキュメントから複製ファイルを作り直して開く。
         * 流し込み結果は保存しないため、毎回クリーンな雛形状態から始まる。
         * @returns {boolean} プレビューを表示できたらtrue
         */
        function rebuildPreview() {
            if (dataRows.length === 0) return false;
            var importLayout = resolveImportLayout();
            if (!importLayout) return false;

            closePreviewDocument(); /* 前回の流し込み結果は破棄 / discard the previous merge */

            /* 元ドキュメントからプレビュー用の複製ファイルを毎回作り直す / Rebuild the preview copy every time */
            var previewDocument;
            try {
                var originalFile = originalDocument.fullName;
                /* プレビュー用は必ず日時付きにして、保存名とぶつからないようにする / always timestamped so it never collides */
                if (!previewFile) previewFile = buildDuplicateFilePath(originalFile, "preview", true, true);
                if (previewFile.exists) previewFile.remove();
                if (!originalFile.copy(previewFile)) throw new Error("File copy failed");
                previewDocument = app.open(previewFile);
            } catch (e) {
                alertDuplicateFailure(e);
                previewFile = null;
                return false;
            }

            if (!mergeDataIntoDocument(previewDocument, importLayout, true)) {
                discardPreview(); /* 雛形が空などで流し込めなかった / nothing was merged */
                return false;
            }
            return true;
        }

        /**
         * ドロップダウンの表示を、控えてある番号から選び直す
         * ドキュメントの開閉でダイアログが再描画されると、表示だけが空欄になるため。
         * The dialog redraw that follows opening/closing a document blanks the shown item.
         * @returns {void}
         */
        function restoreDropdownSelections() {
            setDropdownSelectionSilently(artboardNameColumnDropdown, artboardNameColumnIndex);
            for (var i = 0; i < tagSourceDropdowns.length; i++) {
                setDropdownSelectionSilently(tagSourceDropdowns[i], sourceIndexToItemIndex(tagSourceIndexes[i]));
            }
        }

        /**
         * プレビュー表示中のときだけ、プレビューを作り直す
         * @returns {void}
         */
        function refreshPreviewIfActive() {
            if (previewCheckbox.value) rebuildPreview();
            restoreDropdownSelections();
        }

        /**
         * 対応列を変更したときは、プレビューを作り直さずに外す
         * 作り直すとドキュメントの開閉でダイアログが再描画され、選んだ項目が空欄のままになるため。
         * Rebuilding reopens a document, and the dialog repaint that follows blanks the item just picked.
         * @returns {void}
         */
        function dropPreviewForMappingChange() {
            if (!previewCheckbox.value) return;
            previewCheckbox.value = false;
            discardPreview();
            restoreDropdownSelections();
        }

        /* 「プレビュー」：オンで表示、オフでプレビュー用ドキュメントを閉じる / Preview checkbox */
        previewCheckbox.onClick = function () {
            if (!previewCheckbox.value) {
                discardPreview();
            } else if (!rebuildPreview()) {
                previewCheckbox.value = false;
            }
            restoreDropdownSelections();
        };

        /* 「キャンセル」：プレビュー用ファイルを削除して閉じる / Cancel: remove the preview file and close */
        btnCancel.onClick = function () {
            discardPreview();
            mainDialog.close();
        };

        /* ×ボタンやESCで閉じたときもプレビュー用ファイルを残さない / Clean up on any close path */
        mainDialog.onClose = function () {
            discardPreview();
            return true; /* falseを返すと閉じられなくなる / returning false would block the close */
        };

        /*
           アートボード名に使う列を変更したら、選択された列番号を控えてプレビューを更新。
           selection は再描画などで null に戻ることがあるため、値そのものを保持する。
           Keep the chosen index: selection can fall back to null and silently reset the column.
        */
        artboardNameColumnDropdown.onChange = function () {
            if (artboardNameColumnDropdown.selection) {
                artboardNameColumnIndex = artboardNameColumnDropdown.selection.index;
            }
            refreshArtboardNameSample();
            refreshPreviewIfActive();
        };

        alignRightOnlyButtonRow(buttonRow);
        prepareDialogWindow(mainDialog, SCRIPT_NAME);
        mainDialog.show();
    }

    main();

})();
