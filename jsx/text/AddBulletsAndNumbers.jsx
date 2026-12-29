#target illustrator
#targetengine "addBulletsAndNumbers"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.AddBulletsAndNumbers
Meta-Default-language=ja
Name=行頭に箇条書き記号・連番を付ける
Name[en]=Add Bullets and Numbers to Line Heads
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.4.18
Release-Date=2026-05-30
Tags=text,テキスト
X-com.swwwitch-Script-Name=AddBulletsAndNumbers
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AddBulletsAndNumbers.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AddBulletsAndNumbers.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/nd738e3258989
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/AddBulletsAndNumbers.jsx
Description-BEGIN
[ja]
選択したテキストフレームの各行頭に、箇条書き記号または連番を付与します。マーカーの書式と段落設定（行送り・段落前後のアキ・行揃え・インデント）もあわせて指定できます。
ダイアログを開くと現在の行頭マーカーから設定を推定し、プレビューを見ながら「現状の続き」として編集できます。
[en]
Adds a bullet or a sequence number to the start of each line in the selected text frames, and also sets the marker format and paragraph settings (leading, space before/after, justification, indents).
The dialog infers its settings from the markers already present, so you can carry on from the current state while watching a preview.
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
    "Version": "1.4.18",
    "Name": "行頭に箇条書き記号・連番を付ける",
    "X-com.swwwitch-Script-Name": "AddBulletsAndNumbers",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AddBulletsAndNumbers.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AddBulletsAndNumbers.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/nd738e3258989",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/AddBulletsAndNumbers.jsx"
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
    // ユーザー設定 / User settings
    // =========================================

    var BULLET_MARK = "・"; // 箇条書き記号の既定 / Default bullet symbol
    var START_NUMBER = 1;   // 開始番号 / Start number
    var DEFAULT_FONT_SIZE = 12; // 文字サイズを取得できなかったときの既定値(pt) / fallback font size (pt)
    var PREVIEW_DELAY_MS = 150; // 次の操作を待つ時間(ms)。この間に次の操作が来たら前の分は計算しない / how long to wait for the next input before previewing

    // 箇条書き記号の候補と、選択時に適用する比率(%)・本文タブストップ倍率 / Bullet symbol candidates, the scale (%) and the body tab-stop ratio applied when selected
    // bodyRatio 省略時は TAB_STOP_RATIO_1 を使用 / when bodyRatio is omitted, TAB_STOP_RATIO_1 is used
    var BULLET_SYMBOLS = [
        { mark: "•", scale: 100, bodyRatio: 0.8 },
        { mark: "-", scale: 100, bodyRatio: 0.8 },
        { mark: "●", scale: 50 },
        { mark: "○", scale: 50 },
        { mark: "◎", scale: 90 },
        // { mark: "★", scale: 90 },
        // { mark: "☆", scale: 90 },
        { mark: "■", scale: 90 },
        { mark: "□", scale: 90 },
        { mark: "◆", scale: 90 },
        { mark: "◇", scale: 90 }
    ];

    // リストの種類（ラジオの並び順）/ List types, in the order of their radios
    var LIST_TYPE_IDS = ["bullet", "numbered", "none"];

    // 区切り文字の候補（空文字＝なし。コロンは全角「：」）/ Delimiter candidates (empty = none; colon is full-width "：")
    var DELIMITERS = ["", ".", "：", "|"];

    // tabストップ既定倍率（文字サイズ基準, 種類ごと）/ Default tab stop ratios (relative to font size, per type)
    var TAB_STOP_RATIO_1 = 1.2;          // 箇条書き・丸数字の1つ目／本文（1ストップ）/ bullet & circled: 1st stop / body (single stop)
    var NUMBERED_TAB_STOP_RATIO_1 = 1.5; // 数字の1つ目（番号列）/ numbers 1st stop (number column)
    var ALPHA_TAB_STOP_RATIO_1 = 1.0;    // ABC の1つ目（マーカー列）/ ABC 1st stop (marker column)
    var NUMBERED_TAB_STOP_RATIO_2 = 2.0; // 番号付きリストの2つ目（本文）/ numbered 2nd stop (text)

    // 行揃えボタンの選択肢（左から並ぶ順）/ Justification buttons, in the order they appear
    var JUSTIFY_OPTIONS = [
        { id: "left", labelKey: "justifyButton.left" },
        { id: "center", labelKey: "justifyButton.center" },
        { id: "right", labelKey: "justifyButton.right" },
        { id: "justifyLeft", labelKey: "justifyButton.justifyLeft" },
        { id: "justifyAll", labelKey: "justifyButton.justifyAll" }
    ];

    // 和文フォント判定のキーワード（フォント数ぶん走査するため、呼び出しごとに作り直さない）
    // Keywords for the Japanese-font check (kept out of the function; it runs once per font)
    var JP_FONT_DENY_KEYWORDS = ["Apple LiGothic", "RyoGothicStd", "-KO", "-KL", "LogoArl", "Kana"];
    var JP_FONT_KEYWORDS = [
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

    // フォント一覧（ファミリー別）の控えを常駐エンジンに置くキー / $.global key for the cached font-family list
    var FONT_FAMILY_CACHE_KEY = "__AddBulletsAndNumbersFontFamilies";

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

    var POSITION_LABEL_WIDTH = 70;           /* 位置（タブストップ）ラベルの幅 / label width for the tab-stop rows */
    var DENSE_SPACING  = 6;                  /* ラジオ・入力行を詰めるパネルの間隔 / spacing for dense panels */
    var FIELD_LABEL_WIDTH = 100;             /* 書式・位置ラベルの幅 / label width for format & position rows */
    var PARAGRAPH_LABEL_WIDTH = 110;         /* 段落設定ラベルの幅 / label width for paragraph rows */
    var REORDER_BUTTON_HEIGHT = 22;          /* 並べ替えボタンの高さ / reorder button height */
    var FONT_DROPDOWN_WIDTH = 170;           /* フォント・スタイルのポップアップの幅 / font family & style popup width */
    var SWATCH_SIZE = 20;                    /* カラースウォッチの一辺 / color swatch size */
    var JUSTIFY_BUTTON_SIZE = 26;            /* 行揃えボタンの一辺 / justification button size */
    var LINE_LIST_SIZE = [250, 350];         /* 行一覧の大きさ [幅,高さ]（高さは約20pxで1行） / line list size (about 20px per row) */
    var LINE_LIST_NUMBER_COLUMN_WIDTH = 40;  /* 行一覧の行番号カラム幅 / row-number column width */
    var LINE_LIST_FONT_SIZE = 14;            /* 行一覧の文字サイズ / line list font size */

    /**
     * 縦積みカラムの共通レイアウトを設定する
     * @param {Group} targetGroup - 対象のグループ
     * @param {number} [spacing] - 要素間隔（省略時は COLUMN_SPACING）
     * @returns {void}
     */
    function setupColumn(targetGroup, spacing) {
        targetGroup.orientation = "column";
        targetGroup.alignChildren = ["fill", "top"];
        targetGroup.alignment = ["fill", "top"];
        targetGroup.spacing = (typeof spacing === "number") ? spacing : COLUMN_SPACING;
    }

    /**
     * 共通レイアウト済みのパネルを追加する
     * @param {Group|Panel|Window} parent - 追加先
     * @param {string} titleText - パネルのタイトル
     * @param {number} [spacing] - 要素間隔（省略時は PANEL_SPACING）
     * @returns {Panel} 追加したパネル
     */
    function addPanel(parent, titleText, spacing) {
        var panel = parent.add("panel", undefined, titleText);
        setupPanel(panel, spacing);
        return panel;
    }

    /**
     * 行の先頭に置くラベルを追加する
     * 幅を指定した場合は入力欄の位置がそろうよう右揃えにする（幅がないと右揃えは効かない）
     * @param {Group} row - 追加先の行グループ
     * @param {string} labelString - ラベル文字列
     * @param {number} [labelWidth] - ラベルの幅（省略時は内容にフィット）
     * @returns {StaticText} 追加したラベル
     */
    function addFieldLabel(row, labelString, labelWidth) {
        if (typeof labelWidth !== "number") return row.add("statictext", undefined, labelString);

        // 右揃えは生成時プロパティで渡す（後付けの代入だけでは効かない環境があるため、両方指定する）
        // Pass the justification as a creation property (a post-hoc assignment alone is ignored on some platforms)
        var label = row.add("statictext", undefined, labelString, { justify: "right" });
        label.preferredSize.width = labelWidth;
        label.justify = "right";
        return label;
    }

    /**
     * ラベル＋入力欄＋単位の1行を追加する
     * @param {Group|Panel} parent - 追加先
     * @param {string} labelString - ラベル文字列
     * @param {string} initialText - 入力欄の初期値
     * @param {number} [labelWidth] - ラベルの幅（指定すると右揃え。省略時は内容にフィット）
     * @param {string} [unitLabel] - 入力欄の後ろに置く単位（省略可）
     * @returns {{row: Group, label: StaticText, input: EditText}} 生成した行と部品
     */
    function addFieldRow(parent, labelString, initialText, labelWidth, unitLabel) {
        var row = parent.add("group");
        setupRow(row);
        var label = addFieldLabel(row, labelString, labelWidth);
        var input = addSteppedInput(row, initialText, false);
        input.characters = 4;
        if (unitLabel) row.add("statictext", undefined, unitLabel);
        return { row: row, label: label, input: input };
    }

    /**
     * ∧∨と入力欄をひと組にして行へ追加する（隙間0で突き合わせる）。↑↓キーも∧∨と同じ処理で増減する。
     * 下限・値を変えたあとの処理は wirePreviewInput() が input.stepOptions へ入れる
     * @param {Group} row - 追加先の行
     * @param {string} initialText - 入力欄の初期値
     * @param {boolean} isInteger - 整数のみの欄なら true
     * @returns {EditText} 入力欄（∧∨は .stepperGroup、増減の設定は .stepOptions で参照できる）
     */
    function addSteppedInput(row, initialText, isInteger) {
        var stepperInputGroup = row.add("group");
        stepperInputGroup.orientation = "row";
        stepperInputGroup.alignChildren = ["left", "center"];
        stepperInputGroup.spacing = 0;
        stepperInputGroup.margins = 0;
        var input;
        var stepOptions = { integer: isInteger };
        var stepperGroup = addStepper(stepperInputGroup, function () { return input; }, stepOptions);
        input = stepperInputGroup.add("edittext", undefined, initialText);
        input.stepOptions = stepOptions;
        input.stepperGroup = stepperGroup;
        /* ↑↓キーの押しっぱなしを先に控えてから、∧∨と同じ増減を割り当てる / track the arrow-key burst first, then share the stepper */
        trackArrowKeyBurst(input);
        bindSteppedArrowKeys(input, stepperGroup);
        return input;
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

    var LABELS = {
        dialog: {
            title: { ja: "箇条書き・番号付きリスト", en: "Add Bullets and Numbers" }
        },
        panel: {
            listType: { ja: "リストの種類", en: "List Type" },
            bulletStyle: { ja: "箇条書き記号", en: "Bullet Symbol" },
            numberStyle: { ja: "番号スタイル", en: "Number Style" },
            delimiter: { ja: "区切り文字", en: "Delimiter" },
            position: { ja: "位置（タブストップ）", en: "Position (Tab Stops)" },
            markerFormat: { ja: "マーカーの書式", en: "Marker Format" },
            reorderLines: { ja: "行の並べ替え", en: "Reorder Lines" },
            paragraph: { ja: "段落設定", en: "Paragraph Settings" }
        },
        radio: {
            bullet: { ja: "箇条書き", en: "Bullets" },
            numbered: { ja: "番号付きリスト", en: "Numbered List" },
            none: { ja: "なし", en: "None" },
            numberStyleNumber: { ja: "数字", en: "Numbers" },
            circledWhite: { ja: "白丸数字", en: "Circled (white)" },
            circledBlack: { ja: "黒丸数字", en: "Circled (black)" },
            upperAlpha: { ja: "ABC", en: "ABC" },
            delimiterNone: { ja: "なし", en: "None" },
            tabAlignLeft: { ja: "左", en: "Left" },
            tabAlignCenter: { ja: "中央", en: "Center" },
            tabAlignRight: { ja: "右", en: "Right" }
        },
        checkbox: {
            jpOnly: { ja: "和文フォントのみ", en: "Japanese fonts only" },
            zeroPad: { ja: "ゼロ埋め", en: "Zero padding" },
            hanging: { ja: "折り返し位置を揃える（ハンギング）", en: "Align wrapped lines (hanging indent)" },
            resetPerFrame: { ja: "フレームごとにリセット", en: "Restart each frame" }
        },
        listColumn: {
            number: { ja: "#", en: "#" },
            text: { ja: "テキスト", en: "Text" }
        },
        fieldLabel: {
            tabStop1: { ja: "マーカー", en: "Marker" },
            tabStop2: { ja: "本文", en: "Body" },
            font: { ja: "フォント", en: "Font" },
            fontStyle: { ja: "スタイル", en: "Style" },
            scale: { ja: "比率", en: "Scale" },
            baselineShift: { ja: "ベースライン", en: "Baseline" },
            markerColor: { ja: "記号／番号", en: "Marker/Number" },
            delimiterColor: { ja: "区切り文字", en: "Delimiter" },
            leading: { ja: "行送り", en: "Leading" },
            spaceBefore: { ja: "段落前のアキ", en: "Space Before" },
            spaceAfter: { ja: "段落後のアキ", en: "Space After" },
            leftIndent: { ja: "インデント", en: "Indent" },
            justify: { ja: "行揃え", en: "Justification" },
            startNumber: { ja: "開始番号", en: "Start No." }
        },
        button: {
            cancel: { ja: "キャンセル", en: "Cancel" },
            showHidden: { ja: "制御文字を表示", en: "Show Hidden Characters" },
            reset: { ja: "リセット", en: "Reset" },
            moveTop: { ja: "先頭へ", en: "Top" },
            moveUp: { ja: "上へ", en: "Up" },
            moveDown: { ja: "下へ", en: "Down" },
            moveBottom: { ja: "末尾へ", en: "Bottom" },
            sortByName: { ja: "名前順", en: "By Name" },
            sortByValue: { ja: "数値順", en: "By Number" },
            sortByValueDesc: { ja: "数値順（逆）", en: "By Number ↓" }
        },
        justifyButton: {
            left: { ja: "左揃え", en: "Left" },
            center: { ja: "中央揃え", en: "Center" },
            right: { ja: "右揃え", en: "Right" },
            justifyLeft: { ja: "均等配置（最終行左揃え）", en: "Justify (last line left)" },
            justifyAll: { ja: "両端揃え", en: "Justify all" }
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
            typeNone: {
                ja: "行頭のマーカーを削除します。タブストップも解除します。",
                en: "Removes the leading markers, and clears the tab stops as well."
            },
            bulletStyle: {
                ja: "記号ごとに拡大率と本文位置の既定値が変わります。",
                en: "Each glyph brings its own default scale and body position."
            },
            circledNumber: {
                ja: "①〜⑳の範囲外は素の数字になります。",
                en: "Numbers outside 1-20 fall back to plain digits."
            },
            upperAlpha: {
                ja: "A〜Z の範囲外（27番目以降）は素の数字になります。",
                en: "Items past Z (the 27th and later) fall back to plain digits."
            },
            tabStop1: {
                ja: "数字／ABC の番号を置く位置です。揃え方は下の［左］［中央］［右］で選びます。箇条書き・丸数字では使いません。",
                en: "Where the number is placed for number / ABC lists; choose its alignment below. Not used for bullets or circled numbers."
            },
            tabStop2: {
                ja: "本文の開始位置です（「なし」以外のすべての種類で使います）。「折り返し位置を揃える」がオンのときはインデントと同じ値になります。",
                en: "Where the body text starts (used by every type except None). While wrapped lines are aligned, it follows the indent."
            },
            tabAlign: {
                ja: "数字／ABC のマーカー位置での揃え方です。箇条書きと丸数字では使用しません。",
                en: "Alignment at the marker position for number / ABC lists. Not used for bullets or circled numbers."
            },
            scale: {
                ja: "記号・番号の拡大率（水平・垂直を同率で適用）",
                en: "Scale of the marker/number (applied equally to horizontal and vertical)"
            },
            baselineShift: {
                ja: "記号・番号の上下位置（ベースラインシフト）",
                en: "Vertical offset of the marker/number (baseline shift)"
            },
            zeroPad: {
                ja: "最大桁数に合わせて先頭を 0 で埋めます（数字のみ）",
                en: "Pad numbers with leading zeros to the largest width (numbers style only)"
            },
            font: {
                ja: "記号・番号に適用するフォントファミリーです。",
                en: "Font family applied to the marker/number."
            },
            fontStyle: {
                ja: "選択したフォントファミリー内のスタイルです。",
                en: "Style within the selected font family."
            },
            jpOnly: {
                ja: "フォント一覧を和文フォントだけに絞り込みます",
                en: "Limit the font list to Japanese fonts"
            },
            justify: {
                ja: "段落の行揃えです。既定はテキストの種類に合わせて、ポイント文字＝左揃え、エリア内文字＝均等配置（最終行左揃え）になります。",
                en: "Paragraph justification. The default follows the text kind: left for point text, justified with the last line left for area text."
            },
            leading: {
                ja: "行送り（空欄のままなら変更しません）。固定値ではなく、文字サイズに対する割合として自動行送りに設定します。",
                en: "Line leading (left blank = leave unchanged). Applied as an auto-leading amount (% of the font size), not as a fixed value."
            },
            spaceBefore: {
                ja: "段落前のアキ（空欄のままなら変更しません）",
                en: "Space before the paragraph (left blank = leave unchanged)"
            },
            spaceAfter: {
                ja: "段落後のアキ（空欄のままなら変更しません）",
                en: "Space after the paragraph (left blank = leave unchanged)"
            },
            hanging: {
                ja: "2行以上に折り返したとき、2行目以降の開始位置を本文位置にそろえます。",
                en: "When a line wraps, align the second and later lines with the body text."
            },
            leftIndent: {
                ja: "折り返し行の開始位置です。通常は本文位置と同じ値にします。",
                en: "Start position for wrapped lines. Usually set this to the same value as the body position."
            },
            showHidden: {
                ja: "タブや改行などの制御文字の表示／非表示を切り替えます",
                en: "Toggle display of hidden characters such as tabs and line breaks"
            },
            color: {
                ja: "記号・番号のカラー。四角をクリックするとカラーピッカーを開きます。",
                en: "Color of the marker/number. Click the swatch to open the color picker."
            },
            delimiterColor: {
                ja: "区切り文字のカラー。四角をクリックするとカラーピッカーを開きます。",
                en: "Color of the delimiter. Click the swatch to open the color picker."
            },
            reset: {
                ja: "比率・ベースライン・開始番号・カラー・段落前後のアキ・インデント・タブストップをまとめてリセットします。行の並べ替えは元に戻りません。",
                en: "Resets scale, baseline shift, start number, color, space before/after, indent, and tab stops at once. Line reordering is not undone."
            },
            startNumber: {
                ja: "連番の開始番号です。複数フレームを選択したときは、先頭のフレームから通しで番号を振ります。",
                en: "The number to start counting from. With multiple frames selected, numbering runs continuously from the first frame."
            },
            resetPerFrame: {
                ja: "複数フレーム選択時、フレームごとに開始番号から振り直します",
                en: "With multiple frames selected, restart from the start number in each frame"
            },
            lineList: {
                ja: "マーカーを除いた本文の一覧です。行を選んで下のボタンで並べ替えます（shift／command＋クリックで複数選択）。キャンセルすると元の並びに戻ります。",
                en: "The body text without markers. Select lines and reorder them with the buttons below (Shift/Command-click for several). Cancel restores the original order."
            },
            sortByName: {
                ja: "すべての行を本文の文字順に並べ替えます",
                en: "Sort every line by its body text"
            },
            sortByValue: {
                ja: "本文に含まれる最初の数値の小さい順に並べ替えます。数値のない行は末尾へ移ります。",
                en: "Sort by the first number in each line, smallest first. Lines without a number go to the end."
            },
            sortByValueDesc: {
                ja: "本文に含まれる最初の数値の大きい順に並べ替えます。数値のない行は末尾へ移ります。",
                en: "Sort by the first number in each line, largest first. Lines without a number go to the end."
            }
        },
        alert: {
            noDoc: { ja: "ドキュメントが開かれていません。", en: "No document open." },
            noSelection: { ja: "テキストオブジェクトを選択してください。", en: "Please select text objects." },
            noTextFrame: { ja: "テキストフレームを選択してください。", en: "Please select text frames." },
            circledLimit: {
                ja: "丸数字は20までです。21番目以降は素の数字になります。",
                en: "Circled numbers support up to 20; the 21st and later become plain numbers."
            }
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

    // =========================================
    // セッション状態 / Session state
    // =========================================
    // Illustratorの起動中だけダイアログの値を保持する（ファイルには保存しない）
    // Dialog values are kept only while Illustrator is running (nothing is written to disk)

    /* 旧版の $.global のキーを1度だけ読み継ぐ / The old $.global key is read once */
    var LEGACY_ENGINE_STATE_KEY = "__AddBulletsAndNumbers__";
    var settingsStore = createSettingsStore(SCRIPT_NAME, "session", {
        legacy: function () { return $.global[LEGACY_ENGINE_STATE_KEY] || null; }
    });

    /**
     * 前回のダイアログ設定を読み込む。
     * 項目ごとの確認は applySessionState() が行うため、既定値は {}（中身を問わず受け取る）
     * @returns {object} 保存されている設定（初回は空のオブジェクト）
     */
    function loadSessionState() {
        return settingsStore.load({});
    }

    /**
     * 現在のダイアログ設定を保存する
     * @param {object} state - 保存する設定
     * @returns {void}
     */
    function saveSessionState(state) {
        settingsStore.save(state || {});
    }

    // =========================================
    // テキスト行の共通処理 / Line helpers
    // =========================================

    /**
     * テキストフレームの配列から最初のテキストフレームを返す
     * @param {Array<TextFrame>} textFrames - 対象のテキストフレーム配列
     * @returns {TextFrame|null} 先頭のテキストフレーム（なければ null）
     */
    function firstTextFrame(textFrames) {
        for (var i = 0; i < textFrames.length; i++) {
            if (textFrames[i].typename === "TextFrame") return textFrames[i];
        }
        return null;
    }

    /**
     * 改行コードを統一したうえでテキストを行配列へ分割する
     * @param {string} text - 対象のテキスト
     * @returns {string[]} 行の配列
     */
    function splitIntoLines(text) {
        return String(text).replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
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
    // 並べ替えのキー / Sort keys
    // =========================================
    // 比較関数つきの sort() は ExtendScript で遅く、並びが狂うこともあるため、文字列のキーを作って引数なしの sort() で並べる
    // Array.sort() with a comparator is slow in ExtendScript and can misorder, so build string keys and call sort() without one

    /* キーの区切り（どの文字より前に並ぶ） / Key separator (sorts before every other character) */
    var SORT_KEY_SEPARATOR = String.fromCharCode(1);

    /**
     * 文字列のキーで配列を並べ替えた新しい配列を返す（キーが同じものは元の順のまま）
     * @param {Array} items - 並べ替える配列
     * @param {function(*): string} getKey - 要素からキーを作る関数
     * @returns {Array} 並べ替えた新しい配列
     */
    function sortByStringKeys(items, getKey) {
        var keyedEntries = [];
        for (var i = 0; i < items.length; i++) {
            keyedEntries.push(String(getKey(items[i])) + SORT_KEY_SEPARATOR + zeroPadNumber(i, 10));
        }
        keyedEntries.sort();
        var sortedItems = [];
        for (var j = 0; j < keyedEntries.length; j++) {
            var itemIndex = parseInt(keyedEntries[j].substring(keyedEntries[j].lastIndexOf(SORT_KEY_SEPARATOR) + 1), 10);
            sortedItems.push(items[itemIndex]);
        }
        return sortedItems;
    }

    /**
     * 数値を、文字列の並びが数値の昇順と同じになるキーにする（±4.9e10 の範囲、小数第3位まで）
     * @param {number} value - 数値（降順にしたいときは符号を反転して渡す）
     * @returns {string} 15桁にそろえたキー
     */
    function numberSortKey(value) {
        var clampedValue = Math.max(-4.9e10, Math.min(4.9e10, Number(value) || 0));
        // toFixed の有効桁（約15桁）に収まるよう、整数部11桁＋小数3桁にする / keep within toFixed's ~15 significant digits
        var keyText = (5e10 + clampedValue).toFixed(3);
        while (keyText.length < 15) keyText = "0" + keyText;
        return keyText;
    }

    // =========================================
    // 行頭マーカーのパターン / Line-head marker patterns
    // =========================================
    // main() より前に置く（var は呼び出しの時点で代入されている必要がある）/ placed before main() so the vars are assigned when it runs

    /* このスクリプトが付けた番号（先頭タブ + 番号記号 + 区切り文字(任意) + タブ）/ our generated number (leading tab + glyph + optional delimiter + tab) */
    var GENERATED_MARKER_PATTERN = /^\t(?:[①-⑳]|[❶-❿]|[⓫-⓴]|[A-Za-z]|[〇一二三四五六七八九十百千]+|\d+)[.:：|]?\t/;
    /* 丸数字（先頭タブなし。丸数字は一意なので区切りなしでも対象）/ circled glyph (no leading tab; unambiguous, so no delimiter needed) */
    var CIRCLED_MARKER_PATTERN = /^(?:[①-⑳]|[❶-❿]|[⓫-⓴])[\t 　]*/;
    /* 丸数字の21番以降（素の数字 + タブ。⑳から続く番号のときだけ）/ circled numbering past 20 (plain number + tab; only when it continues from ⑳) */
    var CIRCLED_OVERFLOW_MARKER_PATTERN = /^(\d+)\t/;
    /* 手打ちの番号（数字 + 区切り + スペース/タブ）/ hand-typed number (digits + delimiter + space/tab) */
    var HAND_TYPED_NUMBER_PATTERN = /^\d+[.:：|][\t 　]+/;
    /* 手打ちの ABC（英字1字 + 区切り + スペース/タブ。A から続く連番のときだけ）/ hand-typed ABC (one letter + delimiter + space/tab; only in a run starting at A) */
    var HAND_TYPED_LETTER_PATTERN = /^([A-Za-z])[.:：|][\t 　]+/;
    /* 元テキストの箇条書き記号・「数字.」。中黒の異体字（・･·）も対象。行頭の空白・タブも含める
       文字クラスは BULLET_SYMBOLS の記号をすべて含めること（記号を追加したらここにも追加）
       「-」は直後がタブ/空白のときだけ（-5℃ / -10% を守る）、「数字.」は直後が数字でないときだけ（12.5 を守る）
       Original bullets / "number."; middle-dot variants included, along with leading spaces/tabs.
       The class must cover every BULLET_SYMBOLS glyph. "-" only before a tab/space; "number." only when no digit follows */
    var BULLET_MARKER_PATTERN = /^[\t 　]*(?:[・･·•◦●○◎□■◆◇✓]|-(?=[\t 　])|\d+\.(?!\d))[\t 　]*/;

    // =========================================
    // 控えを取る属性 / Attributes kept in the snapshot
    // =========================================

    /* 段落の書式。戻す順に並べる（行送りの代入は自動行送りを解除するため、autoLeading は行送りの後）
       Paragraph format, in restore order (assigning leading turns auto-leading off, so autoLeading comes after it) */
    var PARAGRAPH_FORMAT_ATTRIBUTES = [
        { group: "characterAttributes", name: "leading" },
        { group: "paragraphAttributes", name: "autoLeadingAmount" },
        { group: "characterAttributes", name: "autoLeading" },
        { group: "paragraphAttributes", name: "justification" },
        { group: "paragraphAttributes", name: "spaceBefore" },
        { group: "paragraphAttributes", name: "spaceAfter" },
        { group: "paragraphAttributes", name: "leftIndent" },
        { group: "paragraphAttributes", name: "firstLineIndent" }
    ];

    /* 1文字ずつ控える文字属性 / Character attributes kept per character */
    var CHARACTER_SNAPSHOT_ATTRIBUTES = ["textFont", "size", "horizontalScale", "verticalScale", "baselineShift", "tracking", "fillColor"];

    /* 段落の書式（paragraphFormat のキー → 段落属性）。null の項目は変更しない
       Paragraph format keys mapped to paragraph attributes; null entries are left unchanged */
    var PARAGRAPH_FORMAT_SETTERS = [
        { key: "spaceBeforePt", name: "spaceBefore" },
        { key: "spaceAfterPt", name: "spaceAfter" },
        { key: "leftIndentPt", name: "leftIndent" },
        { key: "firstLineIndentPt", name: "firstLineIndent" }
    ];

    // =========================================
    // メイン処理 / Main
    // =========================================

    main();

    /**
     * 前提チェックののち、ダイアログ（プレビュー＆確定）を表示する
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) { alert(getLabel('alert.noDoc')); return; }
        var currentSelection = app.activeDocument.selection;
        if (currentSelection.length === 0) { alert(getLabel('alert.noSelection')); return; }

        // 選択（グループ内含む）からテキストフレームを収集 / Gather text frames from the selection (groups included)
        var targetSelection = collectSelectionTextFrames(currentSelection, { textRangeToFrame: false });
        if (targetSelection.length === 0) {
            alert(getLabel('alert.noTextFrame'));
            return;
        }

        // 複数選択時は「上から下、同じ高さなら左から右」に並べ替えて連番が見た目順になるように
        // For multiple frames, order top→bottom (then left→right) so numbering matches visual order
        targetSelection = sortByStringKeys(targetSelection, function (frame) {
            // Illustrator は上ほど top が大きいので、符号を反転して昇順に並べる / higher = larger top, so negate it for ascending order
            return numberSortKey(-frame.top) + SORT_KEY_SEPARATOR + numberSortKey(frame.left);
        });

        // Illustrator の箇条書き・番号付きリストは本文の記号にしてから扱う（現在の状態の推定と、記号の付け替えのため）
        // Turn Illustrator bullet and numbered lists into text first, so the current state can be detected and the markers replaced
        var listStyleBackups = convertListStylesToText(targetSelection);

        // キャンセル（や途中のエラー）では、変換前の控えに差し替えて箇条書きを元に戻す
        // On cancel (or an error), swap the pre-conversion backups back in so the list styles return
        var committed = false;
        try {
            committed = showDialog(targetSelection);
        } finally {
            if (committed) {
                discardListStyleBackups(listStyleBackups);
            } else {
                restoreListStyleBackups(listStyleBackups);
            }
            app.redraw();
        }
    }

    /**
     * Illustrator の箇条書き・番号付きリストを［テキストに変換］で本文の記号にする（行頭が「•＋タブ」などになる）
     * listStyle はスクリプトから読めず「なし」も書けないので、フレームを1つずつ選択してメニューのコマンドを実行する。
     * 変換したフレームは、変換前の複製を非表示で控える（キャンセルで元に戻すため）。終わったら元の選択に戻す
     * @param {Array<TextFrame>} textFrames - 対象のテキストフレーム
     * @returns {Array<{frame: TextFrame, backup: TextFrame}>} 変換したフレームと、その変換前の控え
     */
    function convertListStylesToText(textFrames) {
        var doc = app.activeDocument;
        var savedSelection = [];
        var backups = [];
        for (var i = 0; i < doc.selection.length; i++) savedSelection.push(doc.selection[i]);
        for (var j = 0; j < textFrames.length; j++) {
            var textFrame = textFrames[j];
            doc.selection = null;
            var backupFrame = duplicateAsHiddenBackup(textFrame);
            var contentsBefore = textFrame.contents;
            textFrame.selected = true;
            // 選択を変えた直後は古い選択のままコマンドが走ることがあるので、先に再描画する
            // Redraw first, as a command right after changing the selection may still see the old one
            app.redraw();
            app.executeMenuCommand("convert list style to text");
            if (!backupFrame) continue;
            // 本文が変わらなければリストではなかったので、控えは要らない / unchanged text means there was no list, so drop the backup
            if (textFrame.contents === contentsBefore) {
                backupFrame.remove();
            } else {
                backups.push({ frame: textFrame, backup: backupFrame });
            }
        }
        doc.selection = savedSelection;
        return backups;
    }

    /**
     * テキストフレームを直後（背面）に複製して非表示にする。スレッドでつながったフレームは複製しない
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {TextFrame|null} 非表示の複製（作れなければ null）
     */
    function duplicateAsHiddenBackup(textFrame) {
        var backupFrame = null;
        try {
            // スレッドの1枠だけを複製すると本文のつながりが変わるため控えない / a single frame of a thread cannot be duplicated on its own
            if (textFrame.story.textFrames.length > 1) return null;
            backupFrame = textFrame.duplicate(textFrame, ElementPlacement.PLACEAFTER);
            backupFrame.hidden = true;
        } catch (e) {
            if (backupFrame) { try { backupFrame.remove(); } catch (eRemove) { } }
            backupFrame = null;
        }
        return backupFrame;
    }

    /**
     * 変換したフレームを消し、変換前の控えを表示して元に戻す（キャンセル時）
     * @param {Array<{frame: TextFrame, backup: TextFrame}>} backups - convertListStylesToText() が返した控え
     * @returns {void}
     */
    function restoreListStyleBackups(backups) {
        // 途中のエラーのあとにも呼ばれるため、1件の失敗で残りを止めない / also runs after an error, so one failure must not stop the rest
        for (var i = 0; i < backups.length; i++) {
            try {
                var wasSelected = backups[i].frame.selected;
                backups[i].backup.hidden = false;
                backups[i].frame.remove();
                if (wasSelected) backups[i].backup.selected = true;
            } catch (e) { }
        }
    }

    /**
     * 変換前の控えを削除する（OK で確定したとき）
     * @param {Array<{frame: TextFrame, backup: TextFrame}>} backups - convertListStylesToText() が返した控え
     * @returns {void}
     */
    function discardListStyleBackups(backups) {
        for (var i = 0; i < backups.length; i++) {
            backups[i].backup.remove();
        }
    }

    // =========================================
    // カラー / Color
    // =========================================
    // 色は "RRGGBB" または "cmyk:C,M,Y,K" の文字列でやり取りする（セッション保存も同じ形式）
    // Colors travel as "RRGGBB" or "cmyk:C,M,Y,K" strings (the session state uses the same form)

    /**
     * ドキュメントのカラースペースに応じた黒を生成する
     * @returns {CMYKColor|RGBColor} 生成した黒
     */
    function makeDocumentBlack() {
        if (app.documents.length && app.activeDocument.documentColorSpace === DocumentColorSpace.CMYK) {
            return pickerStringToAiColor(formatCmykString(0, 0, 0, 100));
        }
        return pickerStringToAiColor("000000");
    }

    /**
     * 先頭テキストフレームの塗り色を取得する（取得できなければ黒）
     * @param {Array<TextFrame>} textFrames - 対象のテキストフレーム配列
     * @returns {CMYKColor|RGBColor|GrayColor} 基準となる塗り色
     */
    function getBaseFillColor(textFrames) {
        var fillColor = readFirstFrameAttribute(textFrames, "characterAttributes", "fillColor");
        if (fillColor && fillColor.typename && fillColor.typename !== "NoColor") return fillColor;
        return makeDocumentBlack();
    }

    /**
     * CMYK形式のカラー文字列かどうかを判定する
     * @param {string} colorString - 判定する文字列
     * @returns {boolean} "cmyk:" で始まれば true
     */
    function isCmykString(colorString) {
        return String(colorString).indexOf("cmyk:") === 0;
    }

    /**
     * "cmyk:C,M,Y,K" 形式の文字列を各成分に分ける
     * @param {string} colorString - "cmyk:C,M,Y,K" 形式の文字列
     * @returns {{c: number, m: number, y: number, k: number}} 各成分（読めない値は0）
     */
    function parseCmykString(colorString) {
        var parts = String(colorString).replace("cmyk:", "").split(",");
        return { c: Number(parts[0]) || 0, m: Number(parts[1]) || 0, y: Number(parts[2]) || 0, k: Number(parts[3]) || 0 };
    }

    /**
     * CMYKの各成分を "cmyk:C,M,Y,K" 形式の文字列にする（整数に丸める）
     * @param {number} c - C（0〜100）
     * @param {number} m - M（0〜100）
     * @param {number} y - Y（0〜100）
     * @param {number} k - K（0〜100）
     * @returns {string} "cmyk:C,M,Y,K" 形式の文字列
     */
    function formatCmykString(c, m, y, k) {
        return "cmyk:" + Math.round(c) + "," + Math.round(m) + "," + Math.round(y) + "," + Math.round(k);
    }

    /**
     * RGBの各成分を16進数の文字列にする
     * @param {number} red - R（0〜255）
     * @param {number} green - G（0〜255）
     * @param {number} blue - B（0〜255）
     * @returns {string} "RRGGBB" 形式の文字列（大文字）
     */
    function rgbToHex(red, green, blue) {
        var channels = [red, green, blue];
        var hexText = "";
        for (var i = 0; i < channels.length; i++) {
            var channelHex = Math.round(channels[i]).toString(16).toUpperCase();
            hexText += (channelHex.length < 2) ? "0" + channelHex : channelHex;
        }
        return hexText;
    }

    /**
     * 16進数の文字列をRGBの各成分に分ける（6桁でなければ黒）
     * @param {string} hexText - "RRGGBB" 形式の文字列（先頭の # は可）
     * @returns {{r: number, g: number, b: number}} RGBの各成分（0〜255）
     */
    function hexToRgb(hexText) {
        var hex = String(hexText || "").replace(/^#/, "");
        if (hex.length !== 6) hex = "000000";
        return {
            r: parseInt(hex.substring(0, 2), 16) || 0,
            g: parseInt(hex.substring(2, 4), 16) || 0,
            b: parseInt(hex.substring(4, 6), 16) || 0
        };
    }

    /**
     * CMYKをRGBへ簡易換算する（画面表示用）
     * @param {number} c - C（0〜100）
     * @param {number} m - M（0〜100）
     * @param {number} y - Y（0〜100）
     * @param {number} k - K（0〜100）
     * @returns {{r: number, g: number, b: number}} RGBの各成分（0〜255）
     */
    function cmykToRgbApprox(c, m, y, k) {
        var keyFactor = 1 - k / 100;
        return {
            r: Math.round(255 * (1 - c / 100) * keyFactor),
            g: Math.round(255 * (1 - m / 100) * keyFactor),
            b: Math.round(255 * (1 - y / 100) * keyFactor)
        };
    }

    /**
     * Illustratorのカラーをカラー文字列へ変換する
     * @param {CMYKColor|RGBColor|GrayColor} aiColor - 変換元のカラー
     * @returns {string} "RRGGBB" または "cmyk:C,M,Y,K" 形式の文字列（それ以外の種類は黒）
     */
    function aiColorToPickerString(aiColor) {
        if (aiColor.typename === "RGBColor") return rgbToHex(aiColor.red, aiColor.green, aiColor.blue);
        if (aiColor.typename === "CMYKColor") return formatCmykString(aiColor.cyan, aiColor.magenta, aiColor.yellow, aiColor.black);
        if (aiColor.typename === "GrayColor") return formatCmykString(0, 0, 0, aiColor.gray);
        return "000000";
    }

    /**
     * カラー文字列を Illustrator のカラーへ変換する
     * @param {string} pickerString - "RRGGBB" または "cmyk:C,M,Y,K" 形式の文字列
     * @returns {CMYKColor|RGBColor} 変換したカラー
     */
    function pickerStringToAiColor(pickerString) {
        if (isCmykString(pickerString)) {
            var cmykParts = parseCmykString(pickerString);
            var cmykColor = new CMYKColor();
            cmykColor.cyan = cmykParts.c; cmykColor.magenta = cmykParts.m; cmykColor.yellow = cmykParts.y; cmykColor.black = cmykParts.k;
            return cmykColor;
        }
        var rgbParts = hexToRgb(pickerString);
        var rgbColor = new RGBColor();
        rgbColor.red = rgbParts.r; rgbColor.green = rgbParts.g; rgbColor.blue = rgbParts.b;
        return rgbColor;
    }

    /**
     * Illustratorのカラーを画面表示用のRGBへ変換する（CMYK・グレーは近似、それ以外は白）
     * @param {CMYKColor|RGBColor|GrayColor} aiColor - 変換元のカラー
     * @returns {{r: number, g: number, b: number}} RGBの各成分（0〜255）
     */
    function aiColorToDisplayRgb(aiColor) {
        if (aiColor.typename === "RGBColor") return { r: aiColor.red, g: aiColor.green, b: aiColor.blue };
        if (aiColor.typename === "CMYKColor") return cmykToRgbApprox(aiColor.cyan, aiColor.magenta, aiColor.yellow, aiColor.black);
        if (aiColor.typename === "GrayColor") return cmykToRgbApprox(0, 0, 0, aiColor.gray);
        return { r: 255, g: 255, b: 255 };
    }

    /**
     * コントロール全面を指定のRGBで塗り、必要なら枠線を引く（onDraw から呼ぶ）
     * @param {Group} control - 描画対象のコントロール
     * @param {{r: number, g: number, b: number}} rgb - 塗りの色（0〜255）
     * @param {number[]} [borderColor] - 枠線の色 [r,g,b,a]（0〜1。省略時は枠線なし）
     * @returns {void}
     */
    function drawColorBox(control, rgb, borderColor) {
        var graphics = control.graphics;
        var width = control.size[0];
        var height = control.size[1];

        // 描くたびにパスを作り直す（前のパスに足されると塗りが線画になる）/ Start a fresh path each time; appending to the previous one turns the fill into an outline
        graphics.newPath();
        graphics.rectPath(0, 0, width, height);
        graphics.fillPath(graphics.newBrush(graphics.BrushType.SOLID_COLOR, [rgb.r / 255, rgb.g / 255, rgb.b / 255, 1]));
        if (!borderColor) return;

        graphics.newPath();
        graphics.rectPath(0, 0, width, height);
        graphics.strokePath(graphics.newPen(graphics.PenType.SOLID_COLOR, borderColor, 1));
    }

    /**
     * カラースウォッチ（クリックでカラーピッカーを開く四角）を生成する
     * @param {Group|Panel} parent - 追加先
     * @param {CMYKColor|RGBColor|GrayColor} aiColor - 初期カラー
     * @param {number} swatchSize - 一辺の長さ
     * @returns {Group} 生成したスウォッチ（_aiColor に現在のカラーを保持）
     */
    function createColorSwatch(parent, aiColor, swatchSize) {
        var swatch = parent.add("group");
        swatch.preferredSize = [swatchSize, swatchSize];
        swatch.minimumSize = [swatchSize, swatchSize];
        swatch._aiColor = aiColor;
        swatch.onDraw = function () { drawColorBox(this, aiColorToDisplayRgb(this._aiColor), [0.5, 0.5, 0.5, 1]); };
        return swatch;
    }

    /**
     * onDraw で描くコントロールを描き直す（色や選択状態の変更を画面へ反映）
     * @param {Group|Button} control - onDraw を持つコントロール
     * @returns {void}
     */
    function redrawCustomDrawnControl(control) {
        if (!isStepperWindowVisible(control)) return; /* 表示前は show() のときに描かれる / drawn on show() anyway */
        control.hide();
        control.show();
    }

    // =========================================
    // 行揃えボタンの描画 / Justification button icons
    // =========================================
    // UnifiedTypePalette.jsx の実装を流用 / Ported from UnifiedTypePalette.jsx

    /**
     * テーマと選択状態に応じたボタンの配色を返す
     * @param {boolean} isLight - 明るいテーマかどうか
     * @param {boolean} isActive - 選択中かどうか
     * @returns {{bg: number[], border: (number[]|null), line: number[]}} 背景・枠線・罫線の色
     */
    function getJustifyColors(isLight, isActive) {
        if (isLight) {
            return {
                bg: isActive ? [0.40, 0.40, 0.40, 1] : [1, 1, 1, 1],
                border: isActive ? [0.30, 0.30, 0.30, 1] : [0.62, 0.62, 0.62, 1],
                line: isActive ? [1, 1, 1, 1] : [0.25, 0.25, 0.25, 1]
            };
        }
        return {
            bg: isActive ? [0.92, 0.92, 0.92, 1] : [0.30, 0.30, 0.30, 1],
            border: null,
            line: isActive ? [0.16, 0.16, 0.16, 1] : [0.82, 0.82, 0.82, 1]
        };
    }

    /**
     * アイコンの各行の長さを返す
     * @param {string} justifyId - 行揃えのID
     * @param {number} longWidth - 長い行の幅
     * @param {number} shortWidth - 短い行の幅
     * @returns {number[]} 上から4行ぶんの幅
     */
    function getJustifyLineWidths(justifyId, longWidth, shortWidth) {
        if (justifyId === "justifyAll") return [longWidth, longWidth, longWidth, longWidth];
        if (justifyId === "justifyLeft") return [longWidth, longWidth, longWidth, shortWidth];
        return [longWidth, shortWidth, longWidth, shortWidth];
    }

    /**
     * アイコンの各行の開始位置を返す
     * @param {string} justifyId - 行揃えのID
     * @param {number} buttonWidth - ボタンの幅
     * @param {number} lineWidth - その行の幅
     * @returns {number} 行の開始X座標
     */
    function getJustifyLineX(justifyId, buttonWidth, lineWidth) {
        var iconMargin = 5;
        if (justifyId === "right") return buttonWidth - iconMargin - lineWidth;
        if (justifyId === "center") return Math.round((buttonWidth - lineWidth) / 2);
        return iconMargin;
    }

    /**
     * 行揃えボタンの背景とアイコンを描く
     * @param {Button} button - 対象のボタン（justifyId を持つ）
     * @param {boolean} isActive - 選択中かどうか
     * @param {boolean} isLight - 明るいテーマかどうか
     * @returns {void}
     */
    function drawJustifyIcon(button, isActive, isLight) {
        var graphics = button.graphics;
        var buttonWidth = button.size[0];
        var buttonHeight = button.size[1];
        var iconColors = getJustifyColors(isLight, isActive);

        // 描くたびにパスを作り直す（前のパスに足されると塗りが線画になる）/ Start a fresh path each time; appending to the previous one turns the fill into an outline
        graphics.newPath();
        graphics.rectPath(0, 0, buttonWidth, buttonHeight);
        graphics.fillPath(graphics.newBrush(graphics.BrushType.SOLID_COLOR, iconColors.bg));
        if (iconColors.border) {
            graphics.newPath();
            graphics.rectPath(0, 0, buttonWidth, buttonHeight);
            graphics.strokePath(graphics.newPen(graphics.PenType.SOLID_COLOR, iconColors.border, 1));
        }

        var linePen = graphics.newPen(graphics.PenType.SOLID_COLOR, iconColors.line, 1.2);
        var rowYs = [7, 11, 15, 19];
        var lineWidths = getJustifyLineWidths(button.justifyId, 15, 10);
        for (var i = 0; i < rowYs.length; i++) {
            var lineStartX = getJustifyLineX(button.justifyId, buttonWidth, lineWidths[i]);
            graphics.newPath();
            graphics.moveTo(lineStartX, rowYs[i]);
            graphics.lineTo(lineStartX + lineWidths[i], rowYs[i]);
            graphics.strokePath(linePen);
        }
    }

    /**
     * 行揃えのIDを Justification へ変換する
     * @param {string} justifyId - 行揃えのID
     * @returns {Justification} 対応する Justification
     */
    function resolveJustification(justifyId) {
        if (justifyId === "center") return Justification.CENTER;
        if (justifyId === "right") return Justification.RIGHT;
        if (justifyId === "justifyLeft") return Justification.FULLJUSTIFYLASTLINELEFT;
        if (justifyId === "justifyAll") return Justification.FULLJUSTIFY;
        return Justification.LEFT;
    }

    /**
     * テキストの種類に応じた既定の行揃えIDを求める
     * ポイント文字は左揃え、エリア内文字は均等配置（最終行左揃え）
     * @param {Array<TextFrame>} textFrames - 対象のテキストフレーム配列
     * @returns {string} 行揃えのID
     */
    function defaultJustifyId(textFrames) {
        var frame = firstTextFrame(textFrames);
        return (frame && getTextFrameKindKey(frame) === "area") ? "justifyLeft" : "left";
    }

    // =========================================
    // 現在状態の推定 / Detect current state
    // =========================================

    /**
     * 区切り文字の DELIMITERS 内でのインデックスを取得する
     * @param {string} delimiterChar - 区切り文字
     * @returns {number} インデックス（未一致は 0＝なし）
     */
    function findDelimiterIndex(delimiterChar) {
        for (var i = 0; i < DELIMITERS.length; i++) {
            if (DELIMITERS[i] === delimiterChar) return i;
        }
        return 0;
    }

    /**
     * 現在の行頭マーカーからダイアログの初期状態を推定する（このスクリプトが付与した形式を想定）
     * マーカーの範囲は控えを取ったときの判定（listMarkerLength）と同じものを使い、外す範囲と推定をそろえる
     * @param {Array<object>} frameSnapshots - captureFrameSnapshots() が返した控え（先頭のフレームを見る）
     * @returns {{type: string, bulletIndex: number, numberStyle: string, delimiterIndex: number}} 推定した初期状態
     */
    function detectCurrentListState(frameSnapshots) {
        var detectedState = { type: "bullet", bulletIndex: 0, numberStyle: "number", delimiterIndex: 1 };
        if (!frameSnapshots || frameSnapshots.length === 0) return detectedState;

        // 先頭フレームの最初の空でない行のマーカー / the marker of the first non-empty line in the first frame
        var firstSnapshot = frameSnapshots[0];
        var markerText = null;
        for (var lineIndex = 0; lineIndex < firstSnapshot.originalLines.length; lineIndex++) {
            var line = firstSnapshot.originalLines[lineIndex];
            if (!/\S/.test(line)) continue;
            markerText = line.substring(0, firstSnapshot.markerLengths[lineIndex]).replace(/[\t 　]/g, "");
            break;
        }
        if (!markerText) return detectedState; // マーカーなし・空のフレームは既定 / no marker → default

        // 丸数字 / circled
        if (/^[①-⑳]$/.test(markerText)) { detectedState.type = "numbered"; detectedState.numberStyle = "circledWhite"; detectedState.delimiterIndex = 0; return detectedState; }
        if (/^(?:[❶-❿]|[⓫-⓴])$/.test(markerText)) { detectedState.type = "numbered"; detectedState.numberStyle = "circledBlack"; detectedState.delimiterIndex = 0; return detectedState; }

        // 数字 / ABC（abc は廃止したので ABC として続きを編集する）/ number / ABC (lowercase was dropped; continue as ABC)
        var numberedMatch = markerText.match(/^([A-Za-z]|\d+)([.:：|]?)$/);
        if (numberedMatch) {
            detectedState.type = "numbered";
            detectedState.numberStyle = /^\d+$/.test(numberedMatch[1]) ? "number" : "upperAlpha";
            detectedState.delimiterIndex = findDelimiterIndex(numberedMatch[2]);
            return detectedState;
        }

        // 箇条書き記号 / bullet glyph
        for (var i = 0; i < BULLET_SYMBOLS.length; i++) {
            if (markerText === BULLET_SYMBOLS[i].mark) {
                detectedState.type = "bullet";
                detectedState.bulletIndex = i;
                return detectedState;
            }
        }

        return detectedState; // 未検出は既定（箇条書き・先頭記号）/ undetected → default (bullet, first glyph)
    }

    // =========================================
    // ダイアログの部品 / Dialog parts
    // =========================================
    // パネルごとに組み立てて部品を返す（動きの配線は showDialog() が行う）
    // Each builder lays out one panel and returns its controls; showDialog() wires up the behavior

    /**
     * ポイント値を単位の値へ換算し、小数第1位で丸める
     * @param {number} valuePt - ポイント値
     * @param {{pointsPerUnit: number}} unit - getUnitInfo() の戻り値
     * @returns {number} 単位の値
     */
    function roundedUnitValue(valuePt, unit) {
        return Math.round(ptToUnit(valuePt, unit) * 10) / 10;
    }

    /**
     * ラジオボタンの配列から、選択されているものの位置を返す
     * @param {Array<RadioButton>} radios - 対象のラジオボタン
     * @returns {number} 選択位置（未選択なら0）
     */
    function selectedIndexOf(radios) {
        for (var i = 0; i < radios.length; i++) {
            if (radios[i].value) return i;
        }
        return 0;
    }

    /**
     * ラジオボタンの配列から、指定位置だけを選択状態にする
     * @param {Array<RadioButton>} radios - 対象のラジオボタン
     * @param {number} index - 選択する位置
     * @returns {void}
     */
    function selectRadioAt(radios, index) {
        if (index == null || index < 0 || index >= radios.length) return;
        for (var i = 0; i < radios.length; i++) radios[i].value = (i === index);
    }

    /**
     * 配列の中で値が最初に現れる位置を返す（ExtendScript の Array には indexOf が無い）
     * @param {Array} candidates - 対象の配列
     * @param {*} value - 探す値
     * @returns {number} 位置（無ければ -1）
     */
    function indexInArray(candidates, value) {
        for (var i = 0; i < candidates.length; i++) {
            if (candidates[i] === value) return i;
        }
        return -1;
    }

    /**
     * ラジオボタンの配列のうち、指定したものだけを選択状態にする（別々のグループにあるラジオの排他用）
     * @param {Array<RadioButton>} radios - 対象のラジオボタン
     * @param {RadioButton} selectedRadio - 選択状態にするラジオボタン
     * @returns {void}
     */
    function selectOnlyRadio(radios, selectedRadio) {
        for (var i = 0; i < radios.length; i++) radios[i].value = (radios[i] === selectedRadio);
    }

    /**
     * 本文中の最初の数値を取り出す（小数・マイナス可）
     * @param {string} text - 対象の本文
     * @returns {number|null} 見つかった数値（なければ null）
     */
    function extractFirstNumber(text) {
        var numberMatch = String(text).match(/-?\d+(?:\.\d+)?/);
        return numberMatch ? parseFloat(numberMatch[0]) : null;
    }

    /**
     * リストの種類パネルを追加する（ラジオは横並びで中央）
     * @param {Group} parent - 追加先
     * @returns {{panel: Panel, bulletRadio: RadioButton, numberedRadio: RadioButton, noneRadio: RadioButton}} 部品
     */
    function addListTypePanel(parent) {
        var listTypePanel = addPanel(parent, getLabel('panel.listType'), DENSE_SPACING);
        var listTypeRow = listTypePanel.add("group");
        setupRow(listTypeRow, "center", COLUMN_SPACING);
        var bulletRadio = listTypeRow.add("radiobutton", undefined, getLabel('radio.bullet'));
        var numberedRadio = listTypeRow.add("radiobutton", undefined, getLabel('radio.numbered'));
        var noneRadio = listTypeRow.add("radiobutton", undefined, getLabel('radio.none'));
        bulletRadio.value = true;
        return { panel: listTypePanel, bulletRadio: bulletRadio, numberedRadio: numberedRadio, noneRadio: noneRadio };
    }

    /**
     * 箇条書き記号パネルを追加する（記号の候補をラジオで縦に並べる）
     * @param {Group} parent - 追加先
     * @returns {{panel: Panel, radios: RadioButton[]}} 部品（radios は BULLET_SYMBOLS の順）
     */
    function addBulletStylePanel(parent) {
        var bulletStylePanel = addPanel(parent, getLabel('panel.bulletStyle'), DENSE_SPACING);
        var bulletRadios = [];
        for (var symbolIndex = 0; symbolIndex < BULLET_SYMBOLS.length; symbolIndex++) {
            bulletRadios.push(bulletStylePanel.add("radiobutton", undefined, BULLET_SYMBOLS[symbolIndex].mark));
        }
        bulletRadios[0].value = true;
        return { panel: bulletStylePanel, radios: bulletRadios };
    }

    /**
     * 番号スタイルパネルを追加する（数字＋ゼロ埋め、丸数字、ABC、開始番号、フレームごとにリセット）
     * 「数字」は別の行にあるので、番号スタイルのラジオの排他は呼び出し側で管理する
     * @param {Group} parent - 追加先
     * @returns {object} 部品（numberRadio / zeroPadCheckbox / circledWhiteRadio / circledBlackRadio / upperAlphaRadio / startNumberInput / resetPerFrameCheckbox）
     */
    function addNumberStylePanel(parent) {
        var numberStylePanel = addPanel(parent, getLabel('panel.numberStyle'), DENSE_SPACING);
        numberStylePanel.alignChildren = ["left", "top"];

        // 「数字」とゼロ埋めを横並び（ゼロ埋めは数字スタイルのみ有効）/ "Numbers" + zero padding in a row (zero pad only for the numbers style)
        var numberStyleNumberRow = numberStylePanel.add("group");
        setupRow(numberStyleNumberRow, "left", DENSE_SPACING);
        var numberRadio = numberStyleNumberRow.add("radiobutton", undefined, getLabel('radio.numberStyleNumber'));
        var zeroPadCheckbox = numberStyleNumberRow.add("checkbox", undefined, getLabel('checkbox.zeroPad'));

        var circledWhiteRadio = numberStylePanel.add("radiobutton", undefined, getLabel('radio.circledWhite'));
        var circledBlackRadio = numberStylePanel.add("radiobutton", undefined, getLabel('radio.circledBlack'));
        var upperAlphaRadio = numberStylePanel.add("radiobutton", undefined, getLabel('radio.upperAlpha'));
        numberRadio.value = true;

        // 開始番号 / Start number
        var startNumberRow = numberStylePanel.add("group");
        setupRow(startNumberRow, "left", DENSE_SPACING);
        startNumberRow.add("statictext", undefined, labelText('fieldLabel.startNumber'));
        var startNumberInput = addSteppedInput(startNumberRow, String(START_NUMBER), true);
        startNumberInput.characters = 3;

        // フレームごとにリセット（複数フレーム時、各フレームで開始番号から振り直す）/ Restart numbering at each frame (multi-frame)
        var resetPerFrameCheckbox = numberStylePanel.add("checkbox", undefined, getLabel('checkbox.resetPerFrame'));

        return {
            panel: numberStylePanel,
            numberRadio: numberRadio,
            zeroPadCheckbox: zeroPadCheckbox,
            circledWhiteRadio: circledWhiteRadio,
            circledBlackRadio: circledBlackRadio,
            upperAlphaRadio: upperAlphaRadio,
            startNumberInput: startNumberInput,
            resetPerFrameCheckbox: resetPerFrameCheckbox
        };
    }

    /**
     * 区切り文字パネルを追加する（DELIMITERS をラジオで横に並べる。既定は「.」）
     * @param {Group} parent - 追加先
     * @returns {{panel: Panel, radios: RadioButton[]}} 部品（radios は DELIMITERS の順）
     */
    function addDelimiterPanel(parent) {
        var delimiterPanel = addPanel(parent, getLabel('panel.delimiter'), DENSE_SPACING);
        delimiterPanel.alignChildren = ["left", "top"];
        var delimiterRow = delimiterPanel.add("group");
        setupRow(delimiterRow, "left", DENSE_SPACING);
        var delimiterRadios = [];
        for (var delimiterIndex = 0; delimiterIndex < DELIMITERS.length; delimiterIndex++) {
            var delimiterLabel = (DELIMITERS[delimiterIndex] === "") ? getLabel('radio.delimiterNone') : DELIMITERS[delimiterIndex];
            delimiterRadios.push(delimiterRow.add("radiobutton", undefined, delimiterLabel));
        }
        delimiterRadios[1].value = true; // 既定は「.」 / default "."
        return { panel: delimiterPanel, radios: delimiterRadios };
    }

    /**
     * 位置（タブストップ）パネルを追加する。縦1列で、マーカー位置と揃え方の下に本文位置
     * @param {Group} parent - 追加先
     * @param {string} tabStop1Text - マーカー位置の初期値
     * @param {string} tabStop2Text - 本文位置の初期値
     * @param {string} unitLabel - 単位の表示
     * @returns {object} 部品（tabStop1Field / tabAlignRow / alignLeftRadio / alignCenterRadio / alignRightRadio / tabStop2Field）
     */
    function addPositionPanel(parent, tabStop1Text, tabStop2Text, unitLabel) {
        var positionPanel = addPanel(parent, getLabel('panel.position'), COLUMN_SPACING);
        var tabStopColumn = positionPanel.add("group");
        setupColumn(tabStopColumn, DENSE_SPACING);
        tabStopColumn.alignChildren = ["left", "top"];
        tabStopColumn.alignment = ["left", "top"];

        // 1つ目のタブストップ（数字／ABC の番号の位置）/ 1st tab stop (number column for number / ABC)
        var tabStop1Field = addFieldRow(tabStopColumn, labelText('fieldLabel.tabStop1'), tabStop1Text, POSITION_LABEL_WIDTH, unitLabel);

        // 1つ目のタブストップの揃え種類（左／中央／右）/ Alignment type of the 1st tab stop (left/center/right)
        var tabAlignRow = tabStopColumn.add("group");
        setupRow(tabAlignRow, "left", DENSE_SPACING);
        tabAlignRow.margins = [POSITION_LABEL_WIDTH + PANEL_SPACING, 0, 0, 0]; // 入力欄の列にそろえる / line up with the input column
        var alignLeftRadio = tabAlignRow.add("radiobutton", undefined, getLabel('radio.tabAlignLeft'));
        var alignCenterRadio = tabAlignRow.add("radiobutton", undefined, getLabel('radio.tabAlignCenter'));
        var alignRightRadio = tabAlignRow.add("radiobutton", undefined, getLabel('radio.tabAlignRight'));
        alignRightRadio.value = true; // 既定は右揃え（番号付きリストの番号位置）/ default right (number column for numbered)

        // 2つ目のタブストップ（本文の位置）/ 2nd tab stop (text column)
        var tabStop2Field = addFieldRow(tabStopColumn, labelText('fieldLabel.tabStop2'), tabStop2Text, POSITION_LABEL_WIDTH, unitLabel);
        tabStop2Field.row.margins = [0, 5, 0, 0]; // 揃え種類との間に上マージン / top margin from the alignment radios

        return {
            panel: positionPanel,
            tabStop1Field: tabStop1Field,
            tabAlignRow: tabAlignRow,
            alignLeftRadio: alignLeftRadio,
            alignCenterRadio: alignCenterRadio,
            alignRightRadio: alignRightRadio,
            tabStop2Field: tabStop2Field
        };
    }

    /**
     * 並べ替えボタンを1つ追加する
     * @param {Group} parent - 追加先の行グループ
     * @param {string} labelString - ボタンのラベル
     * @param {number} width - ボタンの幅
     * @returns {Button} 追加したボタン
     */
    function addReorderButton(parent, labelString, width) {
        var reorderButton = parent.add("button", undefined, labelString);
        reorderButton.preferredSize = [width, REORDER_BUTTON_HEIGHT];
        return reorderButton;
    }

    /**
     * 行の並べ替えパネルを追加する（左=行番号・右=マーカーを除いた本文の一覧と、並べ替えのボタン）
     * @param {Group} parent - 追加先
     * @returns {object} 部品（lineList と各ボタン）
     */
    function addReorderPanel(parent) {
        // 並べ替えボタンを一覧の直下に置くため間隔は0 / spacing 0 so the reorder buttons sit flush under the list
        var reorderPanel = addPanel(parent, getLabel('panel.reorderLines'), 0);

        // 列幅の合計を一覧の幅に合わせて2列目を端まで使う。複数行を選んで一括移動できる
        // Column widths sum to the list width so column 2 fills to the edge; several rows can be moved together
        var lineList = reorderPanel.add("listbox", undefined, [], {
            numberOfColumns: 2,
            showHeaders: true,
            multiselect: true,
            columnTitles: [getLabel('listColumn.number'), getLabel('listColumn.text')],
            columnWidths: [LINE_LIST_NUMBER_COLUMN_WIDTH, LINE_LIST_SIZE[0] - LINE_LIST_NUMBER_COLUMN_WIDTH]
        });
        lineList.preferredSize = LINE_LIST_SIZE;
        // 一覧の文字サイズを大きめに / enlarge the list font
        var lineListFont = lineList.graphics.font;
        lineList.graphics.font = ScriptUI.newFont(lineListFont.name, lineListFont.style, LINE_LIST_FONT_SIZE);

        /* 並べ替え行（先頭へ/上へ/下へ/末尾へ）/ Reorder row (top/up/down/bottom) */
        var moveButtonRow = reorderPanel.add("group");
        setupRow(moveButtonRow, "fill", 4);
        moveButtonRow.margins = [0, 10, 0, 0]; // 一覧との間に上マージン / top margin from the list

        var moveTopButton = addReorderButton(moveButtonRow, getLabel('button.moveTop'), 52);
        var moveUpButton = addReorderButton(moveButtonRow, getLabel('button.moveUp'), 46);
        var moveDownButton = addReorderButton(moveButtonRow, getLabel('button.moveDown'), 46);
        var moveBottomButton = addReorderButton(moveButtonRow, getLabel('button.moveBottom'), 52);

        // 名前順・数値順は次の行に / "By name" / "By number" go on the next row
        var sortButtonRow = reorderPanel.add("group");
        setupRow(sortButtonRow, "fill", 4);
        sortButtonRow.margins = [0, 5, 0, 0]; // 上にマージン / top margin

        return {
            panel: reorderPanel,
            lineList: lineList,
            moveTopButton: moveTopButton,
            moveUpButton: moveUpButton,
            moveDownButton: moveDownButton,
            moveBottomButton: moveBottomButton,
            sortByNameButton: addReorderButton(sortButtonRow, getLabel('button.sortByName'), 70),
            sortByValueButton: addReorderButton(sortButtonRow, getLabel('button.sortByValue'), 70),
            sortByValueDescButton: addReorderButton(sortButtonRow, getLabel('button.sortByValueDesc'), 100)
        };
    }

    /**
     * ラベル＋カラースウォッチのひと組を行へ追加する（スウォッチのクリックで Illustrator 標準のカラーピッカー）
     * @param {Group} row - 追加先の行
     * @param {string} labelString - ラベル文字列
     * @param {CMYKColor|RGBColor|GrayColor} initColor - 初期カラー
     * @param {number|undefined} labelWidth - ラベルの幅（指定すると右揃え。undefined は内容にフィット）
     * @param {function(): void} onColorChange - 色が変わったときの処理
     * @returns {{label: StaticText, swatch: Group}} 生成した部品
     */
    function addColorField(row, labelString, initColor, labelWidth, onColorChange) {
        var colorFieldGroup = row.add("group");
        setupRow(colorFieldGroup, "left", DENSE_SPACING);
        var colorLabel = addFieldLabel(colorFieldGroup, labelString, labelWidth);
        var colorSwatch = createColorSwatch(colorFieldGroup, initColor, SWATCH_SIZE);
        colorSwatch.addEventListener("click", function () {
            /* OK なら選んだ色（ドキュメントのカラーモードの型）、キャンセルなら渡した色が返る
               OK returns the picked color in the document's color model, Cancel returns the given color */
            var pickedColor = app.showColorPicker(colorSwatch._aiColor);
            if (aiColorToPickerString(pickedColor) === aiColorToPickerString(colorSwatch._aiColor)) return;
            colorSwatch._aiColor = pickedColor;
            redrawCustomDrawnControl(colorSwatch);
            onColorChange();
        });
        return { label: colorLabel, swatch: colorSwatch };
    }

    /**
     * マーカーの書式パネルを追加する（フォント・スタイル・和文フォントのみ・比率・ベースライン・カラー）
     * @param {Group} parent - 追加先
     * @param {Array<TextFrame>} textFrames - 対象のテキストフレーム（初期値の元）
     * @param {string} unitLabel - ベースラインの単位の表示
     * @param {function(): void} onColorChange - カラーが変わったときの処理
     * @returns {object} 部品（fontLabel / fontFamilyDropdown / fontStyleLabel / fontStyleDropdown / jpOnlyCheckbox / scaleField / baselineField / markerColorField / delimiterColorField）
     */
    function addMarkerFormatPanel(parent, textFrames, unitLabel, onColorChange) {
        var markerFormatPanel = addPanel(parent, getLabel('panel.markerFormat'), DENSE_SPACING);

        // フォントファミリー・スタイル（ポップアップ）/ Font family and style (popups)
        var fontRow = markerFormatPanel.add("group");
        setupRow(fontRow);
        var fontLabel = addFieldLabel(fontRow, labelText('fieldLabel.font'), FIELD_LABEL_WIDTH);
        var fontFamilyDropdown = fontRow.add("dropdownlist", undefined, []);
        fontFamilyDropdown.preferredSize.width = FONT_DROPDOWN_WIDTH;

        var fontStyleRow = markerFormatPanel.add("group");
        setupRow(fontStyleRow);
        var fontStyleLabel = addFieldLabel(fontStyleRow, labelText('fieldLabel.fontStyle'), FIELD_LABEL_WIDTH);
        var fontStyleDropdown = fontStyleRow.add("dropdownlist", undefined, []);
        fontStyleDropdown.preferredSize.width = FONT_DROPDOWN_WIDTH;

        // 和文フォントのみ / Japanese fonts only
        var jpOnlyRow = markerFormatPanel.add("group");
        setupRow(jpOnlyRow);
        jpOnlyRow.add("statictext", undefined, "").preferredSize.width = FIELD_LABEL_WIDTH; // ラベル列に合わせるスペーサー / spacer to align with the label column
        var jpOnlyCheckbox = jpOnlyRow.add("checkbox", undefined, getLabel('checkbox.jpOnly'));

        var baseFontName = getBaseFontName(textFrames);
        populateFontFamilyDropdown(fontFamilyDropdown, baseFontName, jpOnlyCheckbox.value);
        populateFontStyleDropdown(fontStyleDropdown, fontFamilyDropdown.selection, baseFontName);

        // 比率（水平・垂直を同率で適用, %）とベースラインシフト / Scale (applied equally to H and V, %) and baseline shift
        var scaleField = addFieldRow(markerFormatPanel, labelText('fieldLabel.scale'), "120", FIELD_LABEL_WIDTH, "%");
        var baselineField = addFieldRow(markerFormatPanel, labelText('fieldLabel.baselineShift'), "0", FIELD_LABEL_WIDTH, unitLabel);

        // 記号・番号と区切り文字のカラーを横並びに。先頭のラベルは比率・ベースラインとラベル列をそろえる
        // Marker/number and delimiter colors side by side; the first label shares the label column with scale and baseline
        var baseFillColor = getBaseFillColor(textFrames);
        var colorRow = markerFormatPanel.add("group");
        setupRow(colorRow, "left", COLUMN_SPACING);
        var markerColorField = addColorField(colorRow, labelText('fieldLabel.markerColor'), baseFillColor, FIELD_LABEL_WIDTH, onColorChange);
        var delimiterColorField = addColorField(colorRow, labelText('fieldLabel.delimiterColor'), baseFillColor, undefined, onColorChange);

        return {
            panel: markerFormatPanel,
            fontLabel: fontLabel,
            fontFamilyDropdown: fontFamilyDropdown,
            fontStyleLabel: fontStyleLabel,
            fontStyleDropdown: fontStyleDropdown,
            jpOnlyCheckbox: jpOnlyCheckbox,
            scaleField: scaleField,
            baselineField: baselineField,
            markerColorField: markerColorField,
            delimiterColorField: delimiterColorField
        };
    }

    /**
     * 段落設定パネルを追加する（行送り・段落前後のアキ・行揃え・折り返し位置・インデント）
     * 行送り・段落前後のアキの初期値は選択テキストの現在値（開いただけで既存の値を上書きしないように）
     * @param {Group} parent - 追加先
     * @param {Array<TextFrame>} textFrames - 対象のテキストフレーム（初期値の元）
     * @param {{label: string, pointsPerUnit: number}} textUnit - 文字の単位
     * @returns {object} 部品（leadingField / spaceBeforeField / spaceAfterField / justifyRow / justifyLabel / justifyButtons / justifyState / hangingCheckbox / leftIndentField）
     */
    function addParagraphPanel(parent, textFrames, textUnit) {
        var paragraphPanel = addPanel(parent, getLabel('panel.paragraph'), DENSE_SPACING);

        /**
         * 選択テキストの現在値を入力欄の文字列にする（読めなければ空欄＝変更しない）
         * @param {string} attributeGroup - "characterAttributes" または "paragraphAttributes"
         * @param {string} attributeName - 属性名
         * @returns {string} 入力欄の初期値
         */
        function currentValueText(attributeGroup, attributeName) {
            var valuePt = readFirstFrameNumber(textFrames, attributeGroup, attributeName);
            return (valuePt != null) ? String(roundedUnitValue(valuePt, textUnit)) : "";
        }

        var leadingField = addFieldRow(paragraphPanel, labelText('fieldLabel.leading'), currentValueText("characterAttributes", "leading"), PARAGRAPH_LABEL_WIDTH, textUnit.label);
        var spaceBeforeField = addFieldRow(paragraphPanel, labelText('fieldLabel.spaceBefore'), currentValueText("paragraphAttributes", "spaceBefore"), PARAGRAPH_LABEL_WIDTH, textUnit.label);
        var spaceAfterField = addFieldRow(paragraphPanel, labelText('fieldLabel.spaceAfter'), currentValueText("paragraphAttributes", "spaceAfter"), PARAGRAPH_LABEL_WIDTH, textUnit.label);

        // 行揃え（アイコンボタン）。既定はテキストの種類から決める / Justification (icon buttons); the default comes from the text kind
        var justifyRow = paragraphPanel.add("group");
        setupRow(justifyRow, "left", DENSE_SPACING);
        var justifyLabel = addFieldLabel(justifyRow, labelText('fieldLabel.justify'), PARAGRAPH_LABEL_WIDTH);
        var justifyButtonRow = justifyRow.add("group");
        setupRow(justifyButtonRow, "left", 2);

        // 選択中のIDとUIの明暗を共有する（onDraw のクロージャから参照）/ Shared active id + theme, read by the onDraw closures
        var justifyState = { activeId: defaultJustifyId(textFrames), isLight: !isDarkUI() };
        var justifyButtons = [];
        for (var justifyIndex = 0; justifyIndex < JUSTIFY_OPTIONS.length; justifyIndex++) {
            var justifyButton = justifyButtonRow.add("button", undefined, "");
            justifyButton.justifyId = JUSTIFY_OPTIONS[justifyIndex].id;
            justifyButton.helpTip = getLabel(JUSTIFY_OPTIONS[justifyIndex].labelKey);
            justifyButton.preferredSize = [JUSTIFY_BUTTON_SIZE, JUSTIFY_BUTTON_SIZE];
            justifyButton.minimumSize = [JUSTIFY_BUTTON_SIZE, JUSTIFY_BUTTON_SIZE];
            justifyButton.maximumSize = [JUSTIFY_BUTTON_SIZE, JUSTIFY_BUTTON_SIZE];
            justifyButton.onDraw = function () { drawJustifyIcon(this, this.justifyId === justifyState.activeId, justifyState.isLight); };
            justifyButtons.push(justifyButton);
        }

        // ハンギング対応（チェック時のみ左/1行目インデントを適用）。チェックボックスは他のラベルと同じ左位置に
        // Hanging indent (left/first-line indents apply only when checked); the checkbox sits at the label column
        var hangingRow = paragraphPanel.add("group");
        setupRow(hangingRow, "left", DENSE_SPACING);
        hangingRow.margins = [0, 12, 0, 0]; // 上に余白 / top margin
        var hangingCheckbox = hangingRow.add("checkbox", undefined, getLabel('checkbox.hanging'));
        hangingCheckbox.value = true; // 折り返し位置をそろえた状態を既定にする / aligned wrapped lines by default

        // 左インデント（1行目インデントはUIを持たず、内部で左インデントの正負を反転して適用）
        // Left indent (first-line indent has no UI; it's the negated left indent, computed internally)
        var leftIndentField = addFieldRow(paragraphPanel, labelText('fieldLabel.leftIndent'), "0", PARAGRAPH_LABEL_WIDTH, textUnit.label);

        return {
            panel: paragraphPanel,
            leadingField: leadingField,
            spaceBeforeField: spaceBeforeField,
            spaceAfterField: spaceAfterField,
            justifyRow: justifyRow,
            justifyLabel: justifyLabel,
            justifyButtons: justifyButtons,
            justifyState: justifyState,
            hangingCheckbox: hangingCheckbox,
            leftIndentField: leftIndentField
        };
    }

    // =========================================
    // ダイアログ / Dialog
    // =========================================

    /**
     * ダイアログを表示し、プレビューと確定適用を行う
     * @param {Array<TextFrame>} targetSelection - 対象のテキストフレーム配列（上→下、左→右の順）
     * @returns {boolean} OK で確定したら true
     */
    function showDialog(targetSelection) {
        // プレビュー前の状態を保存（キャンセル時の復元用の原本と、記号を外した本文＝並べ替えの作業領域を別々に持つ）
        // Snapshot the pre-preview state (an untouched original for Cancel, plus the marker-free body used as the reorder work area)
        var frameSnapshots = captureFrameSnapshots(targetSelection);

        // リセット済みか（ハンギングOFFでもインデントを0として適用する）/ Whether Reset was pressed (apply zero indents even with hanging off)
        var indentsCleared = false;

        // セッション設定の復元中か（値の代入で走るハンドラーに邪魔をさせない）
        // Whether a saved session is being restored (assigning values fires handlers that would interfere)
        var restoringSession = false;

        // プレビューの遅延実行 / Deferred preview
        // 入力のたびに再適用すると画面がちらつくため、入力が落ち着くまでまとめる
        // Reapplying on every keystroke makes the canvas flicker, so updates are coalesced until input settles
        var PREVIEW_TASK_KEY = "__addBulletsAndNumbersPreview";
        var PREVIEW_TASK_CALL = "if ($.global." + PREVIEW_TASK_KEY + ") $.global." + PREVIEW_TASK_KEY + "();";
        var previewTaskId = null;

        // 予約したタスクはグローバルスコープで評価されるため、呼び出し口を $.global に置く
        // A scheduled task is evaluated in the global scope, so the entry point lives on $.global
        $.global[PREVIEW_TASK_KEY] = function () {
            previewTaskId = null;
            updatePreview();
        };

        // 表示単位（text/units）と基準文字サイズ / Display unit (text/units) and base font size
        var textUnit = getUnitInfo("text/units");
        var baseFontSize = getBaseFontSize(targetSelection);

        /**
         * ポイント値を表示単位へ換算し、小数第1位で丸める
         * @param {number} valuePt - ポイント値
         * @returns {number} 表示単位での値
         */
        function toRoundedTextUnit(valuePt) {
            return roundedUnitValue(valuePt, textUnit);
        }

        /**
         * 選択中の箇条書き記号の定義を取得する
         * @returns {{mark: string, scale: number, bodyRatio: number}} BULLET_SYMBOLS の要素
         */
        function selectedBulletSymbol() {
            return BULLET_SYMBOLS[selectedIndexOf(bulletRadios)];
        }

        /**
         * 選択中の箇条書き記号の本文タブストップ倍率を取得する（•/- は0.8など）
         * @returns {number} 本文タブストップの倍率（bodyRatio 未指定は TAB_STOP_RATIO_1）
         */
        function selectedBulletBodyRatio() {
            var symbol = selectedBulletSymbol();
            return (symbol.bodyRatio != null) ? symbol.bodyRatio : TAB_STOP_RATIO_1;
        }

        /**
         * 種類ごとの既定タブストップ（pt）を求める
         * 数字はマーカー×1.5・本文×2.0、ABC はマーカー×1.0・本文×2.0、
         * 箇条書きの本文は記号ごとの bodyRatio（既定×1.2、•/-=0.8）、丸数字・なしは×1.2
         * @param {string} type - "numbered" / "alpha" / "bullet" / "circled" / "none"
         * @returns {{stop1Pt: number, stop2Pt: number}} マーカー位置と本文位置（pt）
         */
        function defaultStopsForType(type) {
            if (type === "numbered") return { stop1Pt: baseFontSize * NUMBERED_TAB_STOP_RATIO_1, stop2Pt: baseFontSize * NUMBERED_TAB_STOP_RATIO_2 };
            if (type === "alpha") return { stop1Pt: baseFontSize * ALPHA_TAB_STOP_RATIO_1, stop2Pt: baseFontSize * NUMBERED_TAB_STOP_RATIO_2 };
            if (type === "bullet") return { stop1Pt: baseFontSize * TAB_STOP_RATIO_1, stop2Pt: baseFontSize * selectedBulletBodyRatio() };
            // 丸数字・なし（1ストップ）/ circled, none (single stop)
            return { stop1Pt: baseFontSize * TAB_STOP_RATIO_1, stop2Pt: baseFontSize * TAB_STOP_RATIO_1 };
        }

        var dialog = new Window('dialog', getLabel('dialog.title'));
        setupWindow(dialog);

        /* 上段: 2カラム（左: 設定 / 右: 行の並べ替え）/ Top: two columns (left: settings / right: reorder lines) */
        var topRow = dialog.add("group");
        topRow.orientation = "row";
        topRow.alignChildren = ["fill", "fill"];
        topRow.spacing = COLUMN_SPACING;

        /* 左カラム / Left column */
        var topLeftCol = topRow.add("group");
        setupColumn(topLeftCol);

        var listTypeUI = addListTypePanel(topLeftCol);
        var rbBullet = listTypeUI.bulletRadio;
        var rbNumbered = listTypeUI.numberedRadio;
        var rbNone = listTypeUI.noneRadio;
        var listTypeRadios = [rbBullet, rbNumbered, rbNone]; // LIST_TYPE_IDS と同じ順 / same order as LIST_TYPE_IDS

        /* 記号／番号の種類／区切り文字の3カラム / Symbol / number style / delimiter (three columns) */
        var markerStyleRow = topLeftCol.add("group");
        markerStyleRow.orientation = "row";
        markerStyleRow.alignChildren = ["fill", "top"];
        markerStyleRow.spacing = COLUMN_SPACING;

        var bulletStyleUI = addBulletStylePanel(markerStyleRow);
        var bulletStylePanel = bulletStyleUI.panel;
        var bulletRadios = bulletStyleUI.radios;

        /* 番号スタイル＋区切り文字を縦に並べるカラム / Column stacking number style + delimiter vertically */
        var numberStyleColumn = markerStyleRow.add("group");
        setupColumn(numberStyleColumn, DENSE_SPACING);

        var numberStyleUI = addNumberStylePanel(numberStyleColumn);
        var numberStylePanel = numberStyleUI.panel;
        var rbStyleNumber = numberStyleUI.numberRadio;
        var chkZeroPad = numberStyleUI.zeroPadCheckbox;
        var rbStyleCircledWhite = numberStyleUI.circledWhiteRadio;
        var rbStyleCircledBlack = numberStyleUI.circledBlackRadio;
        var rbStyleUpperAlpha = numberStyleUI.upperAlphaRadio;
        var inputStartNumber = numberStyleUI.startNumberInput;
        var chkResetPerFrame = numberStyleUI.resetPerFrameCheckbox;

        // 「数字」を別グループ（行）へ移したため、ラジオの排他は手動で管理 / "Numbers" is in its own row, so manage radio exclusivity manually
        var numberStyleRadios = [rbStyleNumber, rbStyleCircledWhite, rbStyleCircledBlack, rbStyleUpperAlpha];
        var numberStyleIds = ["number", "circledWhite", "circledBlack", "upperAlpha"]; // 上の並びと対応 / matches the order above

        var delimiterUI = addDelimiterPanel(numberStyleColumn);
        var delimiterPanel = delimiterUI.panel;
        var delimiterRadios = delimiterUI.radios;

        // 初期は箇条書きの既定値（記号のラジオを作ったあとに求める）/ Initial stops are the bullet defaults (computed once the glyph radios exist)
        var initialStops = defaultStopsForType("bullet");
        var positionUI = addPositionPanel(topLeftCol, String(toRoundedTextUnit(initialStops.stop1Pt)), String(toRoundedTextUnit(initialStops.stop2Pt)), textUnit.label);
        var positionPanel = positionUI.panel;
        var tabStopRow1 = positionUI.tabStop1Field.row;
        var tabStopLabel1 = positionUI.tabStop1Field.label;
        var inputTabStop1 = positionUI.tabStop1Field.input;
        var tabAlignRow = positionUI.tabAlignRow;
        var rbAlignLeft = positionUI.alignLeftRadio;
        var rbAlignCenter = positionUI.alignCenterRadio;
        var rbAlignRight = positionUI.alignRightRadio;
        var tabAlignRadios = [rbAlignLeft, rbAlignCenter, rbAlignRight];
        var tabAlignIds = ["left", "center", "right"]; // 上の並びと対応 / matches the order above
        var tabStopRow2 = positionUI.tabStop2Field.row;
        var tabStopLabel2 = positionUI.tabStop2Field.label;
        var inputTabStop2 = positionUI.tabStop2Field.input;

        /* 上段右カラム: 行の並べ替え / Top-right column: reorder lines */
        var topRightCol = topRow.add("group");
        setupColumn(topRightCol, 0);
        topRightCol.margins = 0;

        var reorderUI = addReorderPanel(topRightCol);
        var lineListBox = reorderUI.lineList;
        var btnMoveTop = reorderUI.moveTopButton;
        var btnMoveUp = reorderUI.moveUpButton;
        var btnMoveDown = reorderUI.moveDownButton;
        var btnMoveBottom = reorderUI.moveBottomButton;
        var btnSortByName = reorderUI.sortByNameButton;
        var btnSortByValue = reorderUI.sortByValueButton;
        var btnSortByValueDesc = reorderUI.sortByValueDescButton;

        /* ===== 2行目: 左=記号や番号の書式 / 右=段落の書式 / Row 2: left = symbol/number format, right = paragraph format ===== */
        var bottomRow = dialog.add("group");
        bottomRow.orientation = "row";
        bottomRow.alignChildren = ["fill", "top"];
        bottomRow.spacing = COLUMN_SPACING;

        /* 下段左カラム / Bottom-left column */
        var bottomLeftCol = bottomRow.add("group");
        setupColumn(bottomLeftCol);

        // カラーを変えたらプレビューする / preview after a color change
        var markerFormatUI = addMarkerFormatPanel(bottomLeftCol, targetSelection, textUnit.label, function () { updatePreview(); });
        var markerFormatPanel = markerFormatUI.panel;
        var fontLabel = markerFormatUI.fontLabel;
        var fontFamilyDropdown = markerFormatUI.fontFamilyDropdown;
        var fontStyleLabel = markerFormatUI.fontStyleLabel;
        var fontStyleDropdown = markerFormatUI.fontStyleDropdown;
        var chkJPOnly = markerFormatUI.jpOnlyCheckbox;
        var scaleLabel = markerFormatUI.scaleField.label;
        var inputScale = markerFormatUI.scaleField.input;
        var baselineLabel = markerFormatUI.baselineField.label;
        var inputBaseline = markerFormatUI.baselineField.input;
        var markerColorUI = markerFormatUI.markerColorField;
        var delimiterColorUI = markerFormatUI.delimiterColorField;
        var markerColorSwatch = markerColorUI.swatch;       // 記号／番号のカラー / marker-number color
        var delimiterColorSwatch = delimiterColorUI.swatch; // 区切り文字のカラー / delimiter color

        /* 下段右カラム / Bottom-right column */
        var bottomRightCol = bottomRow.add("group");
        setupColumn(bottomRightCol);

        var paragraphUI = addParagraphPanel(bottomRightCol, targetSelection, textUnit);
        var leadingLabel = paragraphUI.leadingField.label;
        var inputLeading = paragraphUI.leadingField.input;
        var spaceBeforeLabel = paragraphUI.spaceBeforeField.label;
        var inputSpaceBefore = paragraphUI.spaceBeforeField.input;
        var spaceAfterLabel = paragraphUI.spaceAfterField.label;
        var inputSpaceAfter = paragraphUI.spaceAfterField.input;
        var justifyRow = paragraphUI.justifyRow;
        var justifyLabel = paragraphUI.justifyLabel;
        var justifyButtons = paragraphUI.justifyButtons;
        var justifyState = paragraphUI.justifyState;
        var chkHanging = paragraphUI.hangingCheckbox;
        var leftIndentLabel = paragraphUI.leftIndentField.label;
        var inputLeftIndent = paragraphUI.leftIndentField.input;

        /* ボタンエリア（左: 制御文字表示 / 中央: spacer / 右: Cancel → OK）/ Button area (left: show hidden / center: spacer / right: Cancel → OK) */
        var buttonRow = addButtonRow(dialog);

        // 左カラム / Left column
        var btnShowHidden = buttonRow.leftGroup.add("button", undefined, getLabel('button.showHidden'));
        var btnReset = buttonRow.leftGroup.add("button", undefined, getLabel('button.reset'));

        // 右カラム / Right column
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel('button.cancel'), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, "OK", { name: "ok" });

        /* 制御文字（隠し文字）の表示切り替え / Toggle hidden characters */
        btnShowHidden.onClick = function () {
            app.executeMenuCommand('showHiddenChar');
        };

        /* まとめてリセット / Reset everything listed */
        btnReset.onClick = function () { resetAllValues(); };

        /**
         * 現在選択されているリストの種類を取得する
         * @returns {string} "bullet" / "numbered" / "none"
         */
        function currentListType() {
            return LIST_TYPE_IDS[selectedIndexOf(listTypeRadios)];
        }

        /**
         * 現在選択されている箇条書き記号を取得する
         * @returns {string} 箇条書き記号
         */
        function currentBulletMark() {
            return selectedBulletSymbol().mark;
        }

        /**
         * 現在選択されている区切り文字を取得する
         * @returns {string} 区切り文字（「なし」は空文字）
         */
        function currentDelimiter() {
            for (var i = 0; i < delimiterRadios.length; i++) {
                if (delimiterRadios[i].value) return DELIMITERS[i];
            }
            return "";
        }

        /**
         * 現在選択されている番号スタイルを取得する
         * @returns {string} "number" / "circledWhite" / "circledBlack" / "upperAlpha"
         */
        function currentNumberStyle() {
            return numberStyleIds[selectedIndexOf(numberStyleRadios)];
        }

        /**
         * 開始番号を取得する（不正値・負値は START_NUMBER へフォールバック）
         * @returns {number} 開始番号
         */
        function currentStartNumber() {
            var value = parseInt(inputStartNumber.text, 10);
            return (isNaN(value) || value < 0) ? START_NUMBER : value;
        }

        /**
         * 付与される最大の番号を求める（丸数字の警告・ゼロ埋めの桁そろえ用）
         * @returns {number} 最大の番号
         */
        function largestNumberValue() {
            var count = chkResetPerFrame.value
                ? maxNumberedItemsPerFrame(frameSnapshots)   // フレームごとにリセット時は最大フレームの件数 / per-frame: the biggest frame's count
                : countNumberedItems(frameSnapshots);        // 継続時は総数 / continuous: total
            return currentStartNumber() + count - 1;
        }

        /**
         * パーセント入力欄の値を取得する（不正値・0以下は100へフォールバック）
         * @param {EditText} input - 対象の入力欄
         * @returns {number} パーセント値
         */
        function readPercent(input) {
            var value = parseFloat(input.text);
            return (isNaN(value) || value <= 0) ? 100 : value;
        }

        /**
         * マーカーの書式（フォント・比率・ベースラインシフト・カラー）を取得する
         * @returns {{fontName: string, horizontalScale: number, verticalScale: number, baselineShiftPt: number, fillColor: object, delimiterFillColor: object}} 書式
         */
        function currentMarkerFormat() {
            var fontName = getSelectedFontName(fontFamilyDropdown, fontStyleDropdown);

            var scale = readPercent(inputScale); // 水平・垂直に同率で適用 / applied equally to H and V

            var baselineShift = parseFloat(inputBaseline.text);
            if (isNaN(baselineShift)) baselineShift = 0;

            return {
                fontName: fontName,
                horizontalScale: scale,
                verticalScale: scale,
                baselineShiftPt: unitToPt(baselineShift, textUnit),
                fillColor: markerColorSwatch._aiColor,          // 記号／番号の塗り色 / marker-number fill color
                delimiterFillColor: delimiterColorSwatch._aiColor // 区切り文字の塗り色 / delimiter fill color
            };
        }

        /**
         * 段落の書式（行送り・段落前後のアキ・インデント）を取得する。空欄は null（＝変更しない）
         * @returns {{leadingPt: (number|null), spaceBeforePt: (number|null), spaceAfterPt: (number|null), leftIndentPt: (number|null), firstLineIndentPt: (number|null)}} 段落の書式
         */
        function currentParagraphFormat() {
            /**
             * 入力欄をポイント値として読む（空欄・不正値・負値は null）
             * @param {EditText} input - 対象の入力欄
             * @returns {number|null} ポイント値
             */
            function readOptionalPt(input) {
                if (!input.text || !/\S/.test(input.text)) return null; // 空欄は変更なし / blank = no change
                var value = parseFloat(input.text);
                if (isNaN(value) || value < 0) return null;
                return unitToPt(value, textUnit); // 表示単位→pt / display unit → pt
            }
            // ハンギングON時のみインデント適用。1行目インデントは左インデントの正負反転（UIなし・内部計算）
            // リセット後はハンギングOFFでも0を適用してインデントを消す
            // Indents apply only when hanging is on; first-line indent = negated left indent (no UI, computed internally).
            // After Reset, zero is applied even with hanging off so the indents are actually cleared.
            var leftIndentPt = chkHanging.value ? readOptionalPt(inputLeftIndent) : (indentsCleared ? 0 : null);
            var firstLineIndentPt = (leftIndentPt != null) ? -leftIndentPt : null;
            return {
                leadingPt: readOptionalPt(inputLeading),
                spaceBeforePt: readOptionalPt(inputSpaceBefore),
                spaceAfterPt: readOptionalPt(inputSpaceAfter),
                leftIndentPt: leftIndentPt,
                firstLineIndentPt: firstLineIndentPt
            };
        }

        /**
         * 「折り返し位置を揃える」のON/OFFに応じてインデント欄をディムする
         * @returns {void}
         */
        function updateHangingEnabled() {
            var hangingOn = chkHanging.value;
            leftIndentLabel.enabled = hangingOn;
            inputLeftIndent.enabled = hangingOn;
            inputLeftIndent.stepperGroup.enabled = hangingOn;
            redrawSteppersIn(inputLeftIndent.stepperGroup); /* ∧∨のディム表示を切り替える / update stepper dimming */
        }

        /**
         * 「折り返し位置を揃える」の既定インデントを入力欄へ入れる
         * 箇条書きは文字サイズ、番号付きリストは文字サイズの150%
         * @returns {void}
         */
        function applyDefaultHangingIndent() {
            var indentPt = rbNumbered.value ? (baseFontSize * 1.5) : baseFontSize;
            inputLeftIndent.text = String(toRoundedTextUnit(indentPt));
        }

        /**
         * 「折り返し位置を揃える」がONのとき、本文位置に左インデントの値を反映する
         * @returns {void}
         */
        function syncHangingTabStop() {
            if (!chkHanging.value || rbNone.value) return;
            inputTabStop2.text = inputLeftIndent.text; // 本文位置＝左インデント（全種類共通）/ body position = left indent (all types)
        }

        /**
         * タブストップ入力欄の値をポイントで取得する（不正値・負値は種類ごとの既定値）
         * @param {EditText} input - 対象の入力欄（inputTabStop1 / inputTabStop2）
         * @param {string} stopKey - 既定値のキー（"stop1Pt" / "stop2Pt"）
         * @returns {number} 位置（pt）
         */
        function currentTabStopPt(input, stopKey) {
            var value = parseFloat(input.text);
            if (isNaN(value) || value < 0) value = toRoundedTextUnit(defaultStopsForType(currentTabStopType())[stopKey]);
            return unitToPt(value, textUnit);
        }

        /**
         * タブストップ既定値を決めるための種類を取得する（丸数字は1ストップ、ABC はマーカー×1.0）
         * @returns {string} "bullet" / "none" / "circled" / "alpha" / "numbered"
         */
        function currentTabStopType() {
            if (rbBullet.value) return "bullet";
            if (rbNone.value) return "none";
            if (rbStyleCircledWhite.value || rbStyleCircledBlack.value) return "circled";
            if (rbStyleUpperAlpha.value) return "alpha";
            return "numbered";
        }

        /**
         * マーカー位置のタブストップの揃え種類を取得する
         * @returns {TabStopAlignment} 揃え種類
         */
        function currentTab1Alignment() {
            var alignId = tabAlignIds[selectedIndexOf(tabAlignRadios)];
            if (alignId === "left") return TabStopAlignment.Left;
            if (alignId === "center") return TabStopAlignment.Center;
            return TabStopAlignment.Right;
        }

        /**
         * 種類に応じた既定のタブストップ値を入力欄へ反映する
         * @returns {void}
         */
        function applyTypeDefaults() {
            if (rbNone.value) return; // 「なし」では位置調整は未使用 / Position is unused for "none"
            var stops = defaultStopsForType(currentTabStopType());
            inputTabStop1.text = String(toRoundedTextUnit(stops.stop1Pt));
            inputTabStop2.text = String(toRoundedTextUnit(stops.stop2Pt));
        }

        /**
         * 比率をリストの種類の既定へ戻す（番号付きリストは100、箇条書きは選んだ記号の比率、「なし」は変えない）
         * @returns {void}
         */
        function applyDefaultScale() {
            if (rbNumbered.value) inputScale.text = "100";
            else if (rbBullet.value) inputScale.text = String(selectedBulletSymbol().scale);
        }

        /**
         * 推定した現在状態をUIへ反映する（「現状の続き」として編集できるように）
         * @param {{type: string, bulletIndex: number, numberStyle: string, delimiterIndex: number}} detectedState - detectCurrentListState() の結果
         * @returns {void}
         */
        function applyDetectedState(detectedState) {
            // 種類 / type
            selectRadioAt(listTypeRadios, indexInArray(LIST_TYPE_IDS, detectedState.type));
            selectRadioAt(bulletRadios, detectedState.bulletIndex);
            selectRadioAt(numberStyleRadios, indexInArray(numberStyleIds, detectedState.numberStyle));
            selectRadioAt(delimiterRadios, detectedState.delimiterIndex);
            applyDefaultScale();
            // 1つ目タブストップの揃え: ABC=中央・数字=右・それ以外（箇条書き・丸数字）=左 / 1st-stop alignment: ABC center, number right, otherwise left
            var isNumbered = (detectedState.type === "numbered");
            if (isNumbered && detectedState.numberStyle === "upperAlpha") selectRadioAt(tabAlignRadios, 1);
            else if (isNumbered && detectedState.numberStyle === "number") selectRadioAt(tabAlignRadios, 2);
            else selectRadioAt(tabAlignRadios, 0);
            // 種類に応じたタブストップ既定値 / type-based default tab stops
            applyTypeDefaults();
        }

        /**
         * 現在のダイアログ設定を、セッション保存用のオブジェクトにまとめる
         * @returns {object} 保存する設定
         */
        function collectSessionState() {
            return {
                listType: currentListType(),
                bulletIndex: selectedIndexOf(bulletRadios),
                numberStyleIndex: selectedIndexOf(numberStyleRadios),
                delimiterIndex: selectedIndexOf(delimiterRadios),
                tabAlignIndex: selectedIndexOf(tabAlignRadios),
                startNumber: inputStartNumber.text,
                zeroPad: chkZeroPad.value,
                resetPerFrame: chkResetPerFrame.value,
                tabStop1: inputTabStop1.text,
                tabStop2: inputTabStop2.text,
                fontName: getSelectedFontName(fontFamilyDropdown, fontStyleDropdown),
                japaneseOnly: chkJPOnly.value,
                scale: inputScale.text,
                baselineShift: inputBaseline.text,
                // カラーは文字列で持つ（ドキュメントが変わってもそのまま復元できる）/ keep colors as strings so they survive a document change
                markerColor: aiColorToPickerString(markerColorSwatch._aiColor),
                delimiterColor: aiColorToPickerString(delimiterColorSwatch._aiColor),
                leading: inputLeading.text,
                spaceBefore: inputSpaceBefore.text,
                spaceAfter: inputSpaceAfter.text,
                justifyId: justifyState.activeId,
                hanging: chkHanging.value,
                leftIndent: inputLeftIndent.text
            };
        }

        /**
         * 保存しておいた設定をダイアログへ反映する（同じセッションの2回目以降）
         * @param {object} savedState - loadSessionState() が返した設定
         * @returns {void}
         */
        function applySessionState(savedState) {
            if (!savedState || !savedState.listType) return; // 初回は推定した状態のまま / first run keeps the detected state

            restoringSession = true;
            selectRadioAt(listTypeRadios, indexInArray(LIST_TYPE_IDS, savedState.listType));
            selectRadioAt(bulletRadios, savedState.bulletIndex);
            selectRadioAt(numberStyleRadios, savedState.numberStyleIndex);
            selectRadioAt(delimiterRadios, savedState.delimiterIndex);
            selectRadioAt(tabAlignRadios, savedState.tabAlignIndex);

            if (savedState.startNumber != null) inputStartNumber.text = savedState.startNumber;
            if (savedState.zeroPad != null) chkZeroPad.value = savedState.zeroPad;
            if (savedState.resetPerFrame != null) chkResetPerFrame.value = savedState.resetPerFrame;
            if (savedState.tabStop1 != null) inputTabStop1.text = savedState.tabStop1;
            if (savedState.tabStop2 != null) inputTabStop2.text = savedState.tabStop2;
            if (savedState.scale != null) inputScale.text = savedState.scale;
            if (savedState.baselineShift != null) inputBaseline.text = savedState.baselineShift;
            if (savedState.leading != null) inputLeading.text = savedState.leading;
            if (savedState.spaceBefore != null) inputSpaceBefore.text = savedState.spaceBefore;
            if (savedState.spaceAfter != null) inputSpaceAfter.text = savedState.spaceAfter;
            if (savedState.hanging != null) chkHanging.value = savedState.hanging;
            if (savedState.leftIndent != null) inputLeftIndent.text = savedState.leftIndent;
            if (savedState.justifyId) selectJustify(savedState.justifyId);

            // フォントは一覧を作り直してから選択し直す
            // ファミリーの選択で onChange が走りスタイルが初期化されるため、スタイルの復元は必ずそのあとに行う
            // Rebuild the dropdowns, then reselect: choosing a family fires onChange and resets the style,
            // so the style has to be restored afterwards
            if (savedState.japaneseOnly != null) chkJPOnly.value = savedState.japaneseOnly;
            if (savedState.fontName) {
                populateFontFamilyDropdown(fontFamilyDropdown, savedState.fontName, chkJPOnly.value);
                populateFontStyleDropdown(fontStyleDropdown, fontFamilyDropdown.selection, savedState.fontName);
            }

            // カラーは表示前なので _aiColor を差し替えるだけでよい / the dialog is not shown yet, so swapping _aiColor is enough
            if (savedState.markerColor) markerColorSwatch._aiColor = pickerStringToAiColor(savedState.markerColor);
            if (savedState.delimiterColor) delimiterColorSwatch._aiColor = pickerStringToAiColor(savedState.delimiterColor);

            restoringSession = false;
        }

        /**
         * 行一覧を更新する（左=行番号、右=マーカーを除いた本文）
         * @returns {void}
         */
        function refreshLineList() {
            // removeAll で選択も消えるため、先に選択行を退避して再構築後に復元
            // removeAll() drops the selection too, so capture it first and restore after rebuilding
            // （並べ替え時は applyReorder が後から正しい選択で上書きするので競合しない / on reorder, applyReorder overrides this afterward)
            var previousSelection = selectedLineIndices();

            lineListBox.removeAll();
            var bodyEntries = getFlatBodyEntries(frameSnapshots);
            for (var k = 0; k < bodyEntries.length; k++) {
                var lineItem = lineListBox.add("item", String(k + 1)); // 左カラム: 連番 / Left column: sequential number
                lineItem.subItems[0].text = bodyEntries[k].text;        // 右カラム: 本文 / Right column: body text
            }

            // 退避した選択を復元（行数が減っている場合は範囲内のみ）/ Restore selection (only indices still in range)
            selectLines(previousSelection);
            updateMoveButtonEnabled();
        }

        /**
         * 選択中の行インデックスを昇順の配列で取得する（複数選択対応）
         * @returns {number[]} 選択行のインデックス（未選択は空配列）
         */
        function selectedLineIndices() {
            var selection = lineListBox.selection;
            if (!selection) return [];
            // multiselect では配列、単一選択でも item が返るため両対応 / multiselect returns an array; a single item is also handled
            var selectedItems = (selection instanceof Array) ? selection : [selection];
            var indices = [];
            for (var i = 0; i < selectedItems.length; i++) {
                if (selectedItems[i]) indices.push(selectedItems[i].index);
            }
            return sortByStringKeys(indices, function (rowIndex) { return zeroPadNumber(rowIndex, 10); });
        }

        /**
         * 指定した行を選択状態にする（範囲外のインデックスは捨てる）
         * @param {number[]} indices - 選択したい行のインデックス
         * @returns {void}
         */
        function selectLines(indices) {
            if (!indices || !indices.length) return;
            var valid = [];
            for (var i = 0; i < indices.length; i++) {
                if (indices[i] >= 0 && indices[i] < lineListBox.items.length) valid.push(indices[i]);
            }
            if (valid.length) lineListBox.selection = valid; // 配列で複数選択を復元 / restore multi-selection via an array
        }

        /**
         * 行揃えボタンの選択状態を切り替えて描き直す
         * @param {string} justifyId - 選択する行揃えのID
         * @returns {void}
         */
        function selectJustify(justifyId) {
            justifyState.activeId = justifyId;
            for (var i = 0; i < justifyButtons.length; i++) {
                redrawCustomDrawnControl(justifyButtons[i]);
            }
        }

        /**
         * 選択の有無に応じて移動ボタンの有効／無効を切り替える
         * @returns {void}
         */
        function updateMoveButtonEnabled() {
            var hasSelection = selectedLineIndices().length > 0;
            btnMoveTop.enabled = hasSelection;
            btnMoveUp.enabled = hasSelection;
            btnMoveDown.enabled = hasSelection;
            btnMoveBottom.enabled = hasSelection;
        }

        /**
         * 並べ替え結果を控えへ書き戻し、プレビューと選択を更新する
         * @param {Array<{text: string, attrs: Array<object>}>} flatEntries - 並べ替え後の行データ
         * @param {number[]} newIndices - 並べ替え後に選択しておく行インデックス
         * @returns {void}
         */
        function applyReorder(flatEntries, newIndices) {
            writeFlatBodyEntries(frameSnapshots, flatEntries);
            refreshLineList();   // 一覧の内容が変わるのは並べ替えのときだけ / the list contents change on reorder only
            updatePreview();
            selectLines(newIndices);
            updateMoveButtonEnabled();
        }

        /**
         * 選択行を1行ぶん上下へ移動する（相対順を保ち、端や他の選択行で詰まる分は動かさない）
         * @param {number} delta - -1 で上へ、+1 で下へ
         * @returns {void}
         */
        function moveSelectedLines(delta) {
            var indices = selectedLineIndices();
            if (!indices.length) return;
            var flatEntries = getFlatBodyEntries(frameSnapshots);
            var rowCount = flatEntries.length;
            var selected = {};
            for (var i = 0; i < indices.length; i++) selected[indices[i]] = true;

            if (delta < 0) {
                // 上へ: 上から順に、直上が未選択なら入れ替え / up: top-down, swap with the slot above when it's free
                for (var rowIndex = 1; rowIndex < rowCount; rowIndex++) {
                    if (selected[rowIndex] && !selected[rowIndex - 1]) {
                        var swapped = flatEntries[rowIndex]; flatEntries[rowIndex] = flatEntries[rowIndex - 1]; flatEntries[rowIndex - 1] = swapped;
                        delete selected[rowIndex]; selected[rowIndex - 1] = true;
                    }
                }
            } else if (delta > 0) {
                // 下へ: 下から順に、直下が未選択なら入れ替え / down: bottom-up, swap with the slot below when it's free
                for (var rowIndex = rowCount - 2; rowIndex >= 0; rowIndex--) {
                    if (selected[rowIndex] && !selected[rowIndex + 1]) {
                        var swapped = flatEntries[rowIndex]; flatEntries[rowIndex] = flatEntries[rowIndex + 1]; flatEntries[rowIndex + 1] = swapped;
                        delete selected[rowIndex]; selected[rowIndex + 1] = true;
                    }
                }
            }

            var newIndices = [];
            for (var k = 0; k < rowCount; k++) { if (selected[k]) newIndices.push(k); }
            applyReorder(flatEntries, newIndices);
        }

        /**
         * 選択行を先頭または末尾へ移動する（選択行どうしの元の並び順は維持）
         * @param {string} position - "top" または "bottom"
         * @returns {void}
         */
        function moveSelectedLinesTo(position) {
            var indices = selectedLineIndices();
            if (!indices.length) return;
            var flatEntries = getFlatBodyEntries(frameSnapshots);
            // 後ろから抜き出してインデックスのズレを防ぎ、元の順序で moved に並べる / splice from the end to avoid index drift; keep original order in movedEntries
            var movedEntries = [];
            for (var i = indices.length - 1; i >= 0; i--) {
                movedEntries.unshift(flatEntries.splice(indices[i], 1)[0]);
            }
            var newIndices = [];
            if (position === "top") {
                for (var j = 0; j < movedEntries.length; j++) { flatEntries.splice(j, 0, movedEntries[j]); newIndices.push(j); }
            } else {
                var tailStart = flatEntries.length;
                for (var k = 0; k < movedEntries.length; k++) { flatEntries.push(movedEntries[k]); newIndices.push(tailStart + k); }
            }
            applyReorder(flatEntries, newIndices);
        }

        /**
         * 全行を名前順（昇順）に並べ替える
         * @returns {void}
         */
        function sortLinesByText() {
            var flatEntries = sortByStringKeys(getFlatBodyEntries(frameSnapshots), function (entry) { return entry.text; });
            applyReorder(flatEntries, []);
        }

        /**
         * 全行を項目内の数値で並べ替える（数値を含まない行は末尾）
         * @param {boolean} descending - true で降順
         * @returns {void}
         */
        function sortLinesByNumber(descending) {
            var flatEntries = sortByStringKeys(getFlatBodyEntries(frameSnapshots), function (entry) {
                var entryValue = extractFirstNumber(entry.text);
                if (entryValue === null) return "1"; // 数値なしは末尾へ（元の順のまま）/ no-number rows go last, in their original order
                return "0" + numberSortKey(descending ? -entryValue : entryValue);
            });
            applyReorder(flatEntries, []);
        }

        /**
         * リストの種類・番号スタイルに応じてパネルや入力欄をディムする
         * @returns {void}
         */
        function updateEnabledStates() {
            // マーカー位置（番号列）は数字/ABC のみ。本文位置は「なし」以外の全種類で使う。
            // Marker position (number column) only for number/ABC; body position is used by every type except "none".
            var twoStopNumbered = rbNumbered.value && !(rbStyleCircledWhite.value || rbStyleCircledBlack.value);
            positionPanel.enabled = !rbNone.value;
            tabAlignRow.enabled = twoStopNumbered;        // 揃え種類はマーカー位置に対応（箇条書き・丸数字は左固定）/ alignment applies to the marker column
            bulletStylePanel.enabled = rbBullet.value;    // 記号の種類は箇条書きのみ有効 / Bullet symbol only for bullet
            numberStylePanel.enabled = rbNumbered.value;  // 番号の種類は番号付きリストのみ有効 / Number style only for numbered
            delimiterPanel.enabled = rbNumbered.value;    // 区切り文字は番号付きリストのみ有効 / Delimiter only for numbered
            chkZeroPad.enabled = rbStyleNumber.value;     // ゼロ埋めは「数字」のみ有効 / Zero padding only for the numbers style
            chkResetPerFrame.enabled = targetSelection.length > 1; // フレームごとにリセットは複数選択時のみ / per-frame reset only when 2+ frames selected
            markerFormatPanel.enabled = !rbNone.value;         // 書式は「なし」では未使用 / Format unused for "none"
            justifyRow.enabled = !rbNone.value;           // 行揃えは「なし」では変更しない / justification is left alone for "none"

            // 区切り文字カラーは「数字／ABC かつ区切り文字あり」のときだけ有効 / Delimiter color only when number/ABC with a delimiter
            var delimiterColorApplicable = twoStopNumbered && currentDelimiter() !== "";
            delimiterColorUI.label.enabled = delimiterColorApplicable;
            delimiterColorUI.swatch.enabled = delimiterColorApplicable;

            // マーカー位置は数字/ABC のみ有効、本文位置は全種類で有効（ハンギングON時のみ左インデント参照でディム）
            // Marker position only for number/ABC; body position for all types (dimmed under hanging since it follows the left indent)
            var hangingOn = chkHanging.value && !rbNone.value;
            tabStopRow1.enabled = twoStopNumbered;                 // マーカー位置 / marker position
            tabStopRow2.enabled = !rbNone.value && !hangingOn;     // 本文位置（ラベル・単位ごとディム）/ body position (label and unit dim together)
            syncHangingTabStop();                              // 本文位置に左インデントを反映 / mirror left indent into the body position
            redrawSteppersIn(dialog);                          // ∧∨のディム表示を切り替える / update stepper dimming
        }

        /**
         * 現在のUIの状態を applyListMarkers() へ渡すオプションにまとめる
         * @returns {object} applyListMarkers() のオプション
         */
        function currentApplyOptions() {
            return {
                listType: currentListType(),
                tabStop1Pt: currentTabStopPt(inputTabStop1, "stop1Pt"),
                tabStop2Pt: currentTabStopPt(inputTabStop2, "stop2Pt"),
                tab1Alignment: currentTab1Alignment(),
                bulletMark: currentBulletMark(),
                numberStyle: currentNumberStyle(),
                zeroPad: chkZeroPad.value,
                startNumber: currentStartNumber(),
                resetPerFrame: chkResetPerFrame.value,
                delimiter: currentDelimiter(),
                justifyId: justifyState.activeId,
                frameSnapshots: frameSnapshots,
                markerFormat: currentMarkerFormat(),
                paragraphFormat: currentParagraphFormat()
            };
        }

        /**
         * プレビューを更新する
         * 行一覧は並べ替えたときだけ内容が変わるため、ここでは作り直さない
         * @returns {void}
         */
        function updatePreview() {
            if (restoringSession) return; // 復元が終わるまでは描き直さない / hold off until the restore finishes
            applyCurrentSettings();
        }

        /**
         * 直前のプレビューを巻き戻し、控えを書き戻したうえで現在の設定を適用する
         * 並べ替えはJS側の控えで管理しているため、undo のあとに並べ替え済みの素テキストを戻してから付与する
         * @returns {void}
         */
        function applyCurrentSettings() {
            // 本文は applyListMarkers() が控えから組み直すため、ここでは書式だけ元に戻せばよい
            // applyListMarkers() rebuilds the text from the snapshot, so only the formats need resetting here
            restoreFrameFormats(frameSnapshots);
            applyListMarkers(targetSelection, currentApplyOptions());
            app.redraw();
        }

        /**
         * 予約済みのプレビューを取り消す
         * @returns {void}
         */
        function cancelScheduledPreview() {
            if (previewTaskId == null) return;
            try { app.cancelTask(previewTaskId); } catch (e) { }
            previewTaskId = null;
        }

        /**
         * プレビューの更新を予約する
         * 予約中に呼ばれたら前の予約を捨てて取り直すので、操作が続く間は更新されず、
         * 止まってから1回だけ反映される（20→15と押したら15だけを計算する）
         * @returns {void}
         */
        function requestPreview() {
            if (restoringSession) return; // 復元が終わるまでは予約もしない / do not even schedule while restoring
            cancelScheduledPreview();
            try {
                previewTaskId = app.scheduleTask(PREVIEW_TASK_CALL, PREVIEW_DELAY_MS, false);
            } catch (e) {
                previewTaskId = null;
            }
            // 予約できない環境ではまとめられないので、そのまま更新する / no scheduling available: update as before
            if (previewTaskId == null) updatePreview();
        }

        /**
         * 入力欄をプレビュー更新に配線する（入力中は遅延、∧∨はクリックごと、↑↓キーは離したときにまとめて反映）
         * @param {EditText} input - addSteppedInput() で作った入力欄
         * @param {boolean} allowNegative - ∧∨・↑↓キーで負値を許可するか
         * @param {function} [beforeUpdate] - プレビューの前に実行する処理（省略可）
         * @returns {void}
         */
        function wirePreviewInput(input, allowNegative, beforeUpdate) {
            // 入力・↑↓キーとも予約だけを行う。onChange（確定）で即時更新すると、
            // 1回の操作で予約と即時更新が二重に走るため配線しない
            // Both typing and arrow keys only schedule. Wiring onChange to an immediate update
            // would make a single edit run the preview twice
            var schedulePreview = function () {
                if (beforeUpdate) beforeUpdate();
                requestPreview();
            };
            input.onChanging = schedulePreview;
            if (!allowNegative) input.stepOptions.min = 0;
            // ↑↓キーの押しっぱなし中はプレビューせず、離したときに1回だけ反映する
            // Hold the preview while an arrow key is down; update once on release
            input.stepOptions.onStep = function () {
                if (!input.isArrowKeyDown) schedulePreview();
            };
            input.onArrowKeyBurstEnd = schedulePreview;
        }

        /**
         * リストの種類が変わったときに既定値とディム状態を更新してプレビューする
         * @returns {void}
         */
        function onTypeChange() {
            applyTypeDefaults();
            applyDefaultScale();
            // 揃えの既定: 番号付きリストは右・箇条書きは左 / alignment default: right for numbered, left for bullets
            if (rbNumbered.value) selectRadioAt(tabAlignRadios, 2);
            else if (rbBullet.value) selectRadioAt(tabAlignRadios, 0);
            updateEnabledStates();
            updatePreview();
        }

        /**
         * 番号スタイルが変わったときに区切り文字・揃え・タブストップの既定を更新してプレビューする
         * @returns {void}
         */
        function onStyleChange() {
            // 区切り文字: 白丸・黒丸数字は「なし」, それ以外（数字・ABC）は「.」/ Delimiter: "none" for circled (white/black), "." otherwise
            var isCircled = isCircledStyle(currentNumberStyle());
            selectRadioAt(delimiterRadios, isCircled ? 0 : 1);
            // 揃え種類の既定: 数字=右 / ABC=中央（丸数字は使わないのでそのまま）/ Alignment default: number=right, ABC=center (unused for circled)
            if (rbStyleUpperAlpha.value) selectRadioAt(tabAlignRadios, 1);
            else if (rbStyleNumber.value) selectRadioAt(tabAlignRadios, 2);
            // タブストップ既定を種類に合わせて更新（数字/ABC=1.5/2.0、白丸・黒丸数字=1.2の1ストップ）/ Reset tab stops to the style's defaults (number/ABC = 1.5/2.0; circled = single ×1.2 stop)
            applyTypeDefaults();
            updateEnabledStates(); // 丸数字は2つ目タブストップ・揃え種類をディム / circled dims the 2nd stop & alignment
            updatePreview();
            // 丸数字で21以上になる場合は範囲外（素の数字）になるため警告 / Warn when circled numbering exceeds 20 (the rest become plain numbers)
            if (isCircled && largestNumberValue() > 20) {
                alert(getLabel('alert.circledLimit'));
            }
        }

        /**
         * 箇条書き記号が変わったときに比率と本文タブストップを記号ごとの既定へ更新してプレビューする
         * @returns {void}
         */
        function onBulletChange() {
            applyDefaultScale();
            applyTypeDefaults();   // 本文位置を記号の bodyRatio（•/-=0.8 など）で更新 / refresh body position with the glyph's bodyRatio (e.g. 0.8 for •/-)
            updateEnabledStates();
            updatePreview();
        }

        /**
         * 比率・ベースライン・開始番号・カラー・段落前後のアキ・インデント・タブストップをまとめてリセットする
         * @returns {void}
         */
        function resetAllValues() {
            inputScale.text = "100";                                   // 比率 / scale
            inputBaseline.text = "0";                                  // ベースラインシフト / baseline shift
            inputStartNumber.text = String(START_NUMBER);              // 開始番号を1へ / start number back to 1
            // カラー（記号／番号・区切り文字とも基準色へ）/ color (marker-number & delimiter back to base)
            var resetColor = getBaseFillColor(targetSelection);
            markerColorSwatch._aiColor = resetColor;
            delimiterColorSwatch._aiColor = resetColor;
            redrawCustomDrawnControl(markerColorSwatch);
            redrawCustomDrawnControl(delimiterColorSwatch);
            inputSpaceBefore.text = "0";                               // 段落前のアキ / space before
            inputSpaceAfter.text = "0";                                // 段落後のアキ / space after
            inputLeftIndent.text = "0";                                // 左インデント（1行目は内部で正負反転）/ left indent (first-line derived internally)
            // ハンギングOFFでもインデントを0として適用する（控えは書き換えないので、キャンセルで原状復帰できる）
            // Apply zero indents even while hanging is off; the snapshot stays intact so Cancel can still restore
            indentsCleared = true;
            applyTypeDefaults();
            updateEnabledStates();
            updatePreview();
        }

        /**
         * 各コントロールにイベントハンドラーを割り当てる
         * @returns {void}
         */
        function wireEventHandlers() {
            /* 操作のたびにプレビュー反映 / Reflect preview on every change */
            rbBullet.onClick = rbNumbered.onClick = rbNone.onClick = onTypeChange;
            // 番号スタイルのラジオ: クリックで排他選択してからスタイル変更処理 / number-style radios: enforce exclusivity, then handle the change
            for (var nsWireIndex = 0; nsWireIndex < numberStyleRadios.length; nsWireIndex++) {
                numberStyleRadios[nsWireIndex].onClick = function () {
                    selectOnlyRadio(numberStyleRadios, this);
                    onStyleChange();
                };
            }
            chkZeroPad.onClick = updatePreview;
            chkResetPerFrame.onClick = updatePreview;
            for (var justifyWireIndex = 0; justifyWireIndex < justifyButtons.length; justifyWireIndex++) {
                justifyButtons[justifyWireIndex].onClick = function () {
                    selectJustify(this.justifyId);
                    updatePreview();
                };
            }
            for (var bulletWireIndex = 0; bulletWireIndex < bulletRadios.length; bulletWireIndex++) {
                bulletRadios[bulletWireIndex].onClick = onBulletChange;
            }
            rbAlignLeft.onClick = rbAlignCenter.onClick = rbAlignRight.onClick = updatePreview; // 1つ目の揃え種類 / 1st-stop alignment
            for (var delimWireIndex = 0; delimWireIndex < delimiterRadios.length; delimWireIndex++) {
                delimiterRadios[delimWireIndex].onClick = function () {
                    updateEnabledStates(); // 区切り文字なし→カラー行をディム / dim the color row when delimiter is "none"
                    updatePreview();
                };
            }

            /* 並べ替えボタン / Reorder buttons */
            btnMoveTop.onClick = function () { moveSelectedLinesTo("top"); };
            btnMoveUp.onClick = function () { moveSelectedLines(-1); };
            btnMoveDown.onClick = function () { moveSelectedLines(1); };
            btnMoveBottom.onClick = function () { moveSelectedLinesTo("bottom"); };
            lineListBox.onChange = updateMoveButtonEnabled;
            btnSortByName.onClick = sortLinesByText;
            btnSortByValue.onClick = function () { sortLinesByNumber(false); };
            btnSortByValueDesc.onClick = function () { sortLinesByNumber(true); };

            fontFamilyDropdown.onChange = function () {
                populateFontStyleDropdown(fontStyleDropdown, fontFamilyDropdown.selection, null);
                updatePreview();
            };
            fontStyleDropdown.onChange = updatePreview;

            // ハンギング対応: ディム更新（インデント＋本文タブストップ）→プレビュー / Hanging: refresh dim (indent + body tab stop) then preview
            chkHanging.onClick = function () {
                if (chkHanging.value) applyDefaultHangingIndent();
                updateHangingEnabled();
                updateEnabledStates(); // 本文タブストップにインデント値を反映 / mirror indent into the body tab stop
                updatePreview();
            };
            /* 和文フォントのみ切り替え時はドロップダウンを再構築 / Rebuild the dropdown when toggling Japanese-only */
            chkJPOnly.onClick = function () {
                var currentFontName = getSelectedFontName(fontFamilyDropdown, fontStyleDropdown) || getBaseFontName(targetSelection);
                populateFontFamilyDropdown(fontFamilyDropdown, currentFontName, chkJPOnly.value);
                populateFontStyleDropdown(fontStyleDropdown, fontFamilyDropdown.selection, currentFontName);
                updatePreview();
            };

            // 数値入力欄: 入力中・∧∨・↑↓キーとも、プレビューは予約してまとめる（確定時の onChange は配線しない）
            // Numeric fields: typing, steppers and arrow keys all schedule a coalesced preview (onChange is not wired)
            wirePreviewInput(inputStartNumber, false);
            wirePreviewInput(inputTabStop1, false);
            wirePreviewInput(inputTabStop2, false);
            wirePreviewInput(inputScale, false);                          // 比率% は負値不可 / scale % cannot be negative
            wirePreviewInput(inputBaseline, true);                        // ベースラインシフトは負値可 / baseline shift allows negatives
            wirePreviewInput(inputLeading, false);                        // 行送りは負値不可 / leading cannot be negative
            wirePreviewInput(inputSpaceBefore, false);                    // 段落前のアキは負値不可 / space before cannot be negative
            wirePreviewInput(inputSpaceAfter, false);                     // 段落後のアキは負値不可 / space after cannot be negative
            wirePreviewInput(inputLeftIndent, false, syncHangingTabStop); // インデント→本文タブストップ同期 / indent syncs the body tab stop
        }

        /**
         * 意味が伝わりにくいラベル・入力にツールチップを設定する
         * @returns {void}
         */
        function applyTooltips() {
            // ツールチップ（意味が伝わりにくいラベル・入力に補足）/ Tooltips for labels and inputs whose meaning isn't obvious
            tabStopLabel1.helpTip = inputTabStop1.helpTip = getLabel('tooltip.tabStop1');
            tabStopLabel2.helpTip = inputTabStop2.helpTip = getLabel('tooltip.tabStop2');
            rbAlignLeft.helpTip = rbAlignCenter.helpTip = rbAlignRight.helpTip = getLabel('tooltip.tabAlign');
            rbNone.helpTip = getLabel('tooltip.typeNone');
            bulletStylePanel.helpTip = getLabel('tooltip.bulletStyle');
            rbStyleCircledWhite.helpTip = rbStyleCircledBlack.helpTip = getLabel('tooltip.circledNumber');
            scaleLabel.helpTip = inputScale.helpTip = getLabel('tooltip.scale');
            baselineLabel.helpTip = inputBaseline.helpTip = getLabel('tooltip.baselineShift');
            chkZeroPad.helpTip = getLabel('tooltip.zeroPad');
            inputStartNumber.helpTip = getLabel('tooltip.startNumber');
            chkResetPerFrame.helpTip = getLabel('tooltip.resetPerFrame');

            fontLabel.helpTip = fontFamilyDropdown.helpTip = getLabel('tooltip.font');
            fontStyleLabel.helpTip = fontStyleDropdown.helpTip = getLabel('tooltip.fontStyle');

            chkJPOnly.helpTip = getLabel('tooltip.jpOnly');
            markerColorUI.label.helpTip = markerColorUI.swatch.helpTip = getLabel('tooltip.color');
            delimiterColorUI.label.helpTip = delimiterColorUI.swatch.helpTip = getLabel('tooltip.delimiterColor');
            leadingLabel.helpTip = inputLeading.helpTip = getLabel('tooltip.leading');
            spaceBeforeLabel.helpTip = inputSpaceBefore.helpTip = getLabel('tooltip.spaceBefore');
            spaceAfterLabel.helpTip = inputSpaceAfter.helpTip = getLabel('tooltip.spaceAfter');
            justifyLabel.helpTip = getLabel('tooltip.justify');
            chkHanging.helpTip = getLabel('tooltip.hanging');
            leftIndentLabel.helpTip = inputLeftIndent.helpTip = getLabel('tooltip.leftIndent');
            btnShowHidden.helpTip = getLabel('tooltip.showHidden');
            btnReset.helpTip = getLabel('tooltip.reset');
            rbStyleUpperAlpha.helpTip = getLabel('tooltip.upperAlpha');
            lineListBox.helpTip = getLabel('tooltip.lineList');
            btnSortByName.helpTip = getLabel('tooltip.sortByName');
            btnSortByValue.helpTip = getLabel('tooltip.sortByValue');
            btnSortByValueDesc.helpTip = getLabel('tooltip.sortByValueDesc');
        }

        wireEventHandlers();
        applyTooltips();

        var committed = false;

        btnOK.onClick = function () {
            // 画面に出ている状態がそのまま確定結果になる / what is on screen is what gets committed
            applyCurrentSettings();
            committed = true;
            dialog.close(1);
        };
        btnCancel.onClick = function () { dialog.close(0); };

        /* OK以外で閉じた場合はプレビューを取り消す / Roll back preview unless committed via OK */
        dialog.onClose = function () {
            // 予約が残っているとダイアログを閉じたあとに実行されるため、必ず取り消す
            // A leftover task would run after the dialog is gone, so always cancel it
            cancelScheduledPreview();
            $.global[PREVIEW_TASK_KEY] = null;

            // OK・キャンセルのどちらでも、閉じた時点の設定を覚えておく / Remember the settings as they were, on OK and Cancel alike
            saveSessionState(collectSessionState());
            if (!committed) {
                // 控えの原本から原状へ戻す（並べ替えも取り消す）/ Restore the untouched original (undoing any reordering too)
                restoreFrameSnapshots(frameSnapshots);
                app.redraw();
            }
            return true;
        };

        // 現在の状態から初期選択を復元（「現状の続き」として編集）/ Initialize from the current state so editing continues from it
        applyDetectedState(detectCurrentListState(frameSnapshots));

        // 同じセッションで前回使った設定があれば、そちらで上書きする / Overwrite with the settings used earlier in this session
        var sessionState = loadSessionState();
        applySessionState(sessionState);

        // 初回は「折り返し位置を揃える」がONなので、インデントに既定値を入れておく
        // On the first run the hanging option is on, so seed the indent with its default
        if (!sessionState.listType && chkHanging.value) applyDefaultHangingIndent();

        // 表示前に初期状態（ディム）だけ反映（プレビューは onShow から起動）/ Apply initial dim state before showing (preview is kicked off from onShow)
        updateEnabledStates();
        updateHangingEnabled();       // ハンギング対応の初期ディム / initial dim state for hanging

        dialog.onShow = function () {
            refreshLineList();
        };
        // 最初のプレビューは、ダイアログボックスが画面に出たあとの onActivate で1回だけ描く
        // show() の前に描くと undo トランザクションが閉じず履歴が残る。onShow は表示の前に呼ばれ、
        // 行数が多いとプレビューに1秒以上かかって、そのぶん開くのが遅れる
        // Draw the first preview once from onActivate, after the dialog is on screen: a preview before show() leaves
        // the undo transaction open, and onShow runs before the dialog appears (with many lines the preview takes over a second)
        var initialPreviewDone = false;
        dialog.onActivate = function () {
            if (initialPreviewDone) return;
            initialPreviewDone = true;
            updatePreview();
        };
        alignRightOnlyButtonRow(buttonRow);
        addVersionFooter(dialog);
        prepareDialogWindow(dialog, SCRIPT_NAME);
        dialog.show();
        return committed;
    }

    // =========================================
    // 入力補助 / Input helpers
    // =========================================

    /**
     * ↑↓キーの押しっぱなし（一連の操作）を控え、離したときに値が変わっていれば input.onArrowKeyBurstEnd を1回呼ぶ。
     * 押している間は input.isArrowKeyDown が true になる（∧∨と共通の onStep でプレビューを連続実行しないため）
     * @param {EditText} editText - 対象の入力欄
     * @returns {void}
     */
    function trackArrowKeyBurst(editText) {
        editText.addEventListener("keydown", function (event) {
            if (event.keyName != "Up" && event.keyName != "Down") return;
            // 一連の ↑↓ 操作の開始値を控える（連続押下では最初の1回だけ）/ remember the value at the start of the burst
            if (editText.arrowBaseText == null) editText.arrowBaseText = editText.text;
            editText.isArrowKeyDown = true;
        });
        editText.addEventListener("keyup", function (event) {
            if (event.keyName != "Up" && event.keyName != "Down") return;
            var baseText = editText.arrowBaseText;
            editText.arrowBaseText = null; // バースト終了 / end of burst
            editText.isArrowKeyDown = false;
            // 値が変わっていない（下限張り付きなど）ならプレビューしない / skip when the value did not change (e.g. clamped at the lower bound)
            if (baseText != null && editText.text === baseText) return;
            if (typeof editText.onArrowKeyBurstEnd === "function") editText.onArrowKeyBurstEnd();
        });
    }

    // =========================================
    // リスト付与 / Apply list
    // =========================================

    /**
     * 丸数字スタイルかどうかを判定する（箇条書きと同じく先頭タブなし・タブストップ1つで扱う）
     * @param {string} style - 番号スタイル
     * @returns {boolean} 丸数字なら true
     */
    function isCircledStyle(style) {
        return style === "circledWhite" || style === "circledBlack";
    }

    /**
     * 選択全体の行を見て、手打ちの ABC をマーカーとして外してよいかを判定する
     * 「Q. 質問」「A. 回答」のような本文と見分けられないため、A から1つずつ続くときだけマーカーと見なす（フレームの先頭では A からの振り直しも可）
     * @param {Array<string[]>} linesPerFrame - フレームごとの行
     * @returns {{handTypedLetters: boolean}} 外してよい種類
     */
    function getListMarkerContext(linesPerFrame) {
        var letterCount = 0;
        var previousCode = null;
        var lettersInSequence = true;
        for (var frameIndex = 0; frameIndex < linesPerFrame.length; frameIndex++) {
            var isFrameStart = true;
            var lines = linesPerFrame[frameIndex];
            for (var lineIndex = 0; lineIndex < lines.length; lineIndex++) {
                var line = lines[lineIndex];
                if (circledMarkerValue(line) !== null || GENERATED_MARKER_PATTERN.test(line)) continue;
                var letterMatch = line.match(HAND_TYPED_LETTER_PATTERN);
                if (!letterMatch) continue;
                var letterCode = letterMatch[1].charCodeAt(0);
                var isLetterA = (letterCode === 65 || letterCode === 97);
                var isNextLetter = (previousCode !== null && letterCode === previousCode + 1);
                if (previousCode === null) {
                    if (!isLetterA) lettersInSequence = false;
                } else if (!isNextLetter && !(isFrameStart && isLetterA)) {
                    lettersInSequence = false;
                }
                previousCode = letterCode;
                isFrameStart = false;
                letterCount++;
            }
        }
        return { handTypedLetters: lettersInSequence && letterCount >= 2 };
    }

    /**
     * 行頭の丸数字の番号を返す
     * @param {string} line - 対象の1行
     * @returns {number|null} 1〜20（丸数字で始まらなければ null）
     */
    function circledMarkerValue(line) {
        var circledMatch = line.match(/^\t?([①-⑳]|[❶-❿]|[⓫-⓴])/);
        if (!circledMatch) return null;
        var glyphCode = circledMatch[1].charCodeAt(0);
        if (glyphCode >= 0x2460 && glyphCode <= 0x2473) return glyphCode - 0x2460 + 1; /* ①〜⑳ */
        if (glyphCode >= 0x2776 && glyphCode <= 0x277F) return glyphCode - 0x2776 + 1; /* ❶〜❿ */
        return glyphCode - 0x24EB + 11;                                                /* ⓫〜⓴ */
    }

    /**
     * 行頭の既存マーカー（箇条書き記号・各種番号）の文字数を求める
     * @param {string} line - 対象の1行
     * @param {{handTypedLetters: boolean}} markerContext - getListMarkerContext() の結果
     * @returns {number} マーカーの文字数（マーカーが無ければ 0）
     */
    function listMarkerLength(line, markerContext) {
        var markerMatch = line.match(GENERATED_MARKER_PATTERN) || line.match(CIRCLED_MARKER_PATTERN);
        if (markerMatch) return markerMatch[0].length;

        markerMatch = line.match(HAND_TYPED_NUMBER_PATTERN);
        if (!markerMatch && markerContext.handTypedLetters) markerMatch = line.match(HAND_TYPED_LETTER_PATTERN);
        if (!markerMatch) markerMatch = line.match(BULLET_MARKER_PATTERN);
        return markerMatch ? markerMatch[0].length : 0;
    }

    /**
     * フレームごとの行について、行頭マーカーの文字数を求める
     * 丸数字の21番以降（素の数字 + タブ）は、⑳から1つずつ続く行だけをマーカーと見なす（フレームをまたいでも続く。空行は挟んでよい）
     * @param {Array<string[]>} linesPerFrame - フレームごとの行
     * @returns {Array<number[]>} フレームごと・行ごとのマーカーの文字数
     */
    function measureListMarkers(linesPerFrame) {
        var markerContext = getListMarkerContext(linesPerFrame);
        var nextCircledValue = null; /* 丸数字の次に来るはずの番号 / the number expected after the last circled marker */
        var lengthsPerFrame = [];
        for (var frameIndex = 0; frameIndex < linesPerFrame.length; frameIndex++) {
            var lengths = [];
            for (var lineIndex = 0; lineIndex < linesPerFrame[frameIndex].length; lineIndex++) {
                var line = linesPerFrame[frameIndex][lineIndex];
                var markerLength = listMarkerLength(line, markerContext);
                if (/\S/.test(line)) {
                    var circledValue = circledMarkerValue(line);
                    var overflowMatch = line.match(CIRCLED_OVERFLOW_MARKER_PATTERN);
                    if (circledValue !== null) {
                        nextCircledValue = circledValue + 1;
                    } else if (overflowMatch && nextCircledValue > 20 && Number(overflowMatch[1]) === nextCircledValue) {
                        markerLength = overflowMatch[0].length;
                        nextCircledValue++;
                    } else {
                        nextCircledValue = null;
                    }
                }
                lengths.push(markerLength);
            }
            lengthsPerFrame.push(lengths);
        }
        return lengthsPerFrame;
    }

    /**
     * 1フレーム分の本文にマーカーを付与した行配列を作る（連番カウンタは呼び出し側と共有）
     * @param {string[]} bodyLines - マーカーを外した本文の行（控えの bodyLines。書き換えない）
     * @param {object} applyOptions - 付与オプション（listType / bulletMark / numberStyle / delimiter など）
     * @param {{value: number}} numberCounter - 連番カウンタ
     * @param {number} padWidth - ゼロ埋めの桁数（0で無効）
     * @returns {string[]} マーカーを付与した行の配列
     */
    function buildMarkedLines(bodyLines, applyOptions, numberCounter, padWidth) {
        var markedLines = [];
        var bulletMark = applyOptions.bulletMark || BULLET_MARK;
        for (var j = 0; j < bodyLines.length; j++) {
            // 既存のマーカーは控えを取ったときに外してある（ここで外し直すと本文の頭まで削れる）
            // Existing markers were removed once when the snapshot was taken; stripping again would eat into the body
            var line = bodyLines[j];
            // 空行（空白のみ含む）は常にスキップ：マーカーも番号も付けない / Always skip empty (whitespace-only) lines: no marker, no number
            if (/\S/.test(line)) {
                if (applyOptions.listType === "numbered") {
                    var markerText = formatMarkerText(numberCounter.value, applyOptions.numberStyle, padWidth, applyOptions.delimiter);
                    // 丸数字は箇条書きと同じ「記号 + tab + 本文」、数字／ABC は「tab + 番号 + tab + 本文」
                    // Circled numbers are bullet-like (glyph + tab + text); number/ABC are tab + number + tab + text
                    line = isCircledStyle(applyOptions.numberStyle) ? (markerText + "\t" + line) : ("\t" + markerText + "\t" + line);
                    numberCounter.value++;
                } else if (applyOptions.listType === "bullet") {
                    line = bulletMark + "\t" + line;
                }
                // 「なし」はマーカーを付けない（外すだけ）/ "none" adds nothing (markers are only removed)
            }
            markedLines.push(line);
        }
        return markedLines;
    }

    /**
     * 各テキストフレームの行頭をいったん「なし」に戻したうえで、指定の種類のマーカーを付与する
     * @param {Array<TextFrame>} textFrames - 対象のテキストフレーム配列
     * @param {object} applyOptions - currentApplyOptions() が返す付与オプション
     * @returns {void}
     */
    function applyListMarkers(textFrames, applyOptions) {
        var listType = applyOptions.listType;
        var startNumber = (applyOptions.startNumber != null) ? applyOptions.startNumber : START_NUMBER;
        var numberCounter = { value: startNumber };
        var padWidth = zeroPadWidthFor(applyOptions, startNumber);

        for (var i = 0; i < textFrames.length; i++) {
            var targetFrame = textFrames[i];
            // マーカーは控えの本文から組み立てる（控えの無いフレームは扱わない）/ markers are built from the snapshot body
            var frameSnapshot = findFrameSnapshot(applyOptions.frameSnapshots, targetFrame);
            if (!frameSnapshot) continue;

            // フレームごとにリセット時は各フレームの先頭で開始番号へ戻す / restart at each frame when requested
            if (applyOptions.resetPerFrame) numberCounter.value = startNumber;

            // 組み上がりが今の本文と同じなら書き戻さない。比率・行送り・タブストップだけを変えた場合は
            // 本文に一切触れないので、全文字の書式復元も走らない
            // When the result matches the current text nothing is written, so a change to
            // scale / leading / tab stops alone never touches the body or its character attributes
            var markedContents = buildMarkedLines(frameSnapshot.bodyLines, applyOptions, numberCounter, padWidth).join("\r");
            if (targetFrame.contents !== markedContents) {
                targetFrame.contents = markedContents;
                // contents 再設定で失われた本文の文字属性を復元 / Restore body attributes lost by resetting contents
                restoreTrailingAttributes(targetFrame, frameSnapshot.bodyAttrsPerLine);
            }

            setTabStops(targetFrame, tabStopSpecsFor(applyOptions));
            applyMarkerFormat(targetFrame, applyOptions);
            applyParagraphFormat(targetFrame, applyOptions.paragraphFormat);
            // 行揃えは「なし」では変更しない / justification is left alone for "none"
            if (listType !== "none") applyJustification(targetFrame, applyOptions.justifyId);
        }
    }

    /**
     * ゼロ埋めの桁数を求める（数字スタイルでゼロ埋めのときだけ。最大の番号の桁数に合わせる）
     * @param {object} applyOptions - currentApplyOptions() が返す付与オプション
     * @param {number} startNumber - 開始番号
     * @returns {number} 桁数（ゼロ埋めしないときは 0）
     */
    function zeroPadWidthFor(applyOptions, startNumber) {
        if (applyOptions.listType !== "numbered" || !applyOptions.zeroPad || applyOptions.numberStyle !== "number") return 0;
        // フレームごとにリセット時は最大フレームの件数で桁を決める / per-frame reset sizes padding by the biggest frame
        var itemCount = applyOptions.resetPerFrame ? maxNumberedItemsPerFrame(applyOptions.frameSnapshots) : countNumberedItems(applyOptions.frameSnapshots);
        return String(startNumber + itemCount - 1).length;
    }

    /**
     * 種類に応じたタブストップの指定内容を求める
     * 本文位置は「なし」以外の全種類で使い、マーカー位置は数字／ABC のときだけ加える
     * @param {object} applyOptions - currentApplyOptions() が返す付与オプション
     * @returns {Array<{position: number, alignment: TabStopAlignment}>} タブストップの指定
     */
    function tabStopSpecsFor(applyOptions) {
        if (applyOptions.listType === "none") return []; // 「なし」はタブストップをすべて削除 / "none" clears all tab stops

        // 本文位置は左揃え固定 / the body position is always left-aligned
        var bodyStop = { position: applyOptions.tabStop2Pt, alignment: TabStopAlignment.Left };
        if (applyOptions.listType !== "numbered" || isCircledStyle(applyOptions.numberStyle)) {
            return [bodyStop]; // 箇条書き・丸数字は1ストップ / bullets and circled numbers use a single stop
        }

        // 数字/ABC はマーカー位置（指定の揃え）を加えた2ストップ / number/ABC add the marker column
        var markerAlignment = applyOptions.tab1Alignment || TabStopAlignment.Right;
        return [{ position: applyOptions.tabStop1Pt, alignment: markerAlignment }, bodyStop];
    }

    /**
     * 段落の書式（行送り・段落前後のアキ・インデント）をフレーム全体へ適用する（null の項目は変更しない）
     * @param {TextFrame} frame - 対象のテキストフレーム
     * @param {{leadingPt: (number|null), spaceBeforePt: (number|null), spaceAfterPt: (number|null), leftIndentPt: (number|null), firstLineIndentPt: (number|null)}} paragraphFormat - 段落の書式
     * @returns {void}
     */
    function applyParagraphFormat(frame, paragraphFormat) {
        if (!paragraphFormat) return;
        if (paragraphFormat.leadingPt != null) applyAutoLeading(frame, paragraphFormat.leadingPt);
        for (var i = 0; i < PARAGRAPH_FORMAT_SETTERS.length; i++) {
            var formatValue = paragraphFormat[PARAGRAPH_FORMAT_SETTERS[i].key];
            if (formatValue == null) continue;
            /* 1項目の失敗で残りを飛ばさない / one failure must not skip the rest */
            try { frame.textRange.paragraphAttributes[PARAGRAPH_FORMAT_SETTERS[i].name] = formatValue; } catch (e) { }
        }
    }

    /**
     * 段落の行揃えを設定する
     * @param {TextFrame} frame - 対象のテキストフレーム
     * @param {string} justifyId - 行揃えのID
     * @returns {void}
     */
    function applyJustification(frame, justifyId) {
        try { frame.textRange.paragraphAttributes.justification = resolveJustification(justifyId); } catch (e) { }
    }

    /**
     * 行送りを「自動行送りの値（％）」として適用する
     * 固定値を書き込まず、段落ごとに文字サイズに対する割合を求めて autoLeadingAmount へ入れる
     * 行送りは自動のままなので、あとから文字サイズを変えても行送りが比率で追従する
     * @param {TextFrame} frame - 対象のテキストフレーム
     * @param {number} leadingPt - 目標の行送り（pt）
     * @returns {void}
     */
    function applyAutoLeading(frame, leadingPt) {
        var paragraphs = frame.paragraphs;
        for (var paragraphIndex = 0; paragraphIndex < paragraphs.length; paragraphIndex++) {
            /* 段落の取り出しや混在した文字サイズの読み取りは失敗しうるので、その段落だけ飛ばす
               Fetching a paragraph or reading a mixed size can fail; skip just that paragraph */
            try {
                var paragraph = paragraphs[paragraphIndex];
                var fontSize = paragraph.characterAttributes.size;
                if (isNaN(fontSize) || fontSize <= 0) continue;
                paragraph.characterAttributes.autoLeading = true;
                paragraph.paragraphAttributes.autoLeadingAmount = (leadingPt / fontSize) * 100;
            } catch (e) { }
        }
    }

    // =========================================
    // 並べ替え / Reorder
    // =========================================

    /**
     * 控えた各フレームの行数を取得する
     * @param {Array<object>} frameSnapshots - captureFrameSnapshots() が返した控え
     * @returns {number[]} フレームごとの行数
     */
    function getFrameLineCounts(frameSnapshots) {
        var lineCounts = [];
        for (var i = 0; i < frameSnapshots.length; i++) lineCounts.push(frameSnapshots[i].bodyLines.length);
        return lineCounts;
    }

    /**
     * 全フレームの本文（マーカー除去後）と文字属性を1つのフラット配列で取得する
     * @param {Array<object>} frameSnapshots - captureFrameSnapshots() が返した控え
     * @returns {Array<{text: string, attrs: Array<object>}>} 行ごとの本文と文字属性
     */
    function getFlatBodyEntries(frameSnapshots) {
        var flatEntries = [];
        for (var i = 0; i < frameSnapshots.length; i++) {
            var bodyLines = frameSnapshots[i].bodyLines;
            var attrsPerLine = frameSnapshots[i].bodyAttrsPerLine || [];
            for (var j = 0; j < bodyLines.length; j++) {
                flatEntries.push({ text: bodyLines[j], attrs: attrsPerLine[j] || [] });
            }
        }
        return flatEntries;
    }

    /**
     * フラット配列の本文と文字属性を、元のフレーム行数どおりに控えの作業領域（bodyLines）へ書き戻す（原本は変えない）
     * @param {Array<object>} frameSnapshots - captureFrameSnapshots() が返した控え
     * @param {Array<{text: string, attrs: Array<object>}>} flatEntries - 書き戻す行データ
     * @returns {void}
     */
    function writeFlatBodyEntries(frameSnapshots, flatEntries) {
        var lineCounts = getFrameLineCounts(frameSnapshots);
        var entryIndex = 0;
        for (var i = 0; i < frameSnapshots.length; i++) {
            var bodyLines = [];
            var attrsPerLine = [];
            for (var j = 0; j < lineCounts[i]; j++) {
                var flatEntry = flatEntries[entryIndex + j];
                bodyLines.push(flatEntry ? flatEntry.text : "");
                attrsPerLine.push(flatEntry ? flatEntry.attrs : []);
            }
            frameSnapshots[i].bodyLines = bodyLines;
            frameSnapshots[i].bodyAttrsPerLine = attrsPerLine;
            entryIndex += lineCounts[i];
        }
    }

    // =========================================
    // 番号スタイル / Number style
    // =========================================

    /**
     * 番号を選択スタイルの文字列へ変換する（末尾に区切り文字を付与）
     * @param {number} numberValue - 変換する番号
     * @param {string} style - 番号スタイル
     * @param {number} padWidth - ゼロ埋めの桁数（0で無効）
     * @param {string} delimiter - 区切り文字（なしは空文字）
     * @returns {string} 変換した文字列
     */
    function formatMarkerText(numberValue, style, padWidth, delimiter) {
        var markerText;
        if (style === "circledWhite") {
            markerText = toCircledWhite(numberValue);
        } else if (style === "circledBlack") {
            markerText = toCircledBlack(numberValue);
        } else if (style === "upperAlpha") {
            markerText = toAlphabet(numberValue);
        } else {
            // 数字（ゼロ埋め指定があれば桁をそろえる）/ Plain numbers (zero-padded when requested)
            markerText = (padWidth && padWidth > 0) ? zeroPadNumber(numberValue, padWidth) : String(numberValue);
        }
        return markerText + (delimiter || ""); // 区切り文字（なし=空文字）/ delimiter (none = "")
    }

    /**
     * 数値を指定桁数までゼロ埋めする
     * @param {number} numberValue - 対象の数値
     * @param {number} width - 桁数
     * @returns {string} ゼロ埋めした文字列
     */
    function zeroPadNumber(numberValue, width) {
        var text = String(numberValue);
        while (text.length < width) text = "0" + text;
        return text;
    }

    /**
     * 1フレームの番号付け対象行数を数える（空行は除外）
     * @param {object} frameSnapshot - captureFrameSnapshots() が返した控えの1件
     * @returns {number} 番号付け対象の行数
     */
    function numberedItemsInFrame(frameSnapshot) {
        var count = 0;
        for (var j = 0; j < frameSnapshot.bodyLines.length; j++) {
            if (/\S/.test(frameSnapshot.bodyLines[j])) count++; // 空行はスキップ / skip empty lines
        }
        return count;
    }

    /**
     * 選択全体の番号付け対象行数を数える（通し番号時の桁そろえ・件数チェック用）
     * @param {Array<object>} frameSnapshots - captureFrameSnapshots() が返した控え
     * @returns {number} 番号付け対象の総行数
     */
    function countNumberedItems(frameSnapshots) {
        var total = 0;
        for (var i = 0; i < frameSnapshots.length; i++) total += numberedItemsInFrame(frameSnapshots[i]);
        return total;
    }

    /**
     * フレーム1つあたりの番号付け対象行数の最大値を求める（フレームごとにリセット時の桁そろえ用）
     * @param {Array<object>} frameSnapshots - captureFrameSnapshots() が返した控え
     * @returns {number} 最大の行数
     */
    function maxNumberedItemsPerFrame(frameSnapshots) {
        var maxCount = 0;
        for (var i = 0; i < frameSnapshots.length; i++) {
            var count = numberedItemsInFrame(frameSnapshots[i]);
            if (count > maxCount) maxCount = count;
        }
        return maxCount;
    }

    /**
     * 数値を白丸数字（①〜⑳）へ変換する
     * @param {number} numberValue - 変換する番号
     * @returns {string} 白丸数字（範囲外は素の数字）
     */
    function toCircledWhite(numberValue) {
        if (numberValue >= 1 && numberValue <= 20) return String.fromCharCode(0x2460 + (numberValue - 1));
        return String(numberValue); // 範囲外は素の数字（区切り文字は呼び出し側で付与）/ out of range: plain number
    }

    /**
     * 数値を黒丸数字（❶〜⓴）へ変換する
     * @param {number} numberValue - 変換する番号
     * @returns {string} 黒丸数字（範囲外は素の数字）
     */
    function toCircledBlack(numberValue) {
        if (numberValue >= 1 && numberValue <= 10) return String.fromCharCode(0x2776 + (numberValue - 1)); // ❶〜❿
        if (numberValue >= 11 && numberValue <= 20) return String.fromCharCode(0x24EB + (numberValue - 11)); // ⓫〜⓴
        return String(numberValue); // 範囲外は素の数字（区切り文字は呼び出し側で付与）/ out of range: plain number
    }

    /**
     * 数値をアルファベット大文字（A〜Z）へ変換する
     * @param {number} numberValue - 変換する番号
     * @returns {string} アルファベット（範囲外は素の数字）
     */
    function toAlphabet(numberValue) {
        if (numberValue >= 1 && numberValue <= 26) return String.fromCharCode(0x41 + (numberValue - 1));
        return String(numberValue);
    }

    // =========================================
    // 書式（マーカーへのフォント・サイズ・ベースラインシフト）/ Marker format
    // =========================================

    /**
     * 段落テキストの中で、行頭マーカーが占める文字範囲を求める
     * @param {string} paragraphText - 段落のテキスト
     * @param {string} listType - "bullet" / "numbered" / "none"
     * @param {string} numberStyle - 番号スタイル
     * @returns {{start: number, end: number}|null} マーカーの範囲（マーカーが無ければ null）
     */
    function markerRangeOf(paragraphText, listType, numberStyle) {
        if (listType === "bullet" || (listType === "numbered" && isCircledStyle(numberStyle))) {
            // 先頭から最初のタブまで（箇条書き記号・丸数字は1字、丸数字の21番以降は素の数字）。タブで始まる行・タブの無い行は対象外
            // From the start up to the first tab (one glyph, or plain digits for circled numbering past 20); no marker when the line starts with a tab or has none
            var markerTabIndex = paragraphText.indexOf("\t");
            if (markerTabIndex < 1) return null;
            return { start: 0, end: markerTabIndex };
        }

        // 数字/ABC: 先頭タブを飛ばし、次のタブまで / number/ABC: skip the leading tab, up to the next tab
        if (paragraphText.charAt(0) !== "\t") return null; // 先頭タブが無い行（未付与）は対象外 / no leading tab = no marker
        var markerEnd = 1;
        while (markerEnd < paragraphText.length && paragraphText.charAt(markerEnd) !== "\t") markerEnd++;
        return { start: 1, end: markerEnd };
    }

    /**
     * 行頭マーカーの文字にフォント・比率・ベースラインシフト・カラーを適用する
     * @param {TextFrame} frame - 対象のテキストフレーム
     * @param {object} applyOptions - currentApplyOptions() が返す付与オプション（markerFormat / listType / numberStyle / delimiter）
     * @returns {void}
     */
    function applyMarkerFormat(frame, applyOptions) {
        var markerFormat = applyOptions.markerFormat;
        var listType = applyOptions.listType;
        if (!markerFormat || listType === "none") return;

        // 数字／ABC では番号の末尾に区切り文字が付く（その分だけ別カラーにできる）/ For number/ABC, the delimiter trails the number, so it can take a separate color
        var delimiterLength = (listType === "numbered" && !isCircledStyle(applyOptions.numberStyle)) ? (applyOptions.delimiter || "").length : 0;
        var markerFont = null;
        /* 一覧にないフォント名は例外になる / an unknown font name throws */
        if (markerFormat.fontName) { try { markerFont = app.textFonts.getByName(markerFormat.fontName); } catch (eFont) { } }

        var paragraphs = frame.paragraphs;
        for (var paragraphIndex = 0; paragraphIndex < paragraphs.length; paragraphIndex++) {
            /* 段落の取り出しは失敗しうるので、その段落だけ飛ばす / fetching a paragraph can fail; skip just that one */
            var paragraph = null;
            try { paragraph = paragraphs[paragraphIndex]; } catch (eParagraph) { }
            if (!paragraph) continue;
            var markerRange = markerRangeOf(paragraph.contents || "", listType, applyOptions.numberStyle);
            if (!markerRange) continue; // マーカー未付与の行 / line without a marker

            var characters = paragraph.characters; // ループの外で1度だけ取る / resolve once per paragraph
            var markerEnd = Math.min(markerRange.end, characters.length);
            var delimiterStart = markerRange.end - delimiterLength; // 区切り文字はマーカー範囲の末尾 / the delimiter ends the marker range
            for (var charIndex = markerRange.start; charIndex < markerEnd; charIndex++) {
                var isDelimiterChar = (delimiterLength > 0 && charIndex >= delimiterStart);
                applyMarkerCharFormat(characters[charIndex].characterAttributes, markerFormat, markerFont, isDelimiterChar);
            }
        }
    }

    /**
     * マーカーの1文字に書式を適用する
     * @param {CharacterAttributes} characterAttr - 対象の文字属性
     * @param {object} markerFormat - currentMarkerFormat() が返す書式
     * @param {TextFont|null} markerFont - 適用するフォント（null なら変えない）
     * @param {boolean} isDelimiterChar - 区切り文字なら true（区切り文字のカラーを使う）
     * @returns {void}
     */
    function applyMarkerCharFormat(characterAttr, markerFormat, markerFont, isDelimiterChar) {
        /* フォントは文字によって割り当てられないことがあるので、ほかの書式と分けて試す
           A font can be refused for some characters, so try it apart from the other attributes */
        if (markerFont) { try { characterAttr.textFont = markerFont; } catch (eFont) { } }
        if (markerFormat.horizontalScale) characterAttr.horizontalScale = markerFormat.horizontalScale;
        if (markerFormat.verticalScale) characterAttr.verticalScale = markerFormat.verticalScale;
        characterAttr.baselineShift = markerFormat.baselineShiftPt;
        // カラー: 区切り文字は専用色、それ以外（記号・番号）はマーカー色 / Color: delimiter chars use their own color, the rest use the marker color
        var fillColor = isDelimiterChar ? markerFormat.delimiterFillColor : markerFormat.fillColor;
        if (fillColor) characterAttr.fillColor = fillColor;
    }

    /**
     * 先頭テキストフレームのフォント名（Illustrator内部名）を取得する
     * @param {Array<TextFrame>} textFrames - 対象のテキストフレーム配列
     * @returns {string|null} フォント名（取得できなければ null）
     */
    function getBaseFontName(textFrames) {
        var textFont = readFirstFrameAttribute(textFrames, "characterAttributes", "textFont");
        return textFont ? textFont.name : null;
    }

    /**
     * Illustratorのフォント一覧をファミリー別にまとめる
     * @param {boolean} japaneseOnly - true なら和文フォントだけに絞り込む
     * @returns {{names: string[], map: object}} ファミリー名の配列と、ファミリー名→スタイル配列のマップ
     */
    function buildFontFamilyMap(japaneseOnly) {
        var familyMap = {};
        var familyNames = [];

        var textFonts = app.textFonts; // コレクションと件数はループの外で1度だけ取る / resolve the collection and its length once
        var fontCount = textFonts.length;
        for (var i = 0; i < fontCount; i++) {
            var textFont = textFonts[i];
            var familyName = textFont.family || textFont.name;
            var styleName = textFont.style || textFont.name;

            if (japaneseOnly && !isJapaneseFont(textFont)) continue;

            if (!familyMap[familyName]) {
                familyMap[familyName] = [];
                familyNames.push(familyName);
            }
            familyMap[familyName].push({ name: textFont.name, family: familyName, style: styleName });
        }

        // 比較関数なしの sort() で並べる（比較関数つきは遅い）/ plain sort() (a comparator is slow)
        familyNames.sort();
        for (var i = 0; i < familyNames.length; i++) {
            familyMap[familyNames[i]] = sortByStringKeys(familyMap[familyNames[i]], function (styleEntry) { return styleEntry.style; });
        }

        return { names: familyNames, map: familyMap };
    }

    /**
     * フォント一覧をファミリー別にまとめたものを、控えがあれば控えから返す
     * 数千件のフォントを読むのは毎回0.3秒ほどかかるため、常駐エンジンに控え、フォントの数が変わったら作り直す
     * @param {boolean} japaneseOnly - true なら和文フォントだけに絞り込む
     * @returns {{names: string[], map: object}} buildFontFamilyMap() の結果
     */
    function getFontFamilyMap(japaneseOnly) {
        var fontCount = app.textFonts.length;
        var fontCache = $.global[FONT_FAMILY_CACHE_KEY];
        if (!fontCache || fontCache.fontCount !== fontCount) {
            fontCache = $.global[FONT_FAMILY_CACHE_KEY] = { fontCount: fontCount };
        }
        var cacheKey = japaneseOnly ? "japanese" : "all";
        if (!fontCache[cacheKey]) fontCache[cacheKey] = buildFontFamilyMap(japaneseOnly);
        return fontCache[cacheKey];
    }

    /**
     * フォント名から TextFont を取得する
     * @param {string} fontName - Illustrator内部のフォント名
     * @returns {TextFont|null} 見つかったフォント（なければ null）
     */
    function findTextFontByName(fontName) {
        if (!fontName) return null;
        var textFont = null;
        /* 全フォントを順に見るより getByName が速い。見つからないと例外 / getByName beats a linear scan; it throws when missing */
        try { textFont = app.textFonts.getByName(fontName); } catch (e) { }
        return textFont;
    }

    /**
     * フォントファミリーのドロップダウンを作り直す
     * @param {DropDownList} familyDropdown - 対象のドロップダウン
     * @param {string} selectedFontName - 選択状態にしたいフォント名
     * @param {boolean} japaneseOnly - true なら和文フォントだけに絞り込む
     * @returns {void}
     */
    function populateFontFamilyDropdown(familyDropdown, selectedFontName, japaneseOnly) {
        var fontFamilies = getFontFamilyMap(japaneseOnly);

        // 同じ一覧が入っていれば作り直さず、選択だけ変える / same list already in place: only change the selection
        if (familyDropdown._fontFamilyMap !== fontFamilies.map) {
            familyDropdown.removeAll();
            familyDropdown._fontFamilyMap = fontFamilies.map;
            for (var i = 0; i < fontFamilies.names.length; i++) familyDropdown.add("item", fontFamilies.names[i]);
        }

        var selectedFont = findTextFontByName(selectedFontName);
        var selectedFamily = selectedFont ? (selectedFont.family || selectedFont.name) : null;
        var selectedIndex = 0;
        for (var j = 0; selectedFamily && j < fontFamilies.names.length; j++) {
            if (fontFamilies.names[j] === selectedFamily) { selectedIndex = j; break; }
        }

        if (familyDropdown.items.length > 0) familyDropdown.selection = Math.min(selectedIndex, familyDropdown.items.length - 1);
    }

    /**
     * 選択中のファミリーに対応するスタイルのドロップダウンを作り直す
     * @param {DropDownList} styleDropdown - 対象のドロップダウン
     * @param {ListItem} familySelection - ファミリードロップダウンの選択項目
     * @param {string} selectedFontName - 選択状態にしたいフォント名
     * @returns {void}
     */
    function populateFontStyleDropdown(styleDropdown, familySelection, selectedFontName) {
        styleDropdown.removeAll();
        styleDropdown._fontStyleNames = [];

        if (!familySelection || !familySelection.parent || !familySelection.parent._fontFamilyMap) return;

        var familyName = familySelection.text;
        var styleEntries = familySelection.parent._fontFamilyMap[familyName] || [];
        var selectedIndex = 0;

        for (var i = 0; i < styleEntries.length; i++) {
            styleDropdown.add("item", styleEntries[i].style || styleEntries[i].name);
            styleDropdown._fontStyleNames.push(styleEntries[i].name);
            if (selectedFontName && styleEntries[i].name === selectedFontName) selectedIndex = i;
        }

        if (styleDropdown.items.length > 0) styleDropdown.selection = Math.min(selectedIndex, styleDropdown.items.length - 1);
    }

    /**
     * UIで選択されたファミリー＋スタイルから Illustrator 内部のフォント名を求める
     * @param {DropDownList} familyDropdown - ファミリーのドロップダウン
     * @param {DropDownList} styleDropdown - スタイルのドロップダウン
     * @returns {string|null} フォント名（決まらなければ null）
     */
    function getSelectedFontName(familyDropdown, styleDropdown) {
        if (!familyDropdown || !familyDropdown.selection || !styleDropdown || !styleDropdown.selection) return null;
        if (!styleDropdown._fontStyleNames) return null;
        return styleDropdown._fontStyleNames[styleDropdown.selection.index] || null;
    }

    /**
     * 文字列が和文文字（ひらがな・カタカナ・漢字）を含むかを判定する
     * @param {string} text - 対象の文字列
     * @returns {boolean} 含むなら true
     */
    function hasJapaneseCharacters(text) {
        if (!text) return false;
        return /[぀-ゟ゠-ヿ一-鿿]/.test(String(text));
    }

    /**
     * 和文フォントかどうかを判定する（AutoTouchType.jsx のロジックを流用）
     * @param {TextFont} textFont - 対象のフォント
     * @returns {boolean} 和文フォントなら true
     */
    function isJapaneseFont(textFont) {
        if (!textFont) return false;

        // メタデータが壊れたフォントでは識別子ごとに読み取りが失敗しうるため、1つずつ読む
        // A broken font can fail per identifier, so read them one at a time
        var identifierNames = ["name", "family", "fullName", "postScriptName"];
        var identifiers = [];
        for (var nameIndex = 0; nameIndex < identifierNames.length; nameIndex++) {
            try { identifiers.push(String(textFont[identifierNames[nameIndex]] || "")); } catch (eIdentifier) { }
        }

        // 明示的に除外（ラテン／意図しないゴシック系）/ Explicit exclusions (Latin / unintended Gothic variants)
        if (containsAnyKeyword(identifiers, JP_FONT_DENY_KEYWORDS)) return false;

        // 識別子に和文文字が含まれていれば和文 / A Japanese character in any identifier means Japanese
        for (var i = 0; i < identifiers.length; i++) {
            if (hasJapaneseCharacters(identifiers[i])) return true;
        }

        // キーワード判定（和文ファミリー・主要ブランド）/ Keyword-based heuristic (JP families and common brands)
        return containsAnyKeyword(identifiers, JP_FONT_KEYWORDS);
    }

    /**
     * 識別子のいずれかがキーワードのいずれかを含むかを判定する
     * @param {string[]} identifiers - 判定対象の文字列
     * @param {string[]} keywords - 探すキーワード
     * @returns {boolean} 1つでも一致すれば true
     */
    function containsAnyKeyword(identifiers, keywords) {
        for (var i = 0; i < keywords.length; i++) {
            if (!keywords[i]) continue;
            for (var j = 0; j < identifiers.length; j++) {
                if (identifiers[j].indexOf(keywords[i]) !== -1) return true;
            }
        }
        return false;
    }

    // =========================================
    // tabストップ / Tab stop
    // =========================================

    /**
     * 先頭テキストフレームの文字サイズを取得する
     * @param {Array<TextFrame>} textFrames - 対象のテキストフレーム配列
     * @returns {number} 文字サイズ（pt、取得できなければ DEFAULT_FONT_SIZE）
     */
    function getBaseFontSize(textFrames) {
        var fontSize = readFirstFrameNumber(textFrames, "characterAttributes", "size");
        return fontSize ? fontSize : DEFAULT_FONT_SIZE;
    }

    /**
     * 先頭テキストフレームの文字・段落属性を読む
     * @param {Array<TextFrame>} textFrames - 対象のテキストフレーム配列
     * @param {string} attributeGroup - "characterAttributes" または "paragraphAttributes"
     * @param {string} attributeName - 属性名（"size"、"spaceBefore" など）
     * @returns {*} 値（フレームが無い・読めなければ null）
     */
    function readFirstFrameAttribute(textFrames, attributeGroup, attributeName) {
        var frame = firstTextFrame(textFrames);
        if (!frame) return null;
        var attributeValue = null;
        /* 値が混在した範囲は読むと例外になることがある / reading a mixed range can throw */
        try { attributeValue = frame.textRange[attributeGroup][attributeName]; } catch (e) { }
        return (attributeValue === undefined) ? null : attributeValue;
    }

    /**
     * 先頭テキストフレームの数値の属性を読む（行送り・段落前後のアキなど）
     * @param {Array<TextFrame>} textFrames - 対象のテキストフレーム配列
     * @param {string} attributeGroup - "characterAttributes" または "paragraphAttributes"
     * @param {string} attributeName - 属性名
     * @returns {number|null} 値（pt、数値でなければ null）
     */
    function readFirstFrameNumber(textFrames, attributeGroup, attributeName) {
        var attributeValue = readFirstFrameAttribute(textFrames, attributeGroup, attributeName);
        return (typeof attributeValue === "number" && !isNaN(attributeValue)) ? attributeValue : null;
    }

    /**
     * 指定の位置と揃えでタブストップを生成する
     * @param {number} positionPt - タブストップの位置（pt）
     * @param {TabStopAlignment} alignment - 揃え種類
     * @returns {TabStopInfo} 生成したタブストップ
     */
    function makeTabStop(positionPt, alignment) {
        var tab = new TabStopInfo();
        tab.alignment = alignment;
        tab.position = positionPt;
        return tab;
    }

    /**
     * タブストップを指定内容だけに置き換える
     * 前の種類や元のリストのタブが残らないよう、フレーム全体と段落ごとにいったんすべて削除してから付加する
     * @param {TextFrame} frame - 対象のテキストフレーム
     * @param {Array<{position: number, alignment: TabStopAlignment}>} tabSpecs - 設定するタブストップ
     * @returns {void}
     */
    function setTabStops(frame, tabSpecs) {
        frame.textRange.paragraphAttributes.tabStops = [];
        var paragraphs = frame.paragraphs;
        for (var i = 0; i < paragraphs.length; i++) {
            /* 段落の取り出しは失敗しうるので、その段落だけ飛ばす / fetching a paragraph can fail; skip just that one */
            try { paragraphs[i].paragraphAttributes.tabStops = []; } catch (eClear) { }
        }
        if (tabSpecs.length === 0) return;
        frame.textRange.paragraphAttributes.tabStops = makeTabStops(tabSpecs);
    }

    /**
     * 位置と揃えの指定から、位置順の TabStopInfo の配列を作る
     * @param {Array<{position: number, alignment: TabStopAlignment}>} tabSpecs - タブストップの指定
     * @returns {TabStopInfo[]} 位置順のタブストップ
     */
    function makeTabStops(tabSpecs) {
        var sortedSpecs = sortByStringKeys(tabSpecs, function (tabSpec) { return numberSortKey(tabSpec.position); });
        var tabStops = [];
        for (var i = 0; i < sortedSpecs.length; i++) tabStops.push(makeTabStop(sortedSpecs[i].position, sortedSpecs[i].alignment));
        return tabStops;
    }

    // =========================================
    // プレビュー状態の保存・復元 / Preview snapshot & restore
    // =========================================

    /**
     * テキスト・タブストップ・段落書式・文字属性の現状を控える
     * 原本（originalContents・originalAttrsPerLine）はキャンセルで戻すためだけに使い、書き換えない。
     * 行頭マーカーはここで1回だけ外し、外した本文（bodyLines・bodyAttrsPerLine）を並べ替えとマーカーの付与に使う
     * @param {Array<TextFrame>} textFrames - 対象のテキストフレーム配列
     * @returns {Array<object>} フレームごとの控え
     */
    function captureFrameSnapshots(textFrames) {
        var frames = [];
        var linesPerFrame = [];
        for (var frameIndex = 0; frameIndex < textFrames.length; frameIndex++) {
            if (textFrames[frameIndex].typename !== "TextFrame") continue;
            frames.push(textFrames[frameIndex]);
            linesPerFrame.push(splitIntoLines(textFrames[frameIndex].contents));
        }
        // マーカーの判定は選択全体の行の並びも見る（手打ちの ABC・丸数字の21番以降）/ marker detection looks at the whole selection
        var markerLengthsPerFrame = measureListMarkers(linesPerFrame);

        var frameSnapshots = [];
        for (var i = 0; i < frames.length; i++) {
            frameSnapshots.push(captureFrameSnapshot(frames[i], linesPerFrame[i], markerLengthsPerFrame[i]));
        }
        return frameSnapshots;
    }

    /**
     * 1フレームの控えを取る
     * @param {TextFrame} frame - 対象のテキストフレーム
     * @param {string[]} originalLines - フレームの行
     * @param {number[]} markerLengths - 行ごとの行頭マーカーの文字数
     * @returns {object} 控え
     */
    function captureFrameSnapshot(frame, originalLines, markerLengths) {
        var bodyLines = [];
        for (var lineIndex = 0; lineIndex < originalLines.length; lineIndex++) {
            bodyLines.push(originalLines[lineIndex].substring(markerLengths[lineIndex]));
        }
        // 文字属性は全文字を1回だけ読み、本文の分はマーカーの文字数だけ先頭を除いて使う
        // Character attributes are read once; the body uses them minus the marker characters
        var originalAttrsPerLine = captureLineAttributes(frame);
        var bodyAttrsPerLine = [];
        for (var attrIndex = 0; attrIndex < originalAttrsPerLine.length; attrIndex++) {
            bodyAttrsPerLine.push(originalAttrsPerLine[attrIndex].slice(markerLengths[attrIndex] || 0));
        }
        return {
            frame: frame,
            originalContents: frame.contents,          // キャンセル用の原本 / original text, for Cancel
            originalLines: originalLines,
            markerLengths: markerLengths,
            originalAttrsPerLine: originalAttrsPerLine, // 行ごと・全文字の属性（キャンセル用）/ per-line attributes of every character, for Cancel
            bodyLines: bodyLines,                      // マーカーを外した本文（並べ替えの作業領域）/ marker-free body, the reorder work area
            bodyAttrsPerLine: bodyAttrsPerLine,        // 本文の文字の属性 / attributes of the body characters
            tabStops: captureTabStops(frame),
            paragraphTabStops: captureParagraphTabStops(frame), // 段落ごとのタブストップ（キャンセル用）/ per-paragraph tab stops, for Cancel
            paraFormat: captureParagraphFormat(frame)
        };
    }

    /**
     * タブストップを位置と揃えだけの配列にする
     * @param {TabStopInfo[]} tabStops - 読み取ったタブストップ
     * @returns {Array<{position: number, alignment: TabStopAlignment}>} 位置と揃え
     */
    function toTabSpecs(tabStops) {
        var tabSpecs = [];
        for (var i = 0; i < tabStops.length; i++) {
            tabSpecs.push({ position: tabStops[i].position, alignment: tabStops[i].alignment });
        }
        return tabSpecs;
    }

    /**
     * 段落ごとのタブストップを控える（プレビューは段落ごとに消すため、キャンセルではこれで戻す）
     * @param {TextFrame} frame - 対象のテキストフレーム
     * @returns {Array<(Array<{position: number, alignment: TabStopAlignment}>|null)>} 段落ごとのタブストップ（読めなかった段落は null）
     */
    function captureParagraphTabStops(frame) {
        var tabSpecsPerParagraph = [];
        var paragraphs = frame.paragraphs;
        for (var i = 0; i < paragraphs.length; i++) {
            var paragraphTabs = null;
            /* 段落の取り出しは失敗しうるので、その段落は控えない / fetching a paragraph can fail; keep nothing for it */
            try { paragraphTabs = paragraphs[i].paragraphAttributes.tabStops; } catch (e) { }
            tabSpecsPerParagraph.push(paragraphTabs ? toTabSpecs(paragraphTabs) : null);
        }
        return tabSpecsPerParagraph;
    }

    /**
     * 控えた段落ごとのタブストップを戻す（本文を原本へ戻したあと、段落の並びが同じときに呼ぶ）
     * @param {TextFrame} frame - 対象のテキストフレーム
     * @param {Array<(Array<{position: number, alignment: TabStopAlignment}>|null)>} tabSpecsPerParagraph - captureParagraphTabStops() の結果
     * @returns {void}
     */
    function restoreParagraphTabStops(frame, tabSpecsPerParagraph) {
        if (!tabSpecsPerParagraph) return;
        var paragraphs = frame.paragraphs;
        for (var i = 0; i < paragraphs.length && i < tabSpecsPerParagraph.length; i++) {
            if (!tabSpecsPerParagraph[i]) continue;
            /* キャンセル時の原状復帰が途中で止まらないよう、段落ごとに試す / try each paragraph so the rollback cannot stop halfway */
            try { paragraphs[i].paragraphAttributes.tabStops = makeTabStops(tabSpecsPerParagraph[i]); } catch (e) { }
        }
    }

    /**
     * フレームのタブストップを位置と揃えだけ控える
     * @param {TextFrame} frame - 対象のテキストフレーム
     * @returns {Array<{position: number, alignment: TabStopAlignment}>|null} タブストップ（読めなければ null）
     */
    function captureTabStops(frame) {
        var existingTabs = null;
        /* 段落ごとにタブが異なると読めないことがある / unreadable when paragraphs differ */
        try { existingTabs = frame.textRange.paragraphAttributes.tabStops; } catch (e) { }
        return existingTabs ? toTabSpecs(existingTabs) : null;
    }

    /**
     * 段落の書式（行送り・自動行送りとその値・揃え・段落前後のアキ・インデント）を控える
     * @param {TextFrame} frame - 対象のテキストフレーム
     * @returns {object} 属性名 → 値（読めなかった項目は持たない）
     */
    function captureParagraphFormat(frame) {
        var paragraphFormat = {};
        for (var i = 0; i < PARAGRAPH_FORMAT_ATTRIBUTES.length; i++) {
            var formatAttribute = PARAGRAPH_FORMAT_ATTRIBUTES[i];
            /* 混在した値は読むと例外になることがあるので、項目ごとに試す / a mixed value can throw, so try each item */
            try { paragraphFormat[formatAttribute.name] = frame.textRange[formatAttribute.group][formatAttribute.name]; } catch (e) { }
        }
        return paragraphFormat;
    }

    /**
     * 控えておいた原本の状態へ復元する（並べ替えも取り消す）
     * @param {Array<object>} frameSnapshots - captureFrameSnapshots() が返した控え
     * @returns {void}
     */
    function restoreFrameSnapshots(frameSnapshots) {
        for (var i = 0; i < frameSnapshots.length; i++) {
            var frameSnapshot = frameSnapshots[i];
            // contents の入れ直しは文字書式を初期化するため、変わっていなければ触らない
            // Reassigning contents resets the character formatting, so skip it when the text already matches
            if (frameSnapshot.frame.contents === frameSnapshot.originalContents) continue;
            frameSnapshot.frame.contents = frameSnapshot.originalContents;
            // マーカーを含む全文字の属性を戻す / restore every character, markers included
            restoreTrailingAttributes(frameSnapshot.frame, frameSnapshot.originalAttrsPerLine);
        }
        restoreFrameFormats(frameSnapshots);
        // フレーム全体の値では段落ごとに異なるタブストップを戻せないので、段落ごとに戻し直す
        // A frame-wide value cannot bring back tab stops that differ per paragraph, so restore them paragraph by paragraph
        for (var j = 0; j < frameSnapshots.length; j++) {
            restoreParagraphTabStops(frameSnapshots[j].frame, frameSnapshots[j].paragraphTabStops);
        }
    }

    /**
     * 控えから段落の書式とタブストップだけを戻す（本文と文字属性には触らない）
     * プレビューのたびに呼ぶため、フレーム単位の軽い書き込みだけで済ませる
     * @param {Array<object>} frameSnapshots - captureFrameSnapshots() が返した控え
     * @returns {void}
     */
    function restoreFrameFormats(frameSnapshots) {
        for (var i = 0; i < frameSnapshots.length; i++) {
            var frameSnapshot = frameSnapshots[i];
            var textRange = frameSnapshot.frame.textRange;
            if (frameSnapshot.tabStops !== null) textRange.paragraphAttributes.tabStops = makeTabStops(frameSnapshot.tabStops);

            // 段落の書式を控えの順に戻す。キャンセル時の原状復帰が途中で止まらないよう、項目ごとに試す
            // Restore in table order; try each item so one failure cannot abort the rest of the rollback
            for (var attrIndex = 0; attrIndex < PARAGRAPH_FORMAT_ATTRIBUTES.length; attrIndex++) {
                var formatAttribute = PARAGRAPH_FORMAT_ATTRIBUTES[attrIndex];
                var savedValue = frameSnapshot.paraFormat[formatAttribute.name];
                if (savedValue == null) continue;
                try { textRange[formatAttribute.group][formatAttribute.name] = savedValue; } catch (e) { }
            }
        }
    }

    // =========================================
    // 文字属性の退避・復元 / Character attributes snapshot & restore
    // =========================================
    // contents の再設定でフレーム全体の文字書式が初期化されるため、文字の属性を退避し復元する
    // Setting .contents resets the frame's character formatting, so the character attributes are snapshotted and restored.

    /**
     * 1文字分の主要な文字属性を控える
     * @param {CharacterAttributes} characterAttr - 対象の文字属性
     * @returns {object} 控えた属性
     */
    function snapshotCharAttributes(characterAttr) {
        var attributeSnapshot = {};
        var attributeNames = CHARACTER_SNAPSHOT_ATTRIBUTES;
        // 文字数ぶん繰り返す処理なので、まずは1つの try でまとめて読む（速い経路）
        // This runs once per character, so read everything in a single try first (fast path)
        try {
            for (var i = 0; i < attributeNames.length; i++) attributeSnapshot[attributeNames[i]] = characterAttr[attributeNames[i]];
            return attributeSnapshot;
        } catch (eBatch) { }
        // まとめて読めなかったときだけ属性ごとに読み直す（1つの失敗で控え全体を失わないように）
        // Fall back to one try per attribute so a single failure cannot discard the whole snapshot
        for (var j = 0; j < attributeNames.length; j++) {
            try { attributeSnapshot[attributeNames[j]] = characterAttr[attributeNames[j]]; } catch (eAttribute) { }
        }
        return attributeSnapshot;
    }

    /**
     * 控えた文字属性を1文字へ復元する
     * @param {CharacterAttributes} characterAttr - 復元先の文字属性
     * @param {object} attributeSnapshot - snapshotCharAttributes() が返した控え
     * @returns {void}
     */
    function restoreCharAttributes(characterAttr, attributeSnapshot) {
        if (!attributeSnapshot) return;
        var attributeNames = CHARACTER_SNAPSHOT_ATTRIBUTES;
        // 文字数ぶん繰り返す処理なので、まずは1つの try でまとめて書く（速い経路）
        // This runs once per character, so write everything in a single try first (fast path)
        try {
            for (var i = 0; i < attributeNames.length; i++) {
                if (attributeSnapshot[attributeNames[i]] != null) characterAttr[attributeNames[i]] = attributeSnapshot[attributeNames[i]];
            }
            return;
        } catch (eBatch) { }
        // まとめて書けなかったときだけ属性ごとに書き直す（1つの失敗で残りを巻き込まないように）
        // Fall back to one try per attribute so a single failure cannot skip the rest
        for (var j = 0; j < attributeNames.length; j++) {
            if (attributeSnapshot[attributeNames[j]] == null) continue;
            try { characterAttr[attributeNames[j]] = attributeSnapshot[attributeNames[j]]; } catch (eAttribute) { }
        }
    }

    /**
     * 各段落の全文字の文字属性を控える
     * @param {TextFrame} frame - 対象のテキストフレーム
     * @returns {Array<Array<object>>} 段落ごと・文字ごとの属性
     */
    function captureLineAttributes(frame) {
        var attrsPerParagraph = [];
        var paragraphs = frame.paragraphs;
        for (var paragraphIndex = 0; paragraphIndex < paragraphs.length; paragraphIndex++) {
            var paragraphAttrs = [];
            /* 段落の取り出しは失敗しうるので、その段落は空の控えにする / fetching a paragraph can fail; keep an empty entry for it */
            try {
                var paragraph = paragraphs[paragraphIndex];
                var characterCount = paragraph.contents.length;
                var characters = paragraph.characters; // ループの外で1度だけ取る / resolve once per paragraph
                for (var k = 0; k < characterCount; k++) paragraphAttrs.push(snapshotCharAttributes(characters[k].characterAttributes));
            } catch (e) { }
            attrsPerParagraph.push(paragraphAttrs);
        }
        return attrsPerParagraph;
    }

    /**
     * 控えた文字属性を、再構築後の段落の末尾の文字へ復元する（本文の文字数は不変なので末尾から数えて対応づける）
     * @param {TextFrame} frame - 対象のテキストフレーム
     * @param {Array<Array<object>>} attrsPerParagraph - 控えの bodyAttrsPerLine か originalAttrsPerLine
     * @returns {void}
     */
    function restoreTrailingAttributes(frame, attrsPerParagraph) {
        if (!attrsPerParagraph) return;
        var paragraphs = frame.paragraphs;
        for (var paragraphIndex = 0; paragraphIndex < paragraphs.length && paragraphIndex < attrsPerParagraph.length; paragraphIndex++) {
            var paragraphAttrs = attrsPerParagraph[paragraphIndex];
            if (!paragraphAttrs || paragraphAttrs.length === 0) continue;
            /* 段落の取り出しは失敗しうるので、その段落だけ飛ばす / fetching a paragraph can fail; skip just that one */
            try {
                var paragraph = paragraphs[paragraphIndex];
                var bodyStart = paragraph.contents.length - paragraphAttrs.length; // 本文は末尾 paragraphAttrs.length 文字 / body = last N characters
                if (bodyStart < 0) continue;
                var characters = paragraph.characters; // ループの外で1度だけ取る / resolve once per paragraph
                var characterCount = characters.length;
                for (var k = 0; k < paragraphAttrs.length && bodyStart + k < characterCount; k++) {
                    restoreCharAttributes(characters[bodyStart + k].characterAttributes, paragraphAttrs[k]);
                }
            } catch (e) { }
        }
    }

    /**
     * テキストフレームに対応する控えを探す
     * @param {Array<object>} frameSnapshots - captureFrameSnapshots() が返した控え
     * @param {TextFrame} frame - 対象のテキストフレーム
     * @returns {object|null} 対応する控え（なければ null）
     */
    function findFrameSnapshot(frameSnapshots, frame) {
        if (!frameSnapshots) return null;
        for (var i = 0; i < frameSnapshots.length; i++) {
            if (frameSnapshots[i].frame === frame) return frameSnapshots[i];
        }
        return null;
    }
})();
