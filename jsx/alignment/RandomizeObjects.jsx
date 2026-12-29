#target illustrator
#targetengine "MyScriptEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.RandomizeObjects
Meta-Default-language=ja
Name=位置・スケール・回転・不透明度・カラー・フォントをランダムに変化
Name[en]=Randomize position, scale, rotation, opacity, color and font
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=2.6.5
Release-Date=2025-08-03
Tags=alignment,整列
X-com.swwwitch-Script-Name=RandomizeObjects
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RandomizeObjects.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RandomizeObjects.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/nba8235fe91b2
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/RandomizeObjects.jsx
Description-BEGIN
[ja]
選択したオブジェクトの位置・スケール・回転・不透明度・塗りカラー・フォントをランダムに変化させ、ダイアログ上で即時プレビューしながら調整します。
［中央に集める］［重なりを避ける］による再配置にも対応します。
[en]
Randomizes the position, scale, rotation, opacity, fill color and font of the selected objects, with an immediate preview in the dialog.
It can also regroup them with "gather to center" and "avoid overlap".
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
    "Version": "2.6.5",
    "Name": "位置・スケール・回転・不透明度・カラー・フォントをランダムに変化",
    "X-com.swwwitch-Script-Name": "RandomizeObjects",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RandomizeObjects.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RandomizeObjects.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/nba8235fe91b2",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/RandomizeObjects.jsx"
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

    /* チェックをONにしたときに自動入力する値 / Value filled in when a checkbox is turned on */
    var DEFAULT_RANGE_VALUE = 20;

    /* 移動距離の欄に出す単位（内部の計算は常にpt）/ Unit shown in the distance fields (values are always pt) */
    var DISTANCE_UNIT_SUFFIX = " pt";

    /* 回転角の上限（°）/ Maximum rotation angle (deg) */
    var ROTATE_RANGE_MAX = 180;

    /* 不透明度の振れ幅の上限（%）/ Maximum opacity variation (%) */
    var OPACITY_RANGE_MAX = 100;

    /* ［重なりを避ける］の重なり判定に使う余白（pt）/ Padding used by the avoid-overlap test (pt) */
    var OVERLAP_PADDING = 5;

    /* ［重なりを避ける］で移動距離が未指定のときの基準範囲（pt）/ Fallback move range when no distance is entered (pt) */
    var OVERLAP_BASE_RANGE = 50;

    /* ［重なりを避ける］で移動範囲を広げる上限倍率 / Maximum factor the move range is widened by */
    var OVERLAP_MAX_SCALE_FACTOR = 20;

    /* ［重なりを避ける］の1オブジェクトあたりの試行回数 / Placement attempts per object */
    var OVERLAP_ATTEMPTS_PER_ITEM = 300;

    /* 完全シャッフルで生成するCMYKのK上限（暗くなりすぎるのを防ぐ）/ Upper bound of K generated by full shuffle */
    var FULL_SHUFFLE_MAX_BLACK = 30;

    /* ［CMYKランダム］の値の範囲（%）。単色は1版の値、2色は各版の値と2版の合計 / Ranges for "CMYK Random": one ink alone, or each ink and the total of two */
    var RANDOM_SINGLE_INK_MIN = 40;
    var RANDOM_SINGLE_INK_MAX = 100;
    var RANDOM_PAIR_INK_MIN   = 20;
    var RANDOM_PAIR_INK_MAX   = 100;
    var RANDOM_PAIR_TOTAL_MIN = 60;
    var RANDOM_PAIR_TOTAL_MAX = 200;

    /* ［CMYKランダム］で使う版の組み合わせ（等確率で1つ選ぶ）。C・M・Y・K の単色か2色で、3色以上は混ぜない
       Ink combinations for "CMYK Random", picked with equal odds: C, M, Y or K alone or any two (never three or more) */
    var RANDOM_CMYK_INK_PATTERNS = [
        ["cyan"], ["magenta"], ["yellow"], ["black"],
        ["cyan", "magenta"], ["cyan", "yellow"], ["cyan", "black"],
        ["magenta", "yellow"], ["magenta", "black"], ["yellow", "black"]
    ];

    /* 環境にないフォントや書き込めないフォントを引いたときに引き直す回数 / How many times to redraw when an unusable font comes up */
    var FONT_PICK_ATTEMPTS = 5;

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
        "源ノ角", "源ノ明"  
    ];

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

    var NUMERIC_FIELD_CHARS    = 5;                /* 数値入力欄の文字数（＝最小幅）/ width of a numeric field, in characters */
    var SCALE_LABEL_WIDTH      = 60;               /* スケールパネルのラベル幅 / label width in the scale panel */
    var OPTIONS_LABEL_WIDTH    = 80;               /* オプションパネルのラベル幅 / label width in the options panel */
    var REPOSITION_BUTTON_SIZE = [120, 24];        /* 再配置ボタンのサイズ / size of the repositioning buttons */

    /**
     * ラベル付きパネルを生成する（共通レイアウト適用）
     * @param {Window|Group} parentContainer - 追加先
     * @param {string} panelTitle - パネルの見出し
     * @returns {Panel} 生成したパネル
     */
    function addPanel(parentContainer, panelTitle) {
        var createdPanel = parentContainer.add("panel");
        createdPanel.text = panelTitle;
        /* 縦に並ぶチェックボックス行を詰める / Tighter spacing for the stacked checkbox rows */
        setupPanel(createdPanel, 6);
        return createdPanel;
    }

    /**
     * 縦並びのカラムを生成する（パネルを積む用）
     * @param {Group} parentRow - 追加先の行グループ
     * @returns {Group} 生成したカラム
     */
    function addPanelColumn(parentRow) {
        var createdColumn = parentRow.add("group");
        createdColumn.orientation = "column";
        createdColumn.alignChildren = ["fill", "top"];
        createdColumn.spacing = WINDOW_SPACING;
        return createdColumn;
    }

    /**
     * チェックボックス＋数値入力欄の行を生成する
     * @param {Panel|Group} parentContainer - 追加先
     * @param {string} rowLabel - チェックボックスのラベル
     * @param {number} labelWidth - ラベル幅（0以下なら指定しない）
     * @param {string} unitSuffix - 入力欄の中で数値に続ける単位（例 " pt"・"%"。不要なら空文字）
     * @param {string} [tooltipText] - チェックボックスと入力欄に付けるツールチップ
     * @returns {object} { check: Checkbox, field: EditText }
     */
    function addNumericFieldRow(parentContainer, rowLabel, labelWidth, unitSuffix, tooltipText) {
        var numericFieldRow = parentContainer.add("group");
        setupRow(numericFieldRow, "left", 6);

        var rangeCheckbox = numericFieldRow.add("checkbox", undefined, rowLabel);
        if (labelWidth > 0) rangeCheckbox.preferredSize.width = labelWidth;
        if (tooltipText) rangeCheckbox.helpTip = tooltipText;

        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var stepperInputGroup = numericFieldRow.add("group");
        stepperInputGroup.orientation = "row";
        stepperInputGroup.alignChildren = ["left", "center"];
        stepperInputGroup.spacing = 0;
        stepperInputGroup.margins = 0;

        var rangeField;
        /* 振れ幅なので0未満にしない。増減後は手入力と同じ処理（連動・スライダー・プレビュー）を通す。onChanging は bindNumericField() で結線
           ranges stay at 0 or more; after stepping, run the same handler as typing (link, slider and preview) */
        var stepperGroup = addStepper(stepperInputGroup, function () { return rangeField; }, {
            min: 0,
            unit: unitSuffix,
            onStep: function (numberInput) { if (numberInput.onChanging) numberInput.onChanging(); }
        });
        rangeField = stepperInputGroup.add("edittext", undefined, "0" + unitSuffix);
        rangeField.characters = NUMERIC_FIELD_CHARS;
        rangeField.stepperGroup = stepperGroup;
        rangeField.unitSuffix = unitSuffix; /* setRangeFieldValue() で単位を付けて書き込む / used by setRangeFieldValue() */
        if (tooltipText) rangeField.helpTip = tooltipText;
        /* ↑↓キーも∧∨と同じ処理で増減する / arrow keys share the stepper's logic */
        bindSteppedArrowKeys(rangeField, stepperGroup);

        /* 初期状態はOFF・入力欄はディム / Every row starts unchecked and dimmed */
        setRangeFieldEnabled(rangeField, false);

        return { check: rangeCheckbox, field: rangeField };
    }

    /**
     * 数値入力欄に、欄の単位を付けて値を書き込む（「20 pt」「50%」の形）
     * @param {EditText} rangeField - addNumericFieldRow() で作った入力欄
     * @param {number} value - 書き込む数値
     * @returns {void}
     */
    function setRangeFieldValue(rangeField, value) {
        rangeField.text = String(value) + (rangeField.unitSuffix || "");
    }

    /**
     * 数値入力欄の有効／無効を、左の∧∨ごと切り替える（∧∨は自作描画なので描き直してディム表示をそろえる）
     * @param {EditText} rangeField - addNumericFieldRow() で作った入力欄
     * @param {boolean} isEnabled - 有効にするなら true
     * @returns {void}
     */
    function setRangeFieldEnabled(rangeField, isEnabled) {
        rangeField.enabled = isEnabled;
        rangeField.stepperGroup.enabled = isEnabled;
        redrawSteppersIn(rangeField.stepperGroup);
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
            title: { ja: "ランダム化", en: "Randomize" }
        },
        panel: {
            distance: { ja: "移動距離", en: "Distance" },
            color: { ja: "カラー", en: "Color" },
            scale: { ja: "スケール", en: "Scale" },
            options: { ja: "オプション", en: "Options" },
            font: { ja: "フォント", en: "Font" }
        },
        checkbox: {
            horizontal: { ja: "横", en: "Horizontal" },
            vertical: { ja: "縦", en: "Vertical" },
            width: { ja: "幅", en: "Width" },
            height: { ja: "高さ", en: "Height" },
            rotate: { ja: "回転", en: "Rotate" },
            opacity: { ja: "不透明度", en: "Opacity" },
            randomFont: { ja: "オブジェクトごとに変更", en: "Change per object" },
            japaneseOnly: { ja: "和文フォントに限定", en: "Japanese only" },
            excludeKana: { ja: "かなフォントを除く", en: "Exclude kana fonts" }
        },
        radio: {
            colorNone: { ja: "なし", en: "None" },
            colorShuffle: { ja: "シャッフル", en: "Shuffle" },
            colorFullShuffle: { ja: "完全シャッフル", en: "Full Shuffle" },
            colorCmykRange: { ja: "CMYKランダム", en: "CMYK Random" }
        },
        tooltip: {
            distanceHorizontal: {
                ja: "指定した値の範囲で、左右にランダムに動かします。",
                en: "Moves each object left or right by a random amount up to this value."
            },
            distanceVertical: {
                ja: "指定した値の範囲で、上下にランダムに動かします。",
                en: "Moves each object up or down by a random amount up to this value."
            },
            distanceLink: { ja: "横と同じ値を縦にも使います。", en: "Uses the horizontal value for the vertical one too." },
            gatherCenter: {
                ja: "選択範囲の中心へオブジェクトを寄せ集めます。",
                en: "Pulls the objects together toward the centre of the selection."
            },
            avoidOverlap: {
                ja: "オブジェクトどうしが重ならない位置へ散らします。十分な余白がないと完全には解消できません。",
                en: "Spreads the objects so they no longer overlap. Without enough room some overlaps may remain."
            },
            colorNone: { ja: "塗りカラーは変更しません。", en: "Leaves the fill colors alone." },
            colorShuffle: {
                ja: "選択内にある塗りカラーどうしを入れ替えます。",
                en: "Swaps the existing fill colors among the selected objects."
            },
            colorFullShuffle: {
                ja: "塗りカラーを入れ替えたうえで、同じ色が隣り合わないように並べ替えます。",
                en: "Swaps the fill colors and avoids leaving the same color side by side."
            },
            colorCmykRange: {
                ja: "C・M・Y・Kの単色（{singleMin}〜{singleMax}%）か2色の掛け合わせ（各{pairMin}〜{pairMax}%、合計{totalMin}〜{totalMax}%）をランダムに塗ります。",
                en: "Fills each object at random with C, M, Y or K alone ({singleMin}-{singleMax}%) or two of them mixed ({pairMin}-{pairMax}% each, {totalMin}-{totalMax}% in total)."
            },
            scaleWidth: { ja: "指定した％の範囲で幅をランダムに変えます。", en: "Varies the width randomly within this percentage." },
            scaleHeight: { ja: "指定した％の範囲で高さをランダムに変えます。", en: "Varies the height randomly within this percentage." },
            scaleLink: {
                ja: "幅と同じ値を高さにも使い、縦横比を保ちます。",
                en: "Uses the width value for the height too, keeping the aspect ratio."
            },
            rotate: { ja: "指定した角度の範囲でランダムに回転します。", en: "Rotates each object randomly within this angle." },
            opacity: { ja: "指定した％の範囲で不透明度をランダムに変えます。", en: "Varies the opacity randomly within this percentage." },
            randomFont: {
                ja: "テキストオブジェクトごとに、フォントを1つ選んで入れ替えます。",
                en: "Swaps each text object to one randomly picked font."
            },
            japaneseOnly: { ja: "入れ替え先を和文フォントだけに絞ります。", en: "Limits the replacement fonts to Japanese fonts." },
            excludeKana: {
                ja: "漢字を持たないかなフォント（MLチョコレート・ほんまるかな など）を入れ替え先から外します。",
                en: "Leaves out kana-only fonts without kanji (such as ML Chocolate and Hommaru Kana)."
            },
            random: {
                ja: "現在の設定でランダム化をやり直します。押すたびに結果が変わります。",
                en: "Re-randomizes with the current settings. Each press gives a different result."
            },
            reset: { ja: "実行前の状態に戻します。", en: "Restores the state before any randomizing." },
            /* ステップボタン用 / for the stepper */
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
            gatherCenter: { ja: "中央に集める", en: "Gather to Center" },
            avoidOverlap: { ja: "重なりを避ける", en: "Avoid Overlap" },
            random: { ja: "ランダム", en: "Random" },
            reset: { ja: "リセット", en: "Reset" },
            cancel: { ja: "キャンセル", en: "Cancel" },
            ok: { ja: "OK", en: "OK" }
        },
        alert: {
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            noSelection: { ja: "オブジェクトが選択されていません。", en: "No object is selected." },
            needTwoObjects: { ja: "2つ以上のオブジェクトを選択してください", en: "Select two or more objects." },
            needSelection: { ja: "オブジェクトを選択してください", en: "Select at least one object." },
            noFillTarget: { ja: "塗りカラーを適用できる対象が見つかりませんでした", en: "Found no object that accepts a fill color." },
            noJapaneseFonts: { ja: "和文フォントが見つかりません。", en: "No Japanese fonts were found." },
            overlapFailed: {
                ja: "十分な距離を確保できず、完全に非重複で配置できませんでした。",
                en: "Could not place every object without overlaps."
            },
            forceError: { ja: "強制処理中にエラーが発生しました: ", en: "An error occurred during repositioning: " },
            colorError: { ja: "カラーシャッフル中にエラーが発生しました: ", en: "An error occurred while shuffling fillColors: " },
            randomError: { ja: "ランダム処理中にエラーが発生しました: ", en: "An error occurred while randomizing: " },
            resetError: { ja: "リセット処理中にエラーが発生しました: ", en: "An error occurred while resetting: " },
            genericError: { ja: "エラーが発生しました：", en: "An error occurred: " }
        }
    };

    // =========================================
    // 入力欄・スライダーの連動 / Field and slider bindings
    // =========================================

    /* スライダーと入力欄の相互同期が二重に走るのを防ぐフラグ / Guard against feedback between slider and field */
    var isSyncingSlider = false;

    /**
     * チェックボックスと数値入力欄を結び付ける
     * @param {Checkbox} rangeCheckbox - 対象のチェックボックス
     * @param {EditText} rangeField - 対象の入力欄
     * @param {object} [fieldOptions] - { linkToggle: Group, linkedField: EditText, slider: Slider, sliderMax: number, fillDefaultOnEnable: boolean, onChange: function }
     * @returns {void}
     */
    function bindNumericField(rangeCheckbox, rangeField, fieldOptions) {
        fieldOptions = fieldOptions || {};

        /**
         * 連動ONのとき、もう一方の入力欄へ値を写す
         * @returns {void}
         */
        function syncLinkedField() {
            if (fieldOptions.linkedField && fieldOptions.linkToggle && fieldOptions.linkToggle.value) {
                fieldOptions.linkedField.text = rangeField.text;
            }
        }

        /**
         * 入力値をスライダーへ反映する
         * @returns {void}
         */
        function syncSlider() {
            if (!fieldOptions.slider || isSyncingSlider) return;
            syncSliderFromField(fieldOptions.slider, rangeField, fieldOptions.sliderMax);
        }

        /**
         * 入力値が変わったときに、連動・スライダー・プレビューをまとめて更新する
         * @returns {void}
         */
        function handleValueChange() {
            syncLinkedField();
            syncSlider();
            if (fieldOptions.onChange) fieldOptions.onChange();
        }

        rangeCheckbox.onClick = function () {
            setRangeFieldEnabled(rangeField, rangeCheckbox.value);
            /* ONにしたときだけ既定値を入れる（ここではプレビューを走らせない）/ Fill the default on enable only; no preview here */
            if (rangeCheckbox.value && fieldOptions.fillDefaultOnEnable) {
                setRangeFieldValue(rangeField, DEFAULT_RANGE_VALUE);
                syncLinkedField();
                syncSlider();
            }
        };

        rangeField.onChanging = handleValueChange;
    }

    /**
     * スライダーを数値入力欄とチェックボックスに結び付ける
     * @param {Slider} rangeSlider - 対象のスライダー
     * @param {Checkbox} rangeCheckbox - 対応するチェックボックス
     * @param {EditText} rangeField - 対応する入力欄
     * @param {function} onChange - 値が変わったときに呼ぶ処理
     * @returns {void}
     */
    function bindSlider(rangeSlider, rangeCheckbox, rangeField, onChange) {
        rangeSlider.onChanging = function () {
            if (isSyncingSlider) return;

            /* スライダー操作で自動ON（onClickは呼ばず、入力値の上書きを防ぐ）/ Turn the checkbox on without firing onClick */
            rangeCheckbox.value = true;
            setRangeFieldEnabled(rangeField, true);

            isSyncingSlider = true;
            setRangeFieldValue(rangeField, Math.round(rangeSlider.value));
            isSyncingSlider = false;

            onChange();
        };
    }

    /**
     * スライダーの値を入力欄に合わせる（スライダーの範囲に収める）
     * @param {Slider} rangeSlider - 対象のスライダー
     * @param {EditText} rangeField - 対応する入力欄
     * @param {number} maxValue - スライダーの上限値
     * @returns {void}
     */
    function syncSliderFromField(rangeSlider, rangeField, maxValue) {
        var fieldValue = parseFloat(rangeField.text);
        if (isNaN(fieldValue)) fieldValue = 0;
        if (fieldValue < 0) fieldValue = 0;
        if (fieldValue > maxValue) fieldValue = maxValue;
        isSyncingSlider = true;
        rangeSlider.value = fieldValue;
        isSyncingSlider = false;
    }

    // =========================================
    // 状態の記録と復元 / Capturing and restoring item states
    // =========================================

    /**
     * オブジェクト1つ分の状態を作る
     * @param {PageItem} pageItem - 対象のオブジェクト
     * @param {number[]} position - 基準の位置
     * @param {number} opacity - 基準の不透明度
     * @returns {object} 位置・不透明度と、プレビューで掛けた変形量を持つ状態
     */
    function createItemState(pageItem, position, opacity) {
        return {
            item: pageItem,
            position: [position[0], position[1]],
            opacity: opacity,
            /* プレビューで掛けた変形量（打ち消し用）/ Transforms applied by the preview, kept so they can be undone */
            appliedRotation: 0,
            appliedScaleX: 100,
            appliedScaleY: 100
        };
    }

    /**
     * 選択オブジェクトの現在の状態を記録する
     * @param {PageItem[]} targetItems - 対象のオブジェクト配列
     * @returns {Array<object>} 位置・不透明度と、プレビューで掛けた変形量を持つ状態の配列
     */
    function captureItemStates(targetItems) {
        var itemStates = [];
        for (var i = 0; i < targetItems.length; i++) {
            var pageItem = targetItems[i];
            itemStates.push(createItemState(pageItem, pageItem.position,
                (pageItem.opacity !== undefined) ? pageItem.opacity : 100));
        }
        return itemStates;
    }

    /**
     * 記録した状態を複製する（プレビュー用の基準を独立させる。変形量は持ち越さない）
     * @param {Array<object>} itemStates - 複製元の状態配列
     * @returns {Array<object>} 複製した状態配列
     */
    function cloneItemStates(itemStates) {
        var clonedStates = [];
        for (var i = 0; i < itemStates.length; i++) {
            clonedStates.push(createItemState(itemStates[i].item, itemStates[i].position, itemStates[i].opacity));
        }
        return clonedStates;
    }

    /**
     * 記録した状態へオブジェクトを戻す
     * @param {Array<object>} itemStates - 復元する状態配列
     * @param {boolean} [doRedraw] - 復元後に再描画するか（省略時は true）
     * @returns {void}
     */
    function restoreItemStates(itemStates, doRedraw) {
        for (var i = 0; i < itemStates.length; i++) {
            var itemState = itemStates[i];
            try {
                undoAppliedTransforms(itemState);
                itemState.item.position = [itemState.position[0], itemState.position[1]];
                if (itemState.opacity !== undefined) itemState.item.opacity = itemState.opacity;
            } catch (e) {
                /* ロックされたオブジェクトなどは戻せないので、残りの復元を続ける / Keep restoring the remaining objects */
            }
        }
        if (doRedraw !== false) app.redraw();
    }

    /**
     * プレビューで掛けた回転・拡大縮小を打ち消す
     * @param {object} itemState - 対象の状態
     * @returns {void}
     */
    function undoAppliedTransforms(itemState) {
        /* 掛けた順（拡大縮小 → 回転）の逆で戻す / Undo in reverse order: rotation first, then scaling */
        if (itemState.appliedRotation) {
            itemState.item.rotate(-itemState.appliedRotation);
            itemState.appliedRotation = 0;
        }
        if (itemState.appliedScaleX !== 100 || itemState.appliedScaleY !== 100) {
            itemState.item.resize(10000 / itemState.appliedScaleX, 10000 / itemState.appliedScaleY);
            itemState.appliedScaleX = 100;
            itemState.appliedScaleY = 100;
        }
    }

    /**
     * 移動後のオブジェクトに合わせて、状態が持つ位置を取り直す
     * @param {object} itemState - 更新する状態
     * @returns {void}
     */
    function refreshItemPosition(itemState) {
        itemState.position = [itemState.item.position[0], itemState.item.position[1]];
    }

    // =========================================
    // 再配置 / Repositioning
    // =========================================

    /**
     * 状態の配列を順に処理する
     * @param {Array<object>} itemStates - 対象の状態配列
     * @param {function} applyToItemState - 各状態に対して行う処理
     * @returns {void}
     */
    function eachItemState(itemStates, applyToItemState) {
        try {
            for (var i = 0; i < itemStates.length; i++) {
                applyToItemState(itemStates[i]);
            }
        } catch (e) {
            /* ロックされたオブジェクトなどは変更できないため、以降の処理を打ち切る / Stop when an object cannot be changed */
        }
    }

    /**
     * -1〜1 の乱数を返す（振れ幅の計算用）
     * @returns {number} -1以上1未満の乱数
     */
    function randomSignedRatio() {
        return Math.random() * 2 - 1;
    }

    /**
     * 元の位置の周辺へランダムに動かしつつ、重ならない配置を探す（他スクリプトへ流用しやすい形）
     * 置ききれた場合は、その配置を状態の新しい基準にする
     * @param {Array<object>} itemStates - 対象オブジェクトの状態配列
     * @param {object} [placementOptions] - { baseX: number, baseY: number, padding: number, maxScaleFactor: number, attemptsPerItem: number }
     * @returns {object} { success: boolean, scaleFactor: number, placedCount: number, baseX: number, baseY: number }
     */
    function placeItemsAvoidOverlap(itemStates, placementOptions) {
        placementOptions = placementOptions || {};
        var padding = (placementOptions.padding !== undefined) ? placementOptions.padding : OVERLAP_PADDING;
        var maxScaleFactor = (placementOptions.maxScaleFactor !== undefined) ? placementOptions.maxScaleFactor : OVERLAP_MAX_SCALE_FACTOR;
        var attemptsPerItem = (placementOptions.attemptsPerItem !== undefined) ? placementOptions.attemptsPerItem : OVERLAP_ATTEMPTS_PER_ITEM;

        /* 範囲が未指定・不正なら既定値へ寄せる / Fall back when the range is missing or invalid */
        var baseX = parseFloat(placementOptions.baseX);
        var baseY = parseFloat(placementOptions.baseY);
        if (isNaN(baseX) || baseX <= 0) baseX = OVERLAP_BASE_RANGE;
        if (isNaN(baseY) || baseY <= 0) baseY = OVERLAP_BASE_RANGE;

        if (!itemStates || itemStates.length === 0) {
            return { success: false, scaleFactor: 1, placedCount: 0, baseX: baseX, baseY: baseY };
        }

        /* 置ききれなければ移動範囲を段階的に広げる / Widen the range step by step until everything fits */
        for (var scaleFactor = 1; scaleFactor <= maxScaleFactor; scaleFactor++) {
            var placedBounds = tryPlaceWithoutOverlap(itemStates, baseX * scaleFactor, baseY * scaleFactor, padding, attemptsPerItem);
            if (!placedBounds) continue;

            /* 置ききれた配置を新しい基準にする（次のプレビューで元に戻らないように）/ Keep the placement as the new base */
            for (var i = 0; i < itemStates.length; i++) {
                refreshItemPosition(itemStates[i]);
            }
            return { success: true, scaleFactor: scaleFactor, placedCount: placedBounds.length, baseX: baseX, baseY: baseY };
        }

        return { success: false, scaleFactor: maxScaleFactor, placedCount: 0, baseX: baseX, baseY: baseY };
    }

    /**
     * 指定した移動範囲で、重ならない配置を1巡試す
     * @param {Array<object>} itemStates - 対象オブジェクトの状態配列
     * @param {number} rangeX - 横方向の移動範囲（pt）
     * @param {number} rangeY - 縦方向の移動範囲（pt）
     * @param {number} padding - 重なり判定に加える余白（pt）
     * @param {number} attemptsPerItem - 1オブジェクトあたりの試行回数
     * @returns {Array<number[]>} 置けた領域の配列（1つでも置けなければ null）
     */
    function tryPlaceWithoutOverlap(itemStates, rangeX, rangeY, padding, attemptsPerItem) {
        var placedBounds = [];

        for (var i = 0; i < itemStates.length; i++) {
            var itemState = itemStates[i];
            var placed = false;

            for (var attempt = 0; attempt < attemptsPerItem; attempt++) {
                itemState.item.position = [
                    itemState.position[0] + randomSignedRatio() * rangeX,
                    itemState.position[1] + randomSignedRatio() * rangeY
                ];

                var bounds = itemState.item.visibleBounds;
                if (!overlapsPlacedBounds(bounds, placedBounds, padding)) {
                    placedBounds.push(bounds);
                    placed = true;
                    break;
                }
            }

            if (!placed) return null;
        }

        return placedBounds;
    }

    /**
     * 配置済みの領域と重なっているか判定する
     * @param {number[]} bounds - 判定する領域 [左,上,右,下]
     * @param {Array<number[]>} placedBounds - 配置済み領域の配列
     * @param {number} padding - 重なり判定に加える余白
     * @returns {boolean} 重なっていれば true
     */
    function overlapsPlacedBounds(bounds, placedBounds, padding) {
        for (var i = 0; i < placedBounds.length; i++) {
            var otherBounds = placedBounds[i];
            if (!(bounds[2] + padding < otherBounds[0] ||
                  bounds[0] - padding > otherBounds[2] ||
                  bounds[1] + padding < otherBounds[3] ||
                  bounds[3] - padding > otherBounds[1])) {
                return true;
            }
        }
        return false;
    }

    /**
     * 対象オブジェクトを全体の中心へ集める
     * @param {Array<object>} itemStates - 対象オブジェクトの状態配列
     * @returns {void}
     */
    function gatherItemsToCenter(itemStates) {
        /* visibleBounds は重い読み取りなので、1オブジェクトにつき1回だけにする / visibleBounds is expensive, so read it once per object */
        var itemBoundsList = [];
        var left = Infinity, top = -Infinity, right = -Infinity, bottom = Infinity;

        for (var i = 0; i < itemStates.length; i++) {
            var bounds = itemStates[i].item.visibleBounds;
            itemBoundsList.push(bounds);
            if (bounds[0] < left) left = bounds[0];
            if (bounds[1] > top) top = bounds[1];
            if (bounds[2] > right) right = bounds[2];
            if (bounds[3] < bottom) bottom = bounds[3];
        }

        var centerX = (left + right) / 2;
        var centerY = (top + bottom) / 2;

        for (var j = 0; j < itemStates.length; j++) {
            var itemState = itemStates[j];
            var itemBounds = itemBoundsList[j];
            var shiftX = centerX - (itemBounds[0] + itemBounds[2]) / 2;
            var shiftY = centerY - (itemBounds[1] + itemBounds[3]) / 2;

            itemState.item.position = [itemState.item.position[0] + shiftX, itemState.item.position[1] + shiftY];
            /* 集めた位置を新しい基準にする / Treat the gathered position as the new base */
            refreshItemPosition(itemState);
        }
    }

    // =========================================
    // 塗りカラー / Fill colors
    // =========================================

    /**
     * カラーオブジェクトを複製する（参照の使い回しによる巻き添え変更を防ぐ）
     * @param {object} sourceColor - 複製元のカラー
     * @returns {object} 複製したカラー（複製できない種類はそのまま返す）
     */
    function cloneColor(sourceColor) {
        if (!sourceColor) return null;

        if (sourceColor.typename === "RGBColor") {
            var rgbColor = new RGBColor();
            rgbColor.red = sourceColor.red;
            rgbColor.green = sourceColor.green;
            rgbColor.blue = sourceColor.blue;
            return rgbColor;
        }
        if (sourceColor.typename === "CMYKColor") {
            var cmykColor = new CMYKColor();
            cmykColor.cyan = sourceColor.cyan;
            cmykColor.magenta = sourceColor.magenta;
            cmykColor.yellow = sourceColor.yellow;
            cmykColor.black = sourceColor.black;
            return cmykColor;
        }
        if (sourceColor.typename === "GrayColor") {
            var grayColor = new GrayColor();
            grayColor.gray = sourceColor.gray;
            return grayColor;
        }
        /* スポットカラーやグラデーションなどは参照のまま使い回して問題ない / Spot, gradient, and pattern colors are safe to reuse */
        return sourceColor;
    }

    /**
     * 配列をシャッフルした複製を返す
     * @param {Array} sourceList - 元の配列
     * @returns {Array} シャッフルした新しい配列
     */
    function shuffleArray(sourceList) {
        var shuffled = sourceList.slice();
        for (var i = shuffled.length - 1; i > 0; i--) {
            var j = Math.floor(Math.random() * (i + 1));
            var swapValue = shuffled[i];
            shuffled[i] = shuffled[j];
            shuffled[j] = swapValue;
        }
        return shuffled;
    }

    /**
     * 塗りカラーを読み書きできる対象を返す（グループは中を再帰的に探す）
     * @param {PageItem} pageItem - 対象のオブジェクト
     * @returns {object} 塗りカラーを持つオブジェクト（見つからなければ null）
     */
    function getFillTarget(pageItem) {
        if (!pageItem) return null;

        try {
            if (pageItem.typename === "PathItem" || pageItem.typename === "TextFrame") return pageItem;
            if (pageItem.typename === "CompoundPathItem") {
                return (pageItem.pathItems && pageItem.pathItems.length > 0) ? pageItem.pathItems[0] : null;
            }
            if (pageItem.typename === "GroupItem" && pageItem.pageItems) {
                for (var i = 0; i < pageItem.pageItems.length; i++) {
                    var fillTarget = getFillTarget(pageItem.pageItems[i]);
                    if (fillTarget) return fillTarget;
                }
            }
        } catch (e) {
            /* グラフやプラグインオブジェクトなど、たどれないものは対象外にして次へ / Skip items that cannot be inspected */
        }
        return null;
    }

    /**
     * 対象から塗りカラーを取得する
     * @param {object} fillTarget - getFillTarget が返したオブジェクト
     * @returns {object} 塗りカラー（取得できなければ null）
     */
    function getFillColor(fillTarget) {
        if (!fillTarget) return null;
        try {
            if (fillTarget.typename === "TextFrame") return fillTarget.textRange.characterAttributes.fillColor;
            return fillTarget.filled ? fillTarget.fillColor : null;
        } catch (e) {
            return null;
        }
    }

    /**
     * 対象へ塗りカラーを適用する
     * @param {object} fillTarget - getFillTarget が返したオブジェクト
     * @param {object} fillColor - 適用するカラー
     * @param {boolean} [forceFill] - 塗りなしのパスを塗りありにするか
     * @returns {boolean} 適用できたら true
     */
    function applyFillColor(fillTarget, fillColor, forceFill) {
        if (!fillTarget || !fillColor) return false;
        try {
            if (fillTarget.typename === "TextFrame") {
                fillTarget.textRange.characterAttributes.fillColor = fillColor;
                return true;
            }
            if (forceFill && fillTarget.typename === "PathItem" && !fillTarget.filled) fillTarget.filled = true;
            if (fillTarget.filled) {
                fillTarget.fillColor = fillColor;
                return true;
            }
        } catch (e) {
            return false;
        }
        return false;
    }

    /**
     * 選択オブジェクトの塗りカラーを入れ替える
     * @param {PageItem[]} selectedItems - 対象の選択オブジェクト
     * @returns {void}
     */
    function shuffleFillColors(selectedItems) {
        if (!selectedItems || selectedItems.length < 2) {
            alert(getLabel("alert.needTwoObjects"));
            return;
        }

        var fillTargets = [];
        var fillColors = [];
        for (var i = 0; i < selectedItems.length; i++) {
            var fillTarget = getFillTarget(selectedItems[i]);
            var fillColor = getFillColor(fillTarget);
            fillTargets.push(fillTarget);
            fillColors.push(fillColor ? cloneColor(fillColor) : null);
        }

        fillColors = shuffleArray(fillColors);

        for (var j = 0; j < fillTargets.length; j++) {
            if (fillColors[j] != null) applyFillColor(fillTargets[j], fillColors[j]);
        }

        app.redraw();
    }

    /**
     * 範囲内の整数乱数を返す
     * @param {number} minValue - 最小値
     * @param {number} maxValue - 最大値
     * @returns {number} minValue以上maxValue以下の整数
     */
    function randomInt(minValue, maxValue) {
        return Math.floor(Math.random() * (maxValue - minValue + 1)) + minValue;
    }

    /**
     * ドキュメントのカラーモードに合わせたランダムカラーを生成する
     * @param {Document} doc - 対象ドキュメント
     * @returns {object} 生成したカラー
     */
    function createRandomColor(doc) {
        if (doc.documentColorSpace === DocumentColorSpace.CMYK) {
            var cmykColor = new CMYKColor();
            cmykColor.cyan = randomInt(0, 100);
            cmykColor.magenta = randomInt(0, 100);
            cmykColor.yellow = randomInt(0, 100);
            cmykColor.black = randomInt(0, FULL_SHUFFLE_MAX_BLACK);
            return cmykColor;
        }
        var rgbColor = new RGBColor();
        rgbColor.red = randomInt(0, 255);
        rgbColor.green = randomInt(0, 255);
        rgbColor.blue = randomInt(0, 255);
        return rgbColor;
    }

    /**
     * RANDOM_CMYK_INK_PATTERNS から版の組み合わせを1つ選び、使う版だけに値を入れた CMYK カラーを生成する。
     * 単色は RANDOM_SINGLE_INK_* の範囲、2色は各版を RANDOM_PAIR_INK_* の範囲で引き、合計が RANDOM_PAIR_TOTAL_* に収まるまで引き直す
     * @returns {CMYKColor} 生成したカラー（使わない版は 0）
     */
    function createRandomCmykRangeColor() {
        var cmykColor = new CMYKColor();
        cmykColor.cyan = 0;
        cmykColor.magenta = 0;
        cmykColor.yellow = 0;
        cmykColor.black = 0;
        var inkNames = RANDOM_CMYK_INK_PATTERNS[Math.floor(Math.random() * RANDOM_CMYK_INK_PATTERNS.length)];
        if (inkNames.length === 1) {
            cmykColor[inkNames[0]] = randomInt(RANDOM_SINGLE_INK_MIN, RANDOM_SINGLE_INK_MAX);
            return cmykColor;
        }
        var firstValue, secondValue, total;
        do {
            firstValue = randomInt(RANDOM_PAIR_INK_MIN, RANDOM_PAIR_INK_MAX);
            secondValue = randomInt(RANDOM_PAIR_INK_MIN, RANDOM_PAIR_INK_MAX);
            total = firstValue + secondValue;
        } while (total < RANDOM_PAIR_TOTAL_MIN || total > RANDOM_PAIR_TOTAL_MAX);
        cmykColor[inkNames[0]] = firstValue;
        cmykColor[inkNames[1]] = secondValue;
        return cmykColor;
    }

    /**
     * 選択オブジェクトへランダムな塗りカラーを生成して適用する（完全シャッフル・CMYKランダム）
     * @param {PageItem[]} selectedItems - 対象の選択オブジェクト
     * @param {function(): object} createColor - オブジェクトごとに呼ぶカラーの生成処理
     * @returns {void}
     */
    function applyRandomFillColors(selectedItems, createColor) {
        if (!selectedItems || selectedItems.length < 1) {
            alert(getLabel("alert.needSelection"));
            return;
        }

        var appliedCount = 0;
        for (var i = 0; i < selectedItems.length; i++) {
            var fillTarget = getFillTarget(selectedItems[i]);
            if (!fillTarget) continue;
            if (applyFillColor(fillTarget, createColor(), true)) appliedCount++;
        }

        if (appliedCount === 0) {
            alert(getLabel("alert.noFillTarget"));
            return;
        }

        app.redraw();
    }

    /**
     * カラーの指定（なし／シャッフル／完全シャッフル／CMYKランダム）を反映する
     * @param {object} dialogControls - ダイアログのコントロール一式
     * @param {Document} doc - 対象ドキュメント
     * @returns {void}
     */
    function applySelectedColorMode(dialogControls, doc) {
        /* カラーの失敗で移動・変形のプレビューまで止めない / A color failure must not block the transform preview */
        try {
            var colorControls = dialogControls.color;
            if (colorControls.fullShuffleRadio.value) {
                applyRandomFillColors(doc.selection, function () { return createRandomColor(doc); });
            } else if (colorControls.cmykRangeRadio.value) {
                applyRandomFillColors(doc.selection, createRandomCmykRangeColor);
            } else if (colorControls.shuffleRadio.value) {
                shuffleFillColors(doc.selection);
            }
        } catch (e) {
            alert(getLabel("alert.colorError") + e.message);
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
    // フォント / Fonts
    // =========================================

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
     * 選択から、フォントを入れ替える単位の TextRange を集める（テキストフレームごと。グループの中も含む）
     * @param {PageItem[]} selectedItems - 対象の選択オブジェクト
     * @returns {TextRange[]} 文字のあるテキストフレームの TextRange
     */
    function collectTextRanges(selectedItems) {
        var textFrames = collectSelectionTextFrames(selectedItems, { skipLocked: true, skipHidden: true });
        var collectedRanges = [];
        for (var i = 0; i < textFrames.length; i++) {
            if (textFrames[i].textRange.length > 0) collectedRanges.push(textFrames[i].textRange);
        }
        return collectedRanges;
    }

    /**
     * ひらがな・カタカナ・漢字を含む TextRange があるか判定する
     * @param {TextRange[]} textRanges - 判定する TextRange
     * @returns {boolean} 含むとき true
     */
    function containsJapaneseText(textRanges) {
        for (var i = 0; i < textRanges.length; i++) {
            if (hasJapaneseCharacters(textRanges[i].contents)) return true;
        }
        return false;
    }

    /**
     * 全文字のフォントを控える（フォントが混在するテキストも元に戻せるよう、1文字ずつ）
     * @param {TextRange[]} textRanges - 控える TextRange
     * @returns {Array<object>} { character, textFont } の配列
     */
    function takeFontSnapshots(textRanges) {
        var fontSnapshots = [];
        for (var i = 0; i < textRanges.length; i++) {
            var textRange = textRanges[i];
            for (var j = 0; j < textRange.length; j++) {
                var character = textRange.characters[j];
                fontSnapshots.push({ character: character, textFont: character.characterAttributes.textFont });
            }
        }
        return fontSnapshots;
    }

    /**
     * 控えたフォントに戻す
     * @param {Array<object>} fontSnapshots - takeFontSnapshots() の戻り値
     * @returns {void}
     */
    function restoreFontSnapshots(fontSnapshots) {
        for (var i = 0; i < fontSnapshots.length; i++) {
            var snapshot = fontSnapshots[i];
            /* 環境にないフォントは適用できない / A font missing from the system cannot be applied */
            try {
                if (snapshot.textFont) snapshot.character.characterAttributes.textFont = snapshot.textFont;
            } catch (e) { }
        }
    }

    /**
     * フォント一覧から1つ引いて TextRange に適用する（環境にないものや書き込めないものを引いたら引き直す）
     * @param {TextRange} textRange - 適用先
     * @param {TextFont[]} fontPool - フォントの配列（app.textFonts も可）
     * @returns {void}
     */
    function applyRandomFontToRange(textRange, fontPool) {
        for (var attempt = 0; attempt < FONT_PICK_ATTEMPTS; attempt++) {
            var candidateFont = fontPool[Math.floor(Math.random() * fontPool.length)];
            if (!candidateFont || isMissingFontEntry(candidateFont)) continue;
            try {
                textRange.characterAttributes.textFont = candidateFont;
                return;
            } catch (e) { /* 書き込めないフォントがある / Some fonts cannot be applied */ }
        }
    }

    /**
     * フォントを書き換え、字形の大きさで動いた分だけプレビューの基準もずらす
     * （position は境界の左上なので、基準がそのままだと次のプレビューでテキストの位置が変わる）
     * @param {object} session - プレビューの状態一式
     * @param {function} changeFonts - フォントを書き換える処理
     * @returns {void}
     */
    function changeFontsKeepingBase(session, changeFonts) {
        var baseStates = session.baseStates;
        var positionsBefore = [];
        var i;
        for (i = 0; i < baseStates.length; i++) positionsBefore.push(baseStates[i].item.position);
        changeFonts();
        for (i = 0; i < baseStates.length; i++) {
            var positionAfter = baseStates[i].item.position;
            baseStates[i].position[0] += positionAfter[0] - positionsBefore[i][0];
            baseStates[i].position[1] += positionAfter[1] - positionsBefore[i][1];
        }
        app.redraw();
    }

    /**
     * フォントの指定がオンなら、テキストオブジェクトごとに1つずつフォントを適用する
     * @param {object} dialogControls - ダイアログのコントロール一式
     * @param {object} session - プレビューの状態一式
     * @returns {void}
     */
    function applySelectedFontMode(dialogControls, session) {
        var fontControls = dialogControls.font;
        if (!fontControls.randomCheck.value) return;
        /* 1文字ずつの控えは重いので、最初に使うときに取る / Per-character snapshots are heavy, so take them on first use */
        if (!session.fontSnapshots) session.fontSnapshots = takeFontSnapshots(session.textRanges);
        var fontPool = getFontPool(fontControls.japaneseOnlyCheck.value, fontControls.excludeKanaCheck.value);
        changeFontsKeepingBase(session, function () {
            for (var i = 0; i < session.textRanges.length; i++) {
                applyRandomFontToRange(session.textRanges[i], fontPool);
            }
        });
    }

    /**
     * 入れ替えたフォントを起動前に戻す（入れ替えていなければ何もしない）
     * @param {object} session - プレビューの状態一式
     * @returns {void}
     */
    function restoreSessionFonts(session) {
        if (session.fontSnapshots) restoreFontSnapshots(session.fontSnapshots);
    }

    // =========================================
    // プレビュー / Preview
    // =========================================

    /**
     * チェックがONのセクションから振れ幅を取り出す
     * @param {object} rangeSection - { check: Checkbox, field: EditText, sliderMax: number } を持つセクション
     * @returns {number} 振れ幅（OFF・数値でない・負の値の場合は0）
     */
    function getEnabledRange(rangeSection) {
        if (!rangeSection.check.value) return 0;

        var rangeValue = parseFloat(rangeSection.field.text);
        if (isNaN(rangeValue) || rangeValue < 0) return 0;

        /* スライダーの上限を持つ項目は、その範囲に収める（表示と実際の適用量を食い違わせない）/ Clamp to the slider range so the UI and the applied amount agree */
        if (rangeSection.sliderMax !== undefined && rangeValue > rangeSection.sliderMax) return rangeSection.sliderMax;
        return rangeValue;
    }

    /**
     * 移動距離のプレビューを適用する
     * @param {object} dialogControls - ダイアログのコントロール一式
     * @param {Array<object>} itemStates - プレビューの基準となる状態配列
     * @returns {void}
     */
    function previewDistance(dialogControls, itemStates) {
        var distanceControls = dialogControls.distance;
        if (!distanceControls.checkX.value && !distanceControls.checkY.value) return;

        var useLinkedVertical = distanceControls.linkToggle.value && distanceControls.checkX.value;
        var horizontalRange = distanceControls.checkX.value ? parseFloat(distanceControls.fieldX.text) : 0;
        var verticalRange = useLinkedVertical ? parseFloat(distanceControls.fieldX.text) : (distanceControls.checkY.value ? parseFloat(distanceControls.fieldY.text) : 0);

        if ((distanceControls.checkX.value && isNaN(horizontalRange)) || (distanceControls.checkY.value && isNaN(verticalRange))) return;

        eachItemState(itemStates, function (itemState) {
            var newX = itemState.position[0];
            var newY = itemState.position[1];

            if (distanceControls.checkX.value) newX += randomSignedRatio() * horizontalRange;
            if (useLinkedVertical || distanceControls.checkY.value) newY += randomSignedRatio() * verticalRange;

            itemState.item.position = [newX, newY];
        });
    }

    /**
     * スケールのプレビューを適用する
     * @param {object} dialogControls - ダイアログのコントロール一式
     * @param {Array<object>} itemStates - プレビューの基準となる状態配列
     * @returns {void}
     */
    function previewScale(dialogControls, itemStates) {
        var scaleControls = dialogControls.scale;
        var applyWidth = !!scaleControls.checkX.value;
        /* 連動ONで幅がONなら、高さのチェックがOFFでも幅と同じ振れ幅を使う / While Link is on, height follows width */
        var useLinkedHeight = scaleControls.linkToggle.value && applyWidth;
        var applyHeight = !!scaleControls.checkY.value || useLinkedHeight;
        if (!applyWidth && !applyHeight) return;

        var widthRange = applyWidth ? parseFloat(scaleControls.fieldX.text) : 0;
        var heightRange = applyHeight ? parseFloat(useLinkedHeight ? scaleControls.fieldX.text : scaleControls.fieldY.text) : 0;
        if ((applyWidth && isNaN(widthRange)) || (applyHeight && isNaN(heightRange))) return;

        /* 幅と高さは1回のresizeでまとめて適用する / Apply both axes with a single resize call */
        eachItemState(itemStates, function (itemState) {
            var widthPercent = getScalePercent(applyWidth, widthRange);
            /* 連動ONのときは幅と同じ倍率を使い、縦横比を保つ / While Link is on, reuse the width factor so the ratio holds */
            var heightPercent = useLinkedHeight ? widthPercent : getScalePercent(applyHeight, heightRange);

            itemState.item.resize(widthPercent, heightPercent);
            /* 打ち消せるように掛けた倍率を控える / Remember the factors so they can be undone */
            itemState.appliedScaleX = widthPercent;
            itemState.appliedScaleY = heightPercent;
        });
    }

    /**
     * 振れ幅から resize() へ渡す倍率（%）を求める
     * @param {boolean} applyScale - この軸に拡大縮小を掛けるか
     * @param {number} rangePercent - 振れ幅（%）
     * @returns {number} resize() に渡す倍率（%）
     */
    function getScalePercent(applyScale, rangePercent) {
        if (!applyScale) return 100;
        /* 1%未満に潰れないよう下限を設ける / Keep at least 1% so nothing collapses */
        return Math.max(1, 100 * (1 + randomSignedRatio() * (rangePercent / 100)));
    }

    /**
     * 回転のプレビューを適用する
     * @param {object} dialogControls - ダイアログのコントロール一式
     * @param {Array<object>} itemStates - プレビューの基準となる状態配列
     * @returns {void}
     */
    function previewRotate(dialogControls, itemStates) {
        var rotateRange = getEnabledRange(dialogControls.rotate);
        if (!rotateRange) return;

        eachItemState(itemStates, function (itemState) {
            var rotation = randomSignedRatio() * rotateRange;
            itemState.item.rotate(rotation);
            /* 打ち消せるように掛けた角度を控える / Remember the angle so it can be undone */
            itemState.appliedRotation = rotation;
        });
    }

    /**
     * 不透明度のプレビューを適用する
     * @param {object} dialogControls - ダイアログのコントロール一式
     * @param {Array<object>} itemStates - プレビューの基準となる状態配列
     * @returns {void}
     */
    function previewOpacity(dialogControls, itemStates) {
        var opacityRange = getEnabledRange(dialogControls.opacity);
        if (!opacityRange) return;

        eachItemState(itemStates, function (itemState) {
            if (itemState.item.opacity === undefined) return;
            /* 元の不透明度を中心に、指定した幅で振る / Vary around the original opacity */
            var baseOpacity = (itemState.opacity !== undefined) ? itemState.opacity : itemState.item.opacity;
            var minOpacity = Math.max(0, baseOpacity - opacityRange);
            var maxOpacity = Math.min(OPACITY_RANGE_MAX, baseOpacity + opacityRange);
            itemState.item.opacity = minOpacity + Math.random() * (maxOpacity - minOpacity);
        });
    }

    /**
     * 基準状態へ戻してから、すべてのプレビューを掛け直す
     * @param {object} dialogControls - ダイアログのコントロール一式
     * @param {Array<object>} itemStates - プレビューの基準となる状態配列
     * @returns {void}
     */
    function runAllPreviews(dialogControls, itemStates) {
        /* 毎回ベース状態から計算し直し、変形が積み増しにならないようにする / Always recompute from the base state */
        restoreItemStates(itemStates, false);
        previewDistance(dialogControls, itemStates);
        previewScale(dialogControls, itemStates);
        previewRotate(dialogControls, itemStates);
        previewOpacity(dialogControls, itemStates);
        app.redraw();
    }

    // =========================================
    // ダイアログの状態同期 / Dialog state sync
    // =========================================

    /**
     * 連動アイコンに応じて、もう一方のチェックと入力欄の有効状態を揃える
     * @param {object} axisPair - { checkX, fieldX, checkY, fieldY, linkToggle } を持つ横縦（幅高さ）のペア
     * @returns {void}
     */
    function applyLinkedAxisState(axisPair) {
        setRangeFieldEnabled(axisPair.fieldX, axisPair.checkX.value);
        if (axisPair.linkToggle.value) {
            /* 連動ONの側はディムして値を写す / Dim the linked side and mirror the value */
            axisPair.checkY.value = false;
            axisPair.checkY.enabled = false;
            setRangeFieldEnabled(axisPair.fieldY, false);
            axisPair.fieldY.text = axisPair.fieldX.text;
        } else {
            axisPair.checkY.enabled = true;
            setRangeFieldEnabled(axisPair.fieldY, axisPair.checkY.value);
        }
    }

    /**
     * チェック状態をまとめて設定し、入力欄の有効状態を整える
     * @param {object} dialogControls - ダイアログのコントロール一式
     * @param {object} [checkStates] - { distanceX, distanceY, distanceLink, scaleX, scaleY, scaleLink, rotate, opacity }
     * @returns {void}
     */
    function applyCheckboxStates(dialogControls, checkStates) {
        checkStates = checkStates || {};

        applyAxisPairCheckStates(dialogControls.distance, checkStates.distanceX, checkStates.distanceY, checkStates.distanceLink);
        applyAxisPairCheckStates(dialogControls.scale, checkStates.scaleX, checkStates.scaleY, checkStates.scaleLink);
        applySectionCheckState(dialogControls.rotate, checkStates.rotate);
        applySectionCheckState(dialogControls.opacity, checkStates.opacity);
    }

    /**
     * 横縦（幅高さ）のペアのチェック状態を設定し、入力欄の有効状態を整える
     * @param {object} axisPair - { checkX, fieldX, checkY, fieldY, linkToggle } を持つペア
     * @param {boolean} [primaryValue] - 横（幅）のチェック（省略時は現状維持）
     * @param {boolean} [secondaryValue] - 縦（高さ）のチェック（省略時は現状維持）
     * @param {boolean} [linkValue] - 連動の状態（省略時は現状維持）
     * @returns {void}
     */
    function applyAxisPairCheckStates(axisPair, primaryValue, secondaryValue, linkValue) {
        if (linkValue !== undefined) setLinkToggleValue(axisPair.linkToggle, !!linkValue);
        setCheckValue(axisPair.checkX, primaryValue);
        /* 連動ONのときの縦（高さ）は applyLinkedAxisState が決めるので触らない / While Link is on, the secondary axis is derived */
        if (!axisPair.linkToggle.value) setCheckValue(axisPair.checkY, secondaryValue);
        applyLinkedAxisState(axisPair);
    }

    /**
     * チェック1つと入力欄1つのセクション（回転・不透明度）のチェック状態を設定し、入力欄の有効状態を整える
     * @param {object} rangeSection - { check, field } を持つセクション
     * @param {boolean} [checkValue] - チェック（省略時は現状維持）
     * @returns {void}
     */
    function applySectionCheckState(rangeSection, checkValue) {
        setCheckValue(rangeSection.check, checkValue);
        setRangeFieldEnabled(rangeSection.field, rangeSection.check.value);
    }

    /**
     * 指定があるときだけチェック状態を設定する
     * @param {Checkbox} checkbox - 対象のチェックボックス
     * @param {boolean} [value] - 設定する値（省略時は現状維持）
     * @returns {void}
     */
    function setCheckValue(checkbox, value) {
        if (value !== undefined) checkbox.value = !!value;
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
    // ダイアログの構築 / Building the dialog
    // =========================================

    /**
     * ダイアログウィンドウを生成する
     * @param {string} windowTitle - ウィンドウタイトル
     * @returns {Window} 生成したダイアログ
     */
    function createDialogWindow(windowTitle) {
        var dialogWindow = new Window("dialog", windowTitle);
        setupWindow(dialogWindow);
        return dialogWindow;
    }

    /**
     * 2つの入力欄と連動アイコンを持つパネルを構築する（移動距離・スケール共通）。
     * アイコンは縦に積んだ2つの入力欄の右に、上下中央で置く
     * @param {Group} parentColumn - 追加先のカラム
     * @param {string} panelTitle - パネルの見出し
     * @param {string} primaryLabel - 1つ目（横・幅）のラベル
     * @param {string} secondaryLabel - 2つ目（縦・高さ）のラベル
     * @param {number} labelWidth - ラベル幅（0以下なら指定しない）
     * @param {object} axisTooltips - primary / secondary / link のツールチップ
     * @param {string} unitSuffix - 入力欄の中で数値に続ける単位（例 " pt"・"%"）
     * @returns {object} { panel, checkX, fieldX, checkY, fieldY, linkToggle, onLinkToggle }（onLinkToggle は結線時に入れる）
     */
    function buildAxisPairPanel(parentColumn, panelTitle, primaryLabel, secondaryLabel, labelWidth, axisTooltips, unitSuffix) {
        if (!axisTooltips) axisTooltips = {};
        var axisPanel = addPanel(parentColumn, panelTitle);

        var axisRow = axisPanel.add("group");
        setupRow(axisRow, "center", COLUMN_SPACING);

        var axisFieldColumn = axisRow.add("group");
        axisFieldColumn.orientation = "column";
        axisFieldColumn.alignChildren = ["left", "center"];

        var primaryField = addNumericFieldRow(axisFieldColumn, primaryLabel, labelWidth, unitSuffix, axisTooltips.primary);
        var secondaryField = addNumericFieldRow(axisFieldColumn, secondaryLabel, labelWidth, unitSuffix, axisTooltips.secondary);

        var axisControls = {
            panel: axisPanel,
            checkX: primaryField.check,
            fieldX: primaryField.field,
            checkY: secondaryField.check,
            fieldY: secondaryField.field,
            linkToggle: null,
            onLinkToggle: null
        };
        /* 切り替え後の処理は bindValueControls() で onLinkToggle に入れる / The handler is set later in bindValueControls() */
        axisControls.linkToggle = addLinkToggle(axisRow, true, function () {
            if (axisControls.onLinkToggle) axisControls.onLinkToggle();
        });
        axisControls.linkToggle.helpTip = axisTooltips.link;

        return axisControls;
    }

    /**
     * 移動距離パネルを構築する
     * @param {Group} parentColumn - 追加先のカラム
     * @returns {object} 移動距離のコントロール一式
     */
    function buildDistancePanel(parentColumn) {
        var distanceControls = buildAxisPairPanel(
            parentColumn,
            getLabel("panel.distance"),
            getLabel("checkbox.horizontal"),
            getLabel("checkbox.vertical"),
            0,
            {
                primary: getLabel("tooltip.distanceHorizontal"),
                secondary: getLabel("tooltip.distanceVertical"),
                link: getLabel("tooltip.distanceLink")
            },
            DISTANCE_UNIT_SUFFIX
        );

        /* 再配置ボタンはパネル幅いっぱいに広げず中央に置く / Keep the buttons centered instead of filling the panel */
        var repositionButtonColumn = distanceControls.panel.add("group");
        repositionButtonColumn.orientation = "column";
        repositionButtonColumn.alignChildren = ["center", "center"];
        repositionButtonColumn.alignment = ["fill", "center"];

        distanceControls.gatherButton = repositionButtonColumn.add("button", undefined, getLabel("button.gatherCenter"));
        distanceControls.gatherButton.helpTip = getLabel("tooltip.gatherCenter");
        distanceControls.gatherButton.preferredSize = REPOSITION_BUTTON_SIZE;

        distanceControls.avoidButton = repositionButtonColumn.add("button", undefined, getLabel("button.avoidOverlap"));
        distanceControls.avoidButton.helpTip = getLabel("tooltip.avoidOverlap");
        distanceControls.avoidButton.preferredSize = REPOSITION_BUTTON_SIZE;

        return distanceControls;
    }

    /**
     * カラーパネルを構築する
     * @param {Group} parentColumn - 追加先のカラム
     * @returns {object} カラーのコントロール一式
     */
    function buildColorPanel(parentColumn) {
        var colorPanel = addPanel(parentColumn, getLabel("panel.color"));

        var noneRadio = colorPanel.add("radiobutton", undefined, getLabel("radio.colorNone"));
        noneRadio.helpTip = getLabel("tooltip.colorNone");
        var shuffleRadio = colorPanel.add("radiobutton", undefined, getLabel("radio.colorShuffle"));
        shuffleRadio.helpTip = getLabel("tooltip.colorShuffle");
        var fullShuffleRadio = colorPanel.add("radiobutton", undefined, getLabel("radio.colorFullShuffle"));
        fullShuffleRadio.helpTip = getLabel("tooltip.colorFullShuffle");
        var cmykRangeRadio = colorPanel.add("radiobutton", undefined, getLabel("radio.colorCmykRange"));
        cmykRangeRadio.helpTip = getLabel("tooltip.colorCmykRange", {
            singleMin: RANDOM_SINGLE_INK_MIN, singleMax: RANDOM_SINGLE_INK_MAX,
            pairMin: RANDOM_PAIR_INK_MIN, pairMax: RANDOM_PAIR_INK_MAX,
            totalMin: RANDOM_PAIR_TOTAL_MIN, totalMax: RANDOM_PAIR_TOTAL_MAX
        });
        noneRadio.value = true;

        return {
            noneRadio: noneRadio,
            shuffleRadio: shuffleRadio,
            fullShuffleRadio: fullShuffleRadio,
            cmykRangeRadio: cmykRangeRadio
        };
    }

    /**
     * スケールパネルを構築する
     * @param {Group} parentColumn - 追加先のカラム
     * @returns {object} スケールのコントロール一式
     */
    function buildScalePanel(parentColumn) {
        return buildAxisPairPanel(
            parentColumn,
            getLabel("panel.scale"),
            getLabel("checkbox.width"),
            getLabel("checkbox.height"),
            SCALE_LABEL_WIDTH,
            {
                primary: getLabel("tooltip.scaleWidth"),
                secondary: getLabel("tooltip.scaleHeight"),
                link: getLabel("tooltip.scaleLink")
            },
            "%"
        );
    }

    /**
     * 回転・不透明度パネルを構築する
     * @param {Group} parentColumn - 追加先のカラム
     * @returns {object} { rotate: object, opacity: object } のコントロール一式
     */
    function buildOptionsPanel(parentColumn) {
        var optionsPanel = addPanel(parentColumn, getLabel("panel.options"));

        var rotateField = addNumericFieldRow(optionsPanel, getLabel("checkbox.rotate"), OPTIONS_LABEL_WIDTH, "°", getLabel("tooltip.rotate"));
        var rotateSlider = optionsPanel.add("slider", undefined, 0, 0, ROTATE_RANGE_MAX);
        rotateSlider.helpTip = getLabel("tooltip.rotate");
        rotateSlider.alignment = ["fill", "center"];

        var opacityField = addNumericFieldRow(optionsPanel, getLabel("checkbox.opacity"), OPTIONS_LABEL_WIDTH, "%", getLabel("tooltip.opacity"));
        var opacitySlider = optionsPanel.add("slider", undefined, 0, 0, OPACITY_RANGE_MAX);
        opacitySlider.helpTip = getLabel("tooltip.opacity");
        opacitySlider.alignment = ["fill", "center"];

        /* スライダーの上限をセクションに持たせ、連動と同期の処理を共通化する / Carry the slider maximum so binding and syncing can share code */
        return {
            rotate: { check: rotateField.check, field: rotateField.field, slider: rotateSlider, sliderMax: ROTATE_RANGE_MAX },
            opacity: { check: opacityField.check, field: opacityField.field, slider: opacitySlider, sliderMax: OPACITY_RANGE_MAX }
        };
    }

    /**
     * フォントパネルを構築する
     * @param {Group} parentColumn - 追加先のカラム
     * @returns {object} { randomCheck: Checkbox, japaneseOnlyCheck: Checkbox, excludeKanaCheck: Checkbox }
     */
    function buildFontPanel(parentColumn) {
        var fontPanel = addPanel(parentColumn, getLabel("panel.font"));

        var randomCheck = fontPanel.add("checkbox", undefined, getLabel("checkbox.randomFont"));
        randomCheck.helpTip = getLabel("tooltip.randomFont");
        var japaneseOnlyCheck = fontPanel.add("checkbox", undefined, getLabel("checkbox.japaneseOnly"));
        japaneseOnlyCheck.helpTip = getLabel("tooltip.japaneseOnly");
        var excludeKanaCheck = fontPanel.add("checkbox", undefined, getLabel("checkbox.excludeKana"));
        excludeKanaCheck.helpTip = getLabel("tooltip.excludeKana");
        excludeKanaCheck.value = true;

        return { randomCheck: randomCheck, japaneseOnlyCheck: japaneseOnlyCheck, excludeKanaCheck: excludeKanaCheck };
    }

    /**
     * 下段のボタンバーを構築する
     * @param {Window} dialogWindow - 追加先のダイアログ
     * @returns {object} ボタン一式
     */
    function buildButtonBar(dialogWindow) {
        var buttonRow = addButtonRow(dialogWindow);
        var btnRandom = buttonRow.leftGroup.add("button", undefined, getLabel("button.random"));
        btnRandom.helpTip = getLabel("tooltip.random");
        var btnReset = buttonRow.leftGroup.add("button", undefined, getLabel("button.reset"));
        btnReset.helpTip = getLabel("tooltip.reset");

        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);

        return { btnRandom: btnRandom, btnReset: btnReset, btnCancel: btnCancel, btnOK: btnOK };
    }

    // =========================================
    // ダイアログの結線 / Wiring the dialog
    // =========================================

    /**
     * ライブコーナーの表示を切り替える（プレビューの邪魔になるため）
     * @returns {void}
     */
    function toggleLiveCornerAnnotator() {
        try {
            app.executeMenuCommand('Live Corner Annotator');
        } catch (e) {
            /* メニューが無いバージョンでは何もしない / Ignore versions without this menu command */
        }
    }

    /**
     * プレビューの基準となる状態一式を作る
     * @param {Document} doc - 対象ドキュメント
     * @returns {object} { doc: Document, initialStates: Array<object>, baseStates: Array<object>, textRanges: TextRange[], fontSnapshots: Array<object> }
     */
    function createPreviewSession(doc) {
        /* initialStates はキャンセル・リセット用の原状、baseStates はプレビューの基準 / Pristine snapshot vs. preview base */
        var initialStates = captureItemStates(doc.selection);
        return {
            doc: doc,
            initialStates: initialStates,
            baseStates: cloneItemStates(initialStates),
            textRanges: collectTextRanges(doc.selection),
            fontSnapshots: null
        };
    }

    /**
     * プレビューを取り消して、ダイアログ起動前の状態へ戻す
     * @param {object} session - プレビューの状態一式
     * @returns {void}
     */
    function restoreToInitialStates(session) {
        /* 位置は境界の左上なので、先にフォントを戻す / Position is the top left of the bounds, so restore the fonts first */
        restoreSessionFonts(session);
        /* 掛けた変形はプレビューの基準側に記録されているので、先にそれを打ち消す / The applied transforms are recorded on the preview base */
        restoreItemStates(session.baseStates, false);
        restoreItemStates(session.initialStates);
    }

    /**
     * ダイアログの中身（2カラムのパネル）を組み立てる
     * @param {Window} dialogWindow - 追加先のダイアログ
     * @returns {object} ダイアログのコントロール一式
     */
    function buildDialogControls(dialogWindow) {
        var contentRow = dialogWindow.add("group");
        contentRow.orientation = "row";
        contentRow.alignChildren = ["fill", "top"];
        contentRow.spacing = COLUMN_SPACING;

        var leftColumn = addPanelColumn(contentRow);
        var rightColumn = addPanelColumn(contentRow);

        /* パネルは表示順に生成する（左: 移動距離・カラー／右: スケール・オプション・フォント）/ Build panels in display order */
        var distanceControls = buildDistancePanel(leftColumn);
        var colorControls = buildColorPanel(leftColumn);
        var scaleControls = buildScalePanel(rightColumn);
        var optionsControls = buildOptionsPanel(rightColumn);
        var fontControls = buildFontPanel(rightColumn);

        return {
            distance: distanceControls,
            color: colorControls,
            scale: scaleControls,
            rotate: optionsControls.rotate,
            opacity: optionsControls.opacity,
            font: fontControls
        };
    }

    /**
     * スライダーを持つセクション（回転・不透明度）を返す
     * @param {object} dialogControls - ダイアログのコントロール一式
     * @returns {Array<object>} { check, field, slider, sliderMax } の配列
     */
    function getSliderSections(dialogControls) {
        return [dialogControls.rotate, dialogControls.opacity];
    }

    /**
     * スライダーの位置を入力欄の値に合わせる
     * @param {object} dialogControls - ダイアログのコントロール一式
     * @returns {void}
     */
    function syncSliders(dialogControls) {
        var sliderSections = getSliderSections(dialogControls);
        for (var i = 0; i < sliderSections.length; i++) {
            syncSliderFromField(sliderSections[i].slider, sliderSections[i].field, sliderSections[i].sliderMax);
        }
    }

    /**
     * 横縦（幅高さ）のペアを入力欄として結び付ける
     * @param {object} axisPair - { checkX, fieldX, checkY, fieldY, linkToggle } を持つペア
     * @param {boolean} fillDefaultOnSecondary - 縦（高さ）側もONで既定値を入れるか
     * @param {function} runPreview - プレビューを掛け直す処理
     * @returns {void}
     */
    function bindAxisPair(axisPair, fillDefaultOnSecondary, runPreview) {
        bindNumericField(axisPair.checkX, axisPair.fieldX, {
            linkToggle: axisPair.linkToggle,
            linkedField: axisPair.fieldY,
            fillDefaultOnEnable: true,
            onChange: runPreview
        });
        bindNumericField(axisPair.checkY, axisPair.fieldY, {
            fillDefaultOnEnable: fillDefaultOnSecondary,
            onChange: runPreview
        });
    }

    /**
     * 入力欄・スライダー・連動アイコンの動作を結び付ける
     * @param {object} dialogControls - ダイアログのコントロール一式
     * @param {function} runPreview - プレビューを掛け直す処理
     * @returns {void}
     */
    function bindValueControls(dialogControls, runPreview) {
        /* 縦の移動距離だけは、ONにしても既定値を入れない / The vertical distance is the one field that keeps its value on enable */
        bindAxisPair(dialogControls.distance, false, runPreview);
        bindAxisPair(dialogControls.scale, true, runPreview);

        var sliderSections = getSliderSections(dialogControls);
        for (var i = 0; i < sliderSections.length; i++) {
            var sliderSection = sliderSections[i];
            bindNumericField(sliderSection.check, sliderSection.field, {
                slider: sliderSection.slider,
                sliderMax: sliderSection.sliderMax,
                fillDefaultOnEnable: true,
                onChange: runPreview
            });
            bindSlider(sliderSection.slider, sliderSection.check, sliderSection.field, runPreview);
        }

        dialogControls.distance.onLinkToggle = function () {
            /* 連動を外したら縦もすぐ使える状態にする / Enable the vertical side as soon as Link is off */
            if (!dialogControls.distance.linkToggle.value) dialogControls.distance.checkY.value = true;
            applyLinkedAxisState(dialogControls.distance);
            /* 連動の切り替えで縦の振れ幅が変わるので、プレビューも掛け直す / The vertical range changes, so refresh the preview */
            runPreview();
        };

        dialogControls.scale.onLinkToggle = function () {
            applyLinkedAxisState(dialogControls.scale);
            runPreview();
        };
    }

    /**
     * 「和文フォントに限定」「かなフォントを除く」の有効状態を、フォントの指定に合わせる（オフのときは「和文フォントに限定」の値も外す）
     * @param {object} fontControls - { randomCheck, japaneseOnlyCheck, excludeKanaCheck }
     * @returns {void}
     */
    function updateFontOptionState(fontControls) {
        fontControls.japaneseOnlyCheck.enabled = fontControls.randomCheck.value;
        fontControls.excludeKanaCheck.enabled = fontControls.randomCheck.value;
        if (!fontControls.randomCheck.value) fontControls.japaneseOnlyCheck.value = false;
    }

    /**
     * フォントのチェックボックスの動作を結び付ける。
     * ここで移動やスケールは振り直さず、フォントだけを変える
     * @param {object} dialogControls - ダイアログのコントロール一式
     * @param {object} session - プレビューの状態一式
     * @returns {void}
     */
    function bindFontControls(dialogControls, session) {
        var fontControls = dialogControls.font;
        /* テキストが無い選択では使えない / Unavailable when the selection has no text */
        fontControls.randomCheck.enabled = session.textRanges.length > 0;
        fontControls.japaneseOnlyCheck.enabled = false;
        fontControls.excludeKanaCheck.enabled = false;

        fontControls.randomCheck.onClick = function () {
            updateFontOptionState(fontControls);
            if (!fontControls.randomCheck.value) {
                changeFontsKeepingBase(session, function () { restoreSessionFonts(session); });
                return;
            }
            /* 和文を含む選択では自動でオンにする（欧文フォントでは和文が出ないため）/ Turn on for Japanese text, which Latin fonts cannot show */
            if (containsJapaneseText(session.textRanges) && getFontPool(true, fontControls.excludeKanaCheck.value).length > 0) fontControls.japaneseOnlyCheck.value = true;
            applySelectedFontMode(dialogControls, session);
        };

        fontControls.japaneseOnlyCheck.onClick = function () {
            if (getFontPool(this.value, fontControls.excludeKanaCheck.value).length === 0) {
                alert(getLabel("alert.noJapaneseFonts"));
                this.value = false;
                return;
            }
            applySelectedFontMode(dialogControls, session);
        };

        fontControls.excludeKanaCheck.onClick = function () {
            if (getFontPool(fontControls.japaneseOnlyCheck.value, this.value).length === 0) {
                alert(getLabel("alert.noJapaneseFonts"));
                this.value = false;
                return;
            }
            applySelectedFontMode(dialogControls, session);
        };
    }

    /**
     * エラーをアラートに出して受け止めるクリックハンドラーを作る
     * @param {string} alertLabelPath - アラートの前置きのラベルのパス
     * @param {function} action - 実行する処理
     * @returns {function} onClick に割り当てるハンドラー
     */
    function createGuardedHandler(alertLabelPath, action) {
        return function () {
            try {
                action();
            } catch (e) {
                alert(getLabel(alertLabelPath) + e.message);
            }
        };
    }

    /**
     * すべての振れ幅の入力欄を0に戻し、スライダーも合わせる
     * @param {object} dialogControls - ダイアログのコントロール一式
     * @returns {void}
     */
    function clearRangeFields(dialogControls) {
        setRangeFieldValue(dialogControls.distance.fieldX, 0);
        setRangeFieldValue(dialogControls.distance.fieldY, 0);
        setRangeFieldValue(dialogControls.scale.fieldX, 0);
        setRangeFieldValue(dialogControls.scale.fieldY, 0);
        setRangeFieldValue(dialogControls.rotate.field, 0);
        setRangeFieldValue(dialogControls.opacity.field, 0);
        syncSliders(dialogControls);
    }

    /**
     * ［中央に集める］［重なりを避ける］［ランダム］［リセット］の動作を結び付ける
     * @param {object} dialogControls - ダイアログのコントロール一式
     * @param {object} dialogButtons - ボタン一式
     * @param {object} session - プレビューの状態一式
     * @param {function} runPreview - プレビューを掛け直す処理
     * @returns {void}
     */
    function bindActionButtons(dialogControls, dialogButtons, session, runPreview) {
        dialogControls.distance.gatherButton.onClick = createGuardedHandler("alert.forceError", function () {
            gatherItemsToCenter(session.baseStates);
            setRangeFieldValue(dialogControls.distance.fieldX, 0);
            setRangeFieldValue(dialogControls.distance.fieldY, 0);
            app.redraw();
        });

        dialogControls.distance.avoidButton.onClick = createGuardedHandler("alert.forceError", function () {
            var placementResult = placeItemsAvoidOverlap(session.baseStates, {
                baseX: parseFloat(dialogControls.distance.fieldX.text),
                baseY: parseFloat(dialogControls.distance.fieldY.text)
            });

            if (!placementResult.success) {
                /* 試行で散らばった位置を基準へ戻し、入力値も書き換えない / Put the objects back and leave the fields as typed */
                restoreItemStates(session.baseStates);
                alert(getLabel("alert.overlapFailed"));
                return;
            }

            /* 実際に使った範囲（未入力なら既定値）に倍率を掛けて書き戻し、次の操作の起点にする / Write back the range actually used, so the panel matches the result */
            setRangeFieldValue(dialogControls.distance.fieldX, Math.round(placementResult.baseX * placementResult.scaleFactor));
            setRangeFieldValue(dialogControls.distance.fieldY, Math.round(placementResult.baseY * placementResult.scaleFactor));

            app.redraw();
        });

        dialogButtons.btnRandom.onClick = createGuardedHandler("alert.randomError", function () {
            applyCheckboxStates(dialogControls);
            applySelectedColorMode(dialogControls, session.doc);
            applySelectedFontMode(dialogControls, session);
            runPreview();
        });

        dialogButtons.btnReset.onClick = createGuardedHandler("alert.resetError", function () {
            restoreToInitialStates(session);
            /* ［中央に集める］などで動いた基準も起動時の状態へ戻す / Rebuild the preview base as well */
            session.baseStates = cloneItemStates(session.initialStates);

            clearRangeFields(dialogControls);
            dialogControls.font.randomCheck.value = false;
            updateFontOptionState(dialogControls.font);
            applyCheckboxStates(dialogControls, {
                distanceX: true,
                distanceLink: true,
                scaleLink: true,
                scaleX: false,
                scaleY: false,
                rotate: false,
                opacity: false
            });

            app.redraw();
        });
    }

    /**
     * ダイアログを閉じるときの後始末を結び付ける
     * @param {Window} dialogWindow - 対象のダイアログ
     * @param {object} dialogButtons - ボタン一式
     * @param {object} session - プレビューの状態一式
     * @returns {void}
     */
    function bindCloseHandlers(dialogWindow, dialogButtons, session) {
        /* ボタンで閉じたか、×ボタンで閉じたかを見分ける / Tell a button close from a title-bar close */
        var isClosingByButton = false;

        /**
         * 後始末をしてダイアログを閉じる
         * @param {boolean} restoreArtwork - 起動前の状態へ戻すか
         * @returns {void}
         */
        function closeDialog(restoreArtwork) {
            isClosingByButton = true;
            if (restoreArtwork) restoreToInitialStates(session);
            toggleLiveCornerAnnotator();
            dialogWindow.close();
        }

        /* ×ボタンで閉じたときはキャンセルと同じ後始末をする / Closing by the title bar behaves like Cancel */
        dialogWindow.onClose = function () {
            if (!isClosingByButton) {
                restoreToInitialStates(session);
                toggleLiveCornerAnnotator();
            }
            return true;
        };

        dialogButtons.btnCancel.onClick = function () { closeDialog(true); };
        dialogButtons.btnOK.onClick = function () { closeDialog(false); };
    }

    /**
     * ランダム化ダイアログを表示する
     * @param {Document} doc - 対象ドキュメント
     * @returns {void}
     */
    function showRandomizeDialog(doc) {
        var session = createPreviewSession(doc);

        var dialogWindow = createDialogWindow(getLabel("dialog.title"));
        toggleLiveCornerAnnotator();

        var dialogControls = buildDialogControls(dialogWindow);
        var dialogButtons = buildButtonBar(dialogWindow);

        /**
         * プレビューを掛け直す（常に同じ基準状態から再計算する）
         * @returns {void}
         */
        function runPreview() {
            runAllPreviews(dialogControls, session.baseStates);
        }

        bindValueControls(dialogControls, runPreview);
        bindFontControls(dialogControls, session);
        bindActionButtons(dialogControls, dialogButtons, session, runPreview);
        bindCloseHandlers(dialogWindow, dialogButtons, session);

        applyCheckboxStates(dialogControls);
        syncSliders(dialogControls);

        addVersionFooter(dialogWindow);
        prepareDialogWindow(dialogWindow, SCRIPT_NAME);
        dialogWindow.show();
    }

    // =========================================
    // メイン処理 / Main process
    // =========================================

    /**
     * ドキュメントと選択を確認してダイアログを開く
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }

        var doc = app.activeDocument;
        /* 文字ツールで文字を選択中は TextRange が返り、length が文字数になるため配列かどうかで判定する / With the type tool the selection is a TextRange whose length counts characters */
        if (!(doc.selection instanceof Array) || doc.selection.length === 0) {
            alert(getLabel("alert.noSelection"));
            return;
        }

        try {
            showRandomizeDialog(doc);
        } catch (e) {
            alert(getLabel("alert.genericError") + e.message);
        }
    }

    main();

})();
