#target illustrator
#targetengine "ColorPaletteFromImageEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.ColorPaletteFromImage
Meta-Default-language=ja
Name=画像から代表色を抽出してカラーパレットを作成
Name[en]=Build a color palette from an image
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.7.18
Release-Date=2026-03-05
Tags=color,カラー
X-com.swwwitch-Script-Name=ColorPaletteFromImage
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ColorPaletteFromImage.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ColorPaletteFromImage.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n8b57cf662462
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/ColorPaletteFromImage.jsx
Description-BEGIN
[ja]
選択した配置画像・ラスター画像・ベクター・テキストから代表色を抽出し、16／11／8／5色のカラーパレットを元オブジェクトの下に描画します（5色の行はスウォッチグループとしても登録できます）。
オブジェクトを選択していないときは、スウォッチパネルで選択中のスウォッチから色玉パレットを作成します。
[en]
Extracts representative colors from the selected placed image, raster image, vector art or text and draws a 16, 11, 8 or 5 color palette below the original (the 5-color rows can also be registered as swatch groups).
With nothing selected, it builds the palette from the swatches selected in the Swatches panel instead.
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
    "Version": "1.7.18",
    "Name": "画像から代表色を抽出してカラーパレットを作成",
    "X-com.swwwitch-Script-Name": "ColorPaletteFromImage",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ColorPaletteFromImage.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ColorPaletteFromImage.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n8b57cf662462",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/ColorPaletteFromImage.jsx"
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
    // ユーザー設定 / User configuration
    // =========================================

    /*
    ほぼ白の除外しきい値 / Near-white exclusion thresholds

    目的:
    11色の代表色選出時に「背景の白」などを除外し、中間色を拾いやすくする。

    判定ロジック:
    1. まず RGB の見た目の明るさで判定
       - R,G,B がすべて NEAR_WHITE_RGB_MIN 以上なら「白候補」
    2. CMYK が取得できる場合
       - C+M+Y+K が NEAR_WHITE_CMYK_TOTAL_MAX 以下なら「ほぼ白」
    3. CMYK が取得できない場合
       - RGB 条件のみで「ほぼ白」と判定

    ※ 淡い色（薄いピンク・水色など）を誤って白扱いしないため、
       RGB 判定を先に行う保守的な条件になっている。
    */
    var NEAR_WHITE_CMYK_TOTAL_MAX = 20;   /* この値以下の C+M+Y+K を「ほぼ白」とみなす / near-white when C+M+Y+K is at or below this */
    var NEAR_WHITE_RGB_MIN = 235;         /* この値以上の RGB 各チャンネルを「ほぼ白」とみなす / near-white when every RGB channel is at or above this */

    /*
    ほぼ黒の除外しきい値 / Near-black exclusion thresholds

    目的:
    11色の代表色選出時に「背景の黒」などの極端に暗い色を除外する。

    判定ロジック:
    1. まず RGB の暗さで判定
       - R,G,B がすべて NEAR_BLACK_RGB_MAX 以下なら「黒候補」
    2. CMYK が取得できる場合
       - (C+M+Y+K が NEAR_BLACK_CMYK_TOTAL_MIN 以上) または
       - (K が NEAR_BLACK_K_MIN 以上)
       のどちらかを満たす場合「ほぼ黒」
    3. CMYK が取得できない場合
       - RGB 条件のみで「ほぼ黒」と判定

    ※ 濃い色（濃紺・濃茶など）を黒として誤除外しないよう、
       RGB と CMYK の両方で確認する保守的な条件になっている。
    */
    var NEAR_BLACK_CMYK_TOTAL_MIN = 280;  /* この値以上の C+M+Y+K を「ほぼ黒」とみなす / near-black when C+M+Y+K is at or above this */
    var NEAR_BLACK_K_MIN = 85;            /* この値以上の K 単独値を「ほぼ黒」とみなす / near-black when K alone is at or above this */
    var NEAR_BLACK_RGB_MAX = 40;          /* この値以下の RGB 各チャンネルを「ほぼ黒」とみなす / near-black when every RGB channel is at or below this */

    /* クリップグループのラスタライズ設定 / Rasterize settings for clip groups */
    var RASTERIZE_RESOLUTION = 300;       /* 解像度（ppi） / resolution in ppi */
    var RASTERIZE_TRANSPARENCY = false;   /* 背景 false=白 true=透明 / background: false = white, true = transparent */
    var RASTERIZE_PADDING = 0;            /* 余白（px） / padding in px */
    var RASTERIZE_ANTIALIAS = true;       /* アンチエイリアス / anti-aliasing */

    /* 既定で選ぶ画像トレースプリセット。名前がローカライズされるため候補を順に試す。
       角カッコ・空白・大文字小文字・全角数字の違いは正規化して吸収する。
       「16色変換」に誤ヒットしないよう、部分一致ではなく完全一致で探す。
       Default image trace preset. The name is localized, so candidates are tried in order.
       Brackets, spaces, letter case, and full-width digits are normalized away before comparing.
       Matched exactly, not by substring, so that "[16 Colors]" is not picked up by mistake. */
    var DEFAULT_TRACING_PRESETS = ["6色変換", "6色", "6カラー", "6 Colors", "6 Color"];

    /* CMYK補正の丸め幅（%） / Rounding step for the CMYK-adjusted row */
    var CMYK_ROUND_STEP = 5;

    /* スウォッチ名・スウォッチグループ名の重複回避で試す連番の上限 / Highest suffix tried when making a name unique */
    var UNIQUE_NAME_MAX_SUFFIX = 999;

    /* ラベルに使うフォント（先頭から順に試す） / Label fonts, tried in order */
    var LABEL_FONT_NAMES = ["MyriadPro-Regular", "Myriad Pro"];

    /* 一時的に作成するレイヤー・グループの名前 / Names of temporary layers and groups */
    var WORK_LAYER_NAME = "__workLayer__";
    var PALETTE_GROUP_NAME = "__ColorPalette__";
    var PREVIEW_GROUP_NAME = "__ColorPalettePreview__";

    // =========================================
    // UIレイアウトの共通設定 / Shared UI layout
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

    /* ダイアログ内の寸法 / Sizes inside the dialogs */
    var PRESET_LIST_SIZE = [150, 300];       /* プリセット一覧の寸法 / preset listbox size */
    var DIALOG_BUTTON_SIZE = [90, 26];       /* ボタンの寸法 / dialog button size */
    var PROGRESS_BAR_SIZE = [260, 14];       /* 進捗バーの寸法 / progress bar size */
    var PROGRESS_TEXT_CHARS = 28;            /* 進捗テキストの最小幅 / minimum width of the progress text */
    var PANEL_ITEM_SPACING = 6;              /* パネル内のチェックボックス間隔 / spacing between checkboxes in a panel */
    var FIT_VIEW_ROW_MARGINS = [20, 0, 0, 0]; /* 「画面にフィット」の左インデント / left indent of the Fit View row */

    /* パレットの寸法比 / Palette proportions */
    var PALETTE_MAX_COLUMNS = 16;            /* 最上段の色数（寸法の基準） / column count that defines the cell size */
    var PALETTE_GAP_RATIO = 0.10;            /* 色玉の間隔比 / gap as a ratio of the cell size */
    var PALETTE_ROW_GAP_DIVISOR = 120;       /* 行間＝元オブジェクト幅 ÷ この値 / row gap = source width divided by this */
    var SWATCH_MODE_SQUARE_SIZE = 60;        /* スウォッチ選択時の色玉の一辺 / square size in swatch mode */
    var LABEL_SIZE_RATIO = 10;               /* 色玉の一辺に対するラベル文字サイズの比 / square size to label font size ratio */
    var ADJUSTED_ROW_GAP_RATIO = 0.25;       /* CMYK補正行を下げる量の比 / offset ratio for the CMYK-adjusted row */
    var FIT_VIEW_MARGIN = 1.05;              /* 画面にフィットしたときの余裕 / breathing room when fitting the view */

    /**
     * 見出し付きパネルを追加する
     * @param {Window|Group} parentContainer - 追加先
     * @param {string} labelText - パネルの見出し
     * @param {number} [spacing] - パネル内の要素間隔
     * @returns {Panel} 追加したパネル
     */
    function addPanel(parentContainer, labelText, spacing) {
        var newPanel = parentContainer.add("panel", undefined, labelText);
        setupPanel(newPanel, spacing);
        return newPanel;
    }

    /**
     * 縦並びのカラムグループを追加する
     * @param {Window|Group} parentContainer - 追加先
     * @param {string|Array} [alignment] - グループ自身の alignment
     * @returns {Group} 追加したグループ
     */
    function addColumnGroup(parentContainer, alignment) {
        var columnGroup = parentContainer.add("group");
        columnGroup.orientation = "column";
        columnGroup.alignChildren = "fill";
        if (alignment) columnGroup.alignment = alignment;
        return columnGroup;
    }

    /**
     * パネル幅いっぱいに広げないチェックボックスを追加する
     * @param {Panel} targetPanel - 追加先のパネル
     * @param {string} labelText - チェックボックスのラベル
     * @param {string} [tooltipText] - ツールチップ
     * @returns {Checkbox} 追加したチェックボックス
     */
    function addLeftCheckbox(targetPanel, labelText, tooltipText) {
        var checkbox = targetPanel.add("checkbox", undefined, labelText);
        checkbox.alignment = "left";
        if (tooltipText) checkbox.helpTip = tooltipText;
        return checkbox;
    }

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
            output: { ja: "カラーパレット作成", en: "Create Color Palette" },
            preset: { ja: "画像トレース（プリセット選択）", en: "Image Trace (Preset Selection)" },
            progress: { ja: "処理中", en: "Processing" }
        },
        panel: {
            outputRows: { ja: "出力する行", en: "Rows to Output" },
            colorInfo: { ja: "カラー情報", en: "Color Info" }
        },
        radio: {
            allRows: { ja: "すべての行", en: "All rows" },
            fiveRowsOnly: { ja: "5色の行のみ", en: "5-color rows only" }
        },
        listHeader: {
            presetBuiltIn: { ja: "標準", en: "Built-in" },
            presetCustom: { ja: "ユーザー定義", en: "Custom" }
        },
        checkbox: {
            count16: { ja: "16色", en: "16 Colors" },
            count11: { ja: "11色", en: "11 Colors" },
            count8: { ja: "8色", en: "8 Colors" },
            count5: { ja: "5色", en: "5 Colors" },
            count5Adjusted: { ja: "5色（CMYK補正）", en: "5 Colors (CMYK Rounded)" },
            hex: { ja: "HEX", en: "HEX" },
            cmyk: { ja: "CMYK", en: "CMYK" },
            fitView: { ja: "画面にフィット", en: "Fit View" }
        },
        button: {
            ok: { ja: "OK", en: "OK" },
            cancel: { ja: "キャンセル", en: "Cancel" },
            retry: { ja: "選び直す", en: "Reselect" }
        },
        tooltip: {
            allRows: {
                ja: "16色・11色・8色の行もあわせて出力します。",
                en: "Also outputs the 16, 11, and 8 color rows."
            },
            fiveRowsOnly: {
                ja: "16色・11色・8色の行を出力せず、5色の行だけを出力します。",
                en: "Outputs only the 5-color rows, skipping the 16, 11, and 8 color rows."
            },
            count16: {
                ja: "元オブジェクトの幅にフィットする16色の行を出力します。他の行の幅もこの行にそろえます。",
                en: "Outputs a 16-color row fitted to the source width. The other rows align to it."
            },
            count11: {
                ja: "「ほぼ白」「ほぼ黒」を除いた11色の行を出力します。",
                en: "Outputs an 11-color row with near-white and near-black colors excluded."
            },
            count8: {
                ja: "11色の行から絞り込んだ8色の行を出力します。",
                en: "Outputs an 8-color row narrowed down from the 11-color row."
            },
            count5: {
                ja: "8色の行から絞り込んだ5色の行を出力します。",
                en: "Outputs a 5-color row narrowed down from the 8-color row."
            },
            count5Adjusted: {
                ja: "5色の各値を5%刻みに丸めた行を出力します。",
                en: "Outputs a row with each value rounded to the nearest 5%."
            },
            hexLabel: {
                ja: "5色の行に HEX 値を表示します。",
                en: "Shows HEX values under the 5-color row."
            },
            cmykLabel: {
                ja: "5色（CMYK補正）の行に CMYK 値を表示します。",
                en: "Shows CMYK values under the CMYK-rounded 5-color row."
            },
            cmykDocOnly: {
                ja: "CMYKラベルはCMYKドキュメントでのみ利用できます。",
                en: "CMYK labels are available only in a CMYK document."
            },
            retry: {
                ja: "画像トレースのプリセット選択からやり直します。",
                en: "Starts over from the image trace preset selection."
            },
            fitView: {
                ja: "設定を変えるたびに、元オブジェクトとプレビューが収まるよう表示倍率を合わせます。",
                en: "Refits the view to the source object and the preview whenever a setting changes."
            },
            presetBuiltIn: {
                ja: "Illustrator にあらかじめ用意されているプリセットです。",
                en: "Presets that ship with Illustrator."
            },
            presetCustom: {
                ja: "自分で保存したプリセットです。",
                en: "Presets you saved yourself."
            }
        },
        progress: {
            preparing: { ja: "準備中...", en: "Preparing..." },
            tracing: { ja: "色を解析中...", en: "Analyzing Colors..." },
            palette: { ja: "パレット生成中...", en: "Generating Palette..." },
            done: { ja: "完了", en: "Done" }
        },
        group: {
            colorsSuffix: { ja: "色", en: "Colors" },
            colors5Adjusted: { ja: "5色（CMYK補正）", en: "5 Colors (CMYK Rounded)" },
            swatchPalette: { ja: "スウォッチパレット", en: "Swatch Palette" }
        },
        fallbackName: {
            itemPrefix: { ja: "パレット_", en: "Palette_" },
            unknownColor: { ja: "不明な色", en: "Unknown Color" }
        },
        prefix: {
            cmyk: { ja: "CMYK: ", en: "CMYK: " }
        },
        alert: {
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            noRow: { ja: "出力する行が選ばれていません。", en: "No rows selected to output." },
            lockedLayer: {
                ja: "ロックまたは非表示のレイヤー上のオブジェクトは処理できません。",
                en: "Objects on a locked or hidden layer cannot be processed."
            },
            noSwatchSelected: {
                ja: "対象のオブジェクトまたはスウォッチが選択されていません。",
                en: "No applicable objects or swatches are selected."
            },
            noColorsExtracted: {
                ja: "{count}件のオブジェクトから色を取り出せませんでした。",
                en: "Could not extract colors from {count} object(s)."
            }
        }
    };

    /**
     * 握りつぶした例外を ExtendScript コンソールに書き出す
     * @param {Error} e - 発生した例外
     * @param {string} [context] - 発生箇所を示す短い説明
     * @returns {void}
     */
    function logError(e, context) {
        var message = "[" + SCRIPT_NAME + "]";
        if (context) message += " " + context + ":";
        $.writeln(message + " " + e);
    }

    // =========================================
    // カラーの変換 / Color conversion
    // =========================================

    /**
     * 値を 0〜255 に収める
     * @param {number} value - 入力値
     * @returns {number} 0〜255 に収めた値
     */
    function clamp255(value) {
        return Math.max(0, Math.min(255, value));
    }

    /**
     * 値を 0〜100 に収める
     * @param {number} value - 入力値
     * @returns {number} 0〜100 に収めた値
     */
    function clampPercent(value) {
        return Math.max(0, Math.min(100, value));
    }

    /**
     * CMYK_ROUND_STEP 刻みに丸める（0/5 は 2.5、5/10 は 7.5 を境界とする）
     * @param {number} value - 入力値
     * @returns {number} 丸めた値
     */
    function roundToStep(value) {
        var half = CMYK_ROUND_STEP / 2;
        return Math.floor((value + half) / CMYK_ROUND_STEP) * CMYK_ROUND_STEP;
    }

    /**
     * 0〜255 の値を2桁の16進表記に変換する
     * @param {number} value - 0〜255 の値
     * @returns {string} 2桁の16進文字列
     */
    function toHex2(value) {
        var hex = Math.round(value).toString(16).toUpperCase();
        return (hex.length === 1) ? ("0" + hex) : hex;
    }

    /**
     * RGB 値を HEX 文字列に変換する
     * @param {Array<number>} rgb - [R, G, B]
     * @returns {string} "#RRGGBB" 形式の文字列
     */
    function rgbToHex(rgb) {
        return "#" + toHex2(rgb[0]) + toHex2(rgb[1]) + toHex2(rgb[2]);
    }

    /**
     * app.convertSampleColor でカラーを変換する
     * @param {ImageColorSpace} sourceSpace - 変換元のカラースペース
     * @param {Array<number>} sourceValues - 変換元の値
     * @param {ImageColorSpace} targetSpace - 変換先のカラースペース
     * @returns {Array<number>|null} 変換後の値。変換できない場合は null
     */
    function convertSampleColor(sourceSpace, sourceValues, targetSpace) {
        try {
            if (!app.convertSampleColor || typeof ImageColorSpace === "undefined" || typeof ColorConvertPurpose === "undefined") {
                return null;
            }
            var converted = app.convertSampleColor(
                sourceSpace,
                sourceValues,
                targetSpace,
                ColorConvertPurpose.defaultpurpose,
                false,
                false
            );
            return (converted && converted.length >= 3) ? converted : null;
        } catch (e) {
            logError(e, "convertSampleColor");
            return null;
        }
    }

    /**
     * 特色を、特色の元のプロセスカラーに濃度（tint）を掛けたカラーに置き換える
     * 特色以外や、元の色を読めないときはそのまま返す
     * @param {Color} color - 対象のカラー
     * @returns {Color} 濃度を掛けたプロセスカラー（特色以外は color のまま）
     */
    function resolveSpotColor(color) {
        if (!color || color.typename !== "SpotColor") return color;
        var baseColor;
        var tintRatio = 1;
        try {
            baseColor = color.spot.color;
            tintRatio = clampPercent(color.tint) / 100;
        } catch (e) {
            logError(e, "spot color");
            return color;
        }
        if (!baseColor || tintRatio >= 1) return baseColor || color;

        /* 濃度を下げると紙の白に近づく / A lower tint moves the color toward paper white */
        if (baseColor.typename === "CMYKColor") {
            var tintedCmyk = new CMYKColor();
            tintedCmyk.cyan = baseColor.cyan * tintRatio;
            tintedCmyk.magenta = baseColor.magenta * tintRatio;
            tintedCmyk.yellow = baseColor.yellow * tintRatio;
            tintedCmyk.black = baseColor.black * tintRatio;
            return tintedCmyk;
        }
        if (baseColor.typename === "RGBColor") {
            var tintedRgb = new RGBColor();
            tintedRgb.red = 255 - (255 - baseColor.red) * tintRatio;
            tintedRgb.green = 255 - (255 - baseColor.green) * tintRatio;
            tintedRgb.blue = 255 - (255 - baseColor.blue) * tintRatio;
            return tintedRgb;
        }
        if (baseColor.typename === "GrayColor") {
            var tintedGray = new GrayColor();
            tintedGray.gray = baseColor.gray * tintRatio;
            return tintedGray;
        }
        if (baseColor.typename === "LabColor") {
            var tintedLab = new LabColor();
            tintedLab.l = 100 - (100 - baseColor.l) * tintRatio;
            tintedLab.a = baseColor.a * tintRatio;
            tintedLab.b = baseColor.b * tintRatio;
            return tintedLab;
        }
        return baseColor;
    }

    /**
     * カラーを RGB 値に変換する
     * @param {Color} color - 変換元のカラー
     * @returns {Array<number>} [R, G, B]（0〜255）
     */
    function colorToRGB(color) {
        if (!color) return [0, 0, 0];

        /* 特色は元のプロセスカラーに濃度を掛けてから読む / Read a spot color as its process color with the tint applied */
        if (color.typename === "SpotColor") color = resolveSpotColor(color);

        if (color.typename === "RGBColor") {
            return [clamp255(color.red), clamp255(color.green), clamp255(color.blue)];
        }

        /* CMYK はドキュメントの見えに近づけるため Illustrator 自身の変換を優先する / Prefer Illustrator's own conversion for CMYK */
        if (color.typename === "CMYKColor") {
            var fromCmyk = convertSampleColor(
                ImageColorSpace.CMYK,
                [color.cyan, color.magenta, color.yellow, color.black],
                ImageColorSpace.RGB
            );
            if (fromCmyk) return [clamp255(fromCmyk[0]), clamp255(fromCmyk[1]), clamp255(fromCmyk[2])];

            /* 変換が使えない場合の簡易近似 / Simple approximation when sample conversion is unavailable */
            return [
                clamp255(255 * (1 - color.cyan / 100) * (1 - color.black / 100)),
                clamp255(255 * (1 - color.magenta / 100) * (1 - color.black / 100)),
                clamp255(255 * (1 - color.yellow / 100) * (1 - color.black / 100))
            ];
        }

        if (color.typename === "GrayColor") {
            var fromGray = convertSampleColor(ImageColorSpace.GrayScale, [color.gray], ImageColorSpace.RGB);
            if (fromGray) return [clamp255(fromGray[0]), clamp255(fromGray[1]), clamp255(fromGray[2])];

            var grayValue = clamp255(255 * (1 - color.gray / 100));
            return [grayValue, grayValue, grayValue];
        }

        if (color.typename === "LabColor") {
            var fromLab = convertSampleColor(ImageColorSpace.LAB, [color.l, color.a, color.b], ImageColorSpace.RGB);
            if (fromLab) return [clamp255(fromLab[0]), clamp255(fromLab[1]), clamp255(fromLab[2])];
        }

        return [0, 0, 0];
    }

    /**
     * カラーを CMYK 値に変換する
     * @param {Color} color - 変換元のカラー
     * @returns {Array<number>|null} [C, M, Y, K]（0〜100）。変換できない場合は null
     */
    function colorToCMYKVals(color) {
        if (!color) return null;
        if (color.typename === "CMYKColor") {
            return [color.cyan, color.magenta, color.yellow, color.black];
        }

        var converted = null;
        if (color.typename === "RGBColor") {
            converted = convertSampleColor(ImageColorSpace.RGB, [color.red, color.green, color.blue], ImageColorSpace.CMYK);
        } else if (color.typename === "GrayColor") {
            converted = convertSampleColor(ImageColorSpace.GrayScale, [color.gray], ImageColorSpace.CMYK);
        } else if (color.typename === "LabColor") {
            converted = convertSampleColor(ImageColorSpace.LAB, [color.l, color.a, color.b], ImageColorSpace.CMYK);
        }

        return (converted && converted.length >= 4) ? [converted[0], converted[1], converted[2], converted[3]] : null;
    }

    /**
     * CMYK 各値を CMYK_ROUND_STEP 刻みに丸めたカラーを作る
     * @param {Color} color - 元のカラー
     * @returns {CMYKColor|null} 丸めた CMYK カラー。変換できない場合は null
     */
    function buildCmykAdjustedColor(color) {
        var cmykVals = colorToCMYKVals(color);
        if (!cmykVals || cmykVals.length < 4) return null;

        var adjustedColor = new CMYKColor();
        adjustedColor.cyan = clampPercent(roundToStep(cmykVals[0]));
        adjustedColor.magenta = clampPercent(roundToStep(cmykVals[1]));
        adjustedColor.yellow = clampPercent(roundToStep(cmykVals[2]));
        adjustedColor.black = clampPercent(roundToStep(cmykVals[3]));
        return adjustedColor;
    }

    /**
     * RGB 値からカラーの一致判定に使うキーを作る
     * @param {number} r - R 値（0〜255）
     * @param {number} g - G 値（0〜255）
     * @param {number} b - B 値（0〜255）
     * @returns {string} RGB 値をまとめた文字列キー
     */
    function rgbKey(r, g, b) {
        return Math.round(r) + "," + Math.round(g) + "," + Math.round(b);
    }

    /**
     * カラーの一致判定に使うキーを作る
     * @param {Color} color - 対象のカラー
     * @returns {string} RGB 値をまとめた文字列キー
     */
    function colorKey(color) {
        var rgb = colorToRGB(color);
        return rgbKey(rgb[0], rgb[1], rgb[2]);
    }

    /**
     * カラー値からスウォッチ名を生成する
     * @param {Color} color - 対象のカラー
     * @returns {string} スウォッチ名
     */
    function colorToName(color) {
        if (color.typename === "RGBColor") {
            return "R=" + Math.round(color.red) + " G=" + Math.round(color.green) + " B=" + Math.round(color.blue);
        }
        if (color.typename === "CMYKColor") {
            return "C=" + Math.round(color.cyan) + " M=" + Math.round(color.magenta) +
                " Y=" + Math.round(color.yellow) + " K=" + Math.round(color.black);
        }
        if (color.typename === "GrayColor") {
            return "Gray=" + Math.round(color.gray);
        }
        return getLabel("fallbackName.unknownColor");
    }

    /**
     * ドキュメントが CMYK かどうかを判定する
     * @param {Document} doc - 対象ドキュメント
     * @returns {boolean} CMYK ドキュメントなら true
     */
    function isCmykDocument(doc) {
        return !!(doc && doc.documentColorSpace === DocumentColorSpace.CMYK);
    }

    /**
     * ドキュメントのカラースペースに合わせた黒を返す
     * @param {Document} doc - 対象ドキュメント
     * @returns {CMYKColor|RGBColor} ラベル用の黒
     */
    function getLabelBlackColor(doc) {
        if (isCmykDocument(doc)) {
            var cmykBlack = new CMYKColor();
            cmykBlack.cyan = 0;
            cmykBlack.magenta = 0;
            cmykBlack.yellow = 0;
            cmykBlack.black = 100;
            return cmykBlack;
        }
        var rgbBlack = new RGBColor();
        rgbBlack.red = 0;
        rgbBlack.green = 0;
        rgbBlack.blue = 0;
        return rgbBlack;
    }

    // =========================================
    // カラーの抽出 / Color extraction
    // =========================================

    /**
     * グラデーションのカラーストップを個別のカラーとして取り出す
     * @param {GradientColor} gradientColor - 対象のグラデーションカラー
     * @returns {Array<Color>} 取り出したカラーの配列
     */
    function getGradientStopColors(gradientColor) {
        var stopColors = [];
        try {
            var gradientStops = gradientColor.gradient.gradientStops;
            for (var i = 0; i < gradientStops.length; i++) {
                var stopColor = gradientStops[i].color;
                if (stopColor.typename === "SpotColor") stopColor = resolveSpotColor(stopColor);
                if (stopColor.typename === "NoColor" || stopColor.typename === "PatternColor") continue;
                stopColors.push(stopColor);
            }
        } catch (e) {
            logError(e, "gradient stops");
        }
        return stopColors;
    }

    /**
     * オブジェクトツリーから塗りのカラーを面積付きで集める
     * @param {PageItem} item - 走査対象のオブジェクト
     * @param {Array<object>} collectedEntries - 収集先の配列
     * @param {object} [unreadableStats] - 正しく読めた保証がない塗りのパスを控える { entries: Array<object> }（{ item, color, area }）
     * @returns {Array<object>} { color: Color, area: number } の配列
     */
    function collectFillColors(item, collectedEntries, unreadableStats) {
        if (!collectedEntries) collectedEntries = [];
        if (!item) return collectedEntries;

        if (item.typename === "PathItem") {
            /* フリーグラデーションなど DOM から読めない塗りがあっても、1つのパスで全体を止めない
               A fill the DOM cannot read (freeform gradient and the like) must not abort the whole walk */
            var fillColor = null;
            try {
                if (item.filled) fillColor = item.fillColor;
            } catch (e) {
                if (unreadableStats) unreadableStats.entries.push({ item: item, color: null, area: 1 });
                logError(e, "path fill color");
            }
            if (!fillColor) return collectedEntries;

            var area = 1;
            try {
                area = Math.abs(item.area);
            } catch (e) {
                logError(e, "path area");
            }
            if (area < 1) area = 1;

            if (fillColor.typename === "GradientColor") {
                var stopColors = getGradientStopColors(fillColor);
                /* ストップを1つも読めないグラデーション（フリーグラデーションなど）
                   A gradient whose stops cannot be read at all (a freeform gradient and the like) */
                if (stopColors.length === 0 && unreadableStats) {
                    unreadableStats.entries.push({ item: item, color: null, area: area });
                }
                for (var i = 0; i < stopColors.length; i++) {
                    collectedEntries.push({ color: stopColors[i], area: area / stopColors.length });
                }
            } else if (fillColor.typename !== "NoColor" &&
                fillColor.typename !== "PatternColor") {
                /* 特色は元のプロセスカラーに濃度を掛けて使う（グラデーションのストップと同じ） / Use a spot color as its tinted process color, as for gradient stops */
                if (fillColor.typename === "SpotColor") fillColor = resolveSpotColor(fillColor);
                /* フリーグラデーションは GrayColor（gray=0）として返るため、本物の白（グレー0%）の塗りと DOM 上は区別できない。
                   このパスだけを控え、あとでラスタライズして色を読み直す（K100% などほかのグレーはそのまま使う）。
                   Illustrator reports a freeform gradient as GrayColor(gray=0), indistinguishable from a real 0% gray.
                   Set just this path aside to be rasterized later; other grays (such as 100%) are used as they are. */
                if (fillColor.typename === "GrayColor" && fillColor.gray === 0 && unreadableStats) {
                    unreadableStats.entries.push({ item: item, color: fillColor, area: area });
                    return collectedEntries;
                }
                collectedEntries.push({ color: fillColor, area: area });
            }
            return collectedEntries;
        }

        if (item.typename === "GroupItem" || item.typename === "CompoundPathItem") {
            var childItems = (item.typename === "GroupItem") ? item.pageItems : item.pathItems;
            for (var k = 0; k < childItems.length; k++) {
                collectFillColors(childItems[k], collectedEntries, unreadableStats);
            }
        }
        return collectedEntries;
    }

    /**
     * 同じカラーをまとめ、面積を合算する
     * @param {Array<object>} colorEntries - { color: Color, area: number } の配列
     * @returns {Array<object>} 重複を除いた { color: Color, area: number } の配列
     */
    function deduplicateColors(colorEntries) {
        var indexByColorKey = {};
        var mergedEntries = [];
        for (var i = 0; i < colorEntries.length; i++) {
            var key = colorKey(colorEntries[i].color);
            if (indexByColorKey[key] === undefined) {
                indexByColorKey[key] = mergedEntries.length;
                mergedEntries.push({ color: colorEntries[i].color, area: colorEntries[i].area || 1 });
            } else {
                mergedEntries[indexByColorKey[key]].area += (colorEntries[i].area || 1);
            }
        }
        return mergedEntries;
    }

    /**
     * スウォッチパネルで選択中のスウォッチからカラーを取得する
     * @param {Document} doc - 対象ドキュメント
     * @returns {Array<object>} { color: Color, area: number } の配列
     */
    function getSelectedSwatchColors(doc) {
        var swatchColorEntries = [];
        var selectedSwatches = doc.swatches.getSelected();
        if (!selectedSwatches || selectedSwatches.length === 0) return swatchColorEntries;

        for (var i = 0; i < selectedSwatches.length; i++) {
            var swatchColor = selectedSwatches[i].color;
            if (!swatchColor) continue;

            /* [なし]・パターンは対象外 / Skip [None] and pattern swatches */
            if (swatchColor.typename === "NoColor" || swatchColor.typename === "PatternColor") continue;

            if (swatchColor.typename === "GradientColor") {
                var stopColors = getGradientStopColors(swatchColor);
                for (var k = 0; k < stopColors.length; k++) {
                    swatchColorEntries.push({ color: stopColors[k], area: 1 });
                }
                continue;
            }
            /* 特色スウォッチは元のプロセスカラーに濃度を掛けて使う / Use a spot swatch as its tinted process color */
            if (swatchColor.typename === "SpotColor") swatchColor = resolveSpotColor(swatchColor);
            swatchColorEntries.push({ color: swatchColor, area: 1 });
        }
        return swatchColorEntries;
    }

    // =========================================
    // 代表色の選出 / Representative color selection
    // =========================================

    /**
     * エントリの明度を返す
     * @param {object} entry - { r, g, b } を持つエントリ
     * @returns {number} 明度
     */
    function getLuminance(entry) {
        return entry.r * 0.299 + entry.g * 0.587 + entry.b * 0.114;
    }

    /**
     * 2つのエントリの RGB 距離の2乗を返す
     * @param {object} entryA - 比較元のエントリ
     * @param {object} entryB - 比較先のエントリ
     * @returns {number} 距離の2乗
     */
    function getColorDistance(entryA, entryB) {
        var dr = entryA.r - entryB.r;
        var dg = entryA.g - entryB.g;
        var db = entryA.b - entryB.b;
        return dr * dr + dg * dg + db * db;
    }

    /**
     * 最も暗いエントリの位置を返す
     * @param {Array<object>} paletteEntries - { r, g, b } を持つエントリの配列
     * @returns {number} 最も暗いエントリのインデックス
     */
    function findDarkestIndex(paletteEntries) {
        var darkestIndex = 0;
        var minLuminance = Infinity;
        for (var i = 0; i < paletteEntries.length; i++) {
            var luminance = getLuminance(paletteEntries[i]);
            if (luminance < minLuminance) {
                minLuminance = luminance;
                darkestIndex = i;
            }
        }
        return darkestIndex;
    }

    /**
     * 最も暗い色から始めて、最近傍法でグラデーション風に並べ替える
     * @param {Array<object>} paletteEntries - { r, g, b } を持つエントリの配列
     * @returns {Array<object>} 並べ替えたエントリの配列
     */
    function sortByNearest(paletteEntries) {
        if (paletteEntries.length <= 1) return paletteEntries.slice();

        var remainingEntries = paletteEntries.slice();
        var sortedEntries = [remainingEntries.splice(findDarkestIndex(remainingEntries), 1)[0]];

        while (remainingEntries.length > 0) {
            var lastEntry = sortedEntries[sortedEntries.length - 1];
            var nearestIndex = 0;
            var nearestDistance = Infinity;
            for (var i = 0; i < remainingEntries.length; i++) {
                var distance = getColorDistance(lastEntry, remainingEntries[i]);
                if (distance < nearestDistance) {
                    nearestDistance = distance;
                    nearestIndex = i;
                }
            }
            sortedEntries.push(remainingEntries.splice(nearestIndex, 1)[0]);
        }
        return sortedEntries;
    }

    /**
     * カラー配列を RGB 付きのエントリに変換し、最近傍法で並べ替える
     * @param {Array<object>} colorEntries - { color, area } の配列
     * @returns {Array<object>} { color, area, r, g, b } の配列
     */
    function buildOrderedPaletteEntries(colorEntries) {
        var paletteEntries = [];
        for (var i = 0; i < colorEntries.length; i++) {
            if (!colorEntries[i]) continue;

            var rgb = colorToRGB(colorEntries[i].color);
            paletteEntries.push({
                color: colorEntries[i].color,
                area: colorEntries[i].area || 1,
                r: rgb[0],
                g: rgb[1],
                b: rgb[2]
            });
        }
        return sortByNearest(paletteEntries);
    }

    /**
     * 最大距離法で N 色を選ぶ（面積で重み付け）
     * スコア = 既選択色との最小距離 × pow(面積 / 平均面積, 0.75)
     * 面積が平均の4倍なら重み約2.83倍、1/4なら約0.35倍で、sqrt より強く面積を反映する。
     * @param {Array<object>} paletteEntries - { color, area, r, g, b } の配列
     * @param {number} pickCount - 選出する色数
     * @returns {Array<object>} 選出したエントリの配列
     */
    function selectByMaxDistance(paletteEntries, pickCount) {
        if (paletteEntries.length <= pickCount) return paletteEntries.slice();

        var areaWeights = buildAreaWeights(paletteEntries);
        var isUsed = [];
        for (var i = 0; i < paletteEntries.length; i++) isUsed.push(false);

        /* 最初の色は最も暗い色 / The first color is the darkest one */
        var firstIndex = findDarkestIndex(paletteEntries);
        var selectedEntries = [paletteEntries[firstIndex]];
        isUsed[firstIndex] = true;

        /* 既選択色から最も遠い色を順に選ぶ / Repeatedly pick the color farthest from the selected set */
        while (selectedEntries.length < pickCount) {
            var farthestIndex = findFarthestIndex(paletteEntries, selectedEntries, areaWeights, isUsed);
            selectedEntries.push(paletteEntries[farthestIndex]);
            isUsed[farthestIndex] = true;
        }

        return selectedEntries;
    }

    /**
     * エントリごとの面積の重みを求める
     * @param {Array<object>} paletteEntries - { area } を持つエントリの配列
     * @returns {Array<number>} 面積の重みの配列
     */
    function buildAreaWeights(paletteEntries) {
        var totalArea = 0;
        for (var i = 0; i < paletteEntries.length; i++) {
            totalArea += (paletteEntries[i].area || 1);
        }
        var averageArea = totalArea / paletteEntries.length;

        var areaWeights = [];
        for (var k = 0; k < paletteEntries.length; k++) {
            areaWeights.push(Math.pow((paletteEntries[k].area || 1) / averageArea, 0.75));
        }
        return areaWeights;
    }

    /**
     * 既に選んだ色から最も遠いエントリの位置を返す（面積で重み付け）
     * @param {Array<object>} paletteEntries - 候補のエントリ配列
     * @param {Array<object>} selectedEntries - 既に選んだエントリ配列
     * @param {Array<number>} areaWeights - エントリごとの面積の重み
     * @param {Array<boolean>} isUsed - 選出済みかどうかの配列
     * @returns {number} 次に選ぶエントリのインデックス
     */
    function findFarthestIndex(paletteEntries, selectedEntries, areaWeights, isUsed) {
        var bestIndex = -1;
        var bestScore = -1;

        for (var i = 0; i < paletteEntries.length; i++) {
            if (isUsed[i]) continue;

            var minDistance = Infinity;
            for (var k = 0; k < selectedEntries.length; k++) {
                var distance = getColorDistance(paletteEntries[i], selectedEntries[k]);
                if (distance < minDistance) minDistance = distance;
            }

            var score = minDistance * areaWeights[i];
            if (score > bestScore) {
                bestScore = score;
                bestIndex = i;
            }
        }
        return bestIndex;
    }

    /**
     * エントリが「ほぼ白」かどうかを判定する
     * RGB の明るさで白候補を絞り、可能なら CMYK 合計量で確認する。
     * @param {object} entry - { color, r, g, b } を持つエントリ
     * @returns {boolean} ほぼ白なら true
     */
    function isNearlyWhite(entry) {
        if (entry.r < NEAR_WHITE_RGB_MIN || entry.g < NEAR_WHITE_RGB_MIN || entry.b < NEAR_WHITE_RGB_MIN) {
            return false;
        }
        var cmyk = colorToCMYKVals(entry.color);
        /* CMYK が取得できない場合は RGB 条件のみで判定する / Fall back to the RGB condition alone */
        if (!cmyk) return true;
        return (cmyk[0] + cmyk[1] + cmyk[2] + cmyk[3]) <= NEAR_WHITE_CMYK_TOTAL_MAX;
    }

    /**
     * エントリが「ほぼ黒」かどうかを判定する
     * RGB の暗さで黒候補を絞り、可能なら CMYK 合計量または K 値で確認する。
     * @param {object} entry - { color, r, g, b } を持つエントリ
     * @returns {boolean} ほぼ黒なら true
     */
    function isNearlyBlack(entry) {
        if (entry.r > NEAR_BLACK_RGB_MAX || entry.g > NEAR_BLACK_RGB_MAX || entry.b > NEAR_BLACK_RGB_MAX) {
            return false;
        }
        var cmyk = colorToCMYKVals(entry.color);
        /* CMYK が取得できない場合は RGB 条件のみで判定する / Fall back to the RGB condition alone */
        if (!cmyk) return true;
        return ((cmyk[0] + cmyk[1] + cmyk[2] + cmyk[3]) >= NEAR_BLACK_CMYK_TOTAL_MIN || cmyk[3] >= NEAR_BLACK_K_MIN);
    }

    /**
     * 11色行の候補エントリを作る（直前の行から選ぶときも「ほぼ白／ほぼ黒」の除外を効かせる）
     * @param {Array<object>} paletteEntries - 全カラーのエントリ配列
     * @param {Array<object>} previousRow - 直前の行で選ばれたエントリ配列
     * @returns {Array<object>} 11色行の候補エントリ配列
     */
    function getElevenRowSourceColors(paletteEntries, previousRow) {
        var filtered = [];
        for (var i = 0; i < paletteEntries.length; i++) {
            if (!isNearlyWhite(paletteEntries[i]) && !isNearlyBlack(paletteEntries[i])) filtered.push(paletteEntries[i]);
        }
        if (filtered.length === 0) filtered = paletteEntries;
        if (!previousRow) return filtered;

        var filteredKeys = {};
        for (var k = 0; k < filtered.length; k++) {
            filteredKeys[rgbKey(filtered[k].r, filtered[k].g, filtered[k].b)] = true;
        }

        var cascadedEntries = [];
        for (var j = 0; j < previousRow.length; j++) {
            if (filteredKeys[rgbKey(previousRow[j].r, previousRow[j].g, previousRow[j].b)]) {
                cascadedEntries.push(previousRow[j]);
            }
        }
        return (cascadedEntries.length > 0) ? cascadedEntries : filtered;
    }

    /**
     * 16 → 11 → 8 → 5 の段階的減色で全行の代表色をまとめて選ぶ
     * 16色行を出力しない場合も、以降の行の入力になるため必ず選出する。
     * @param {Array<object>} paletteEntries - 全カラーのエントリ配列
     * @returns {object} 色数をキーにしたエントリ配列のマップ
     */
    function buildAllPaletteRows(paletteEntries) {
        var rowsByCount = { 16: [], 11: [], 8: [], 5: [] };
        if (!paletteEntries || !paletteEntries.length) return rowsByCount;

        rowsByCount[16] = sortByNearest(selectByMaxDistance(paletteEntries, 16));
        var previousRow = rowsByCount[16];

        var rowCounts = [11, 8, 5];
        for (var i = 0; i < rowCounts.length; i++) {
            var rowCount = rowCounts[i];
            /* 11色行だけは「ほぼ白／ほぼ黒」を除いた候補から選ぶ / Only the 11-color row drops near-white and near-black */
            var sourceEntries = (rowCount === 11)
                ? getElevenRowSourceColors(paletteEntries, previousRow)
                : previousRow;

            previousRow = selectByMaxDistance(sourceEntries, rowCount);
            rowsByCount[rowCount] = sortByNearest(previousRow);
        }
        return rowsByCount;
    }

    /**
     * 描画とスウォッチ登録で共有する行の選出結果と寸法を求める
     * 選出結果は出力オプションに依存しないため、処理対象1件につき1回だけ求めればよい。
     * @param {number} sourceWidth - 元オブジェクトの幅
     * @param {Array<object>} colorEntries - { color, area } の配列
     * @returns {object} { rowsByCount, gap, squareSize }
     */
    function buildPaletteRowPlan(sourceWidth, colorEntries) {
        var gap = (sourceWidth / PALETTE_MAX_COLUMNS) * PALETTE_GAP_RATIO;
        return {
            rowsByCount: buildAllPaletteRows(buildOrderedPaletteEntries(colorEntries)),
            gap: gap,
            squareSize: (sourceWidth - (PALETTE_MAX_COLUMNS - 1) * gap) / PALETTE_MAX_COLUMNS
        };
    }

    // =========================================
    // スウォッチ登録 / Swatch registration
    // =========================================

    /**
     * 指定した名前のスウォッチが既にあるかを調べる
     * @param {Document} doc - 対象ドキュメント
     * @param {string} swatchName - 調べる名前
     * @returns {boolean} 存在すれば true
     */
    function swatchNameExists(doc, swatchName) {
        try {
            doc.swatches.getByName(swatchName);
            return true;
        } catch (e) {
            /* 見つからないと getByName() は例外を返す / getByName() throws when there is no match */
            return false;
        }
    }

    /**
     * 指定した名前のスウォッチグループが既にあるかを調べる
     * @param {Document} doc - 対象ドキュメント
     * @param {string} swatchGroupName - 調べる名前
     * @returns {boolean} 存在すれば true
     */
    function swatchGroupNameExists(doc, swatchGroupName) {
        var swatchGroups = doc.swatchGroups;
        for (var i = 0; i < swatchGroups.length; i++) {
            if (swatchGroups[i].name === swatchGroupName) return true;
        }
        return false;
    }

    /**
     * 既存の名前と衝突しない名前を作る
     * @param {string} baseName - 基準となる名前
     * @param {function} nameExists - 名前を受け取り、使用済みなら true を返す関数
     * @returns {string} 未使用の名前
     */
    function findUnusedName(baseName, nameExists) {
        if (!nameExists(baseName)) return baseName;
        for (var i = 2; i <= UNIQUE_NAME_MAX_SUFFIX; i++) {
            var candidate = baseName + " " + i;
            if (!nameExists(candidate)) return candidate;
        }
        return baseName;
    }

    /**
     * カラーをスウォッチグループに追加する（毎回新しいスウォッチを作る）
     * @param {Document} doc - 対象ドキュメント
     * @param {SwatchGroup} swatchGroup - 追加先のスウォッチグループ
     * @param {Color} color - 追加するカラー
     * @returns {void}
     */
    function addSwatchToGroup(doc, swatchGroup, color) {
        /* 特色は元のプロセスカラーに濃度を掛けた色で登録する / Register a spot color as its tinted process color */
        if (color.typename === "SpotColor") color = resolveSpotColor(color);
        if (color.typename === "SpotColor" || color.typename === "PatternColor" ||
            color.typename === "GradientColor" || color.typename === "NoColor") {
            return;
        }

        /* 1色の登録に失敗しても残りの色は登録する / A single failure must not drop the remaining colors */
        try {
            /* 同名の既存スウォッチを流用してはいけない。Illustrator ではスウォッチは1つのグループにしか
               属せないため、addSwatch() が既存スウォッチを元のグループから「移動」させてしまう。
               colorToName() は既定スウォッチと同じ "C=0 M=100 Y=100 K=0" 形式のため衝突しやすい。
               Never reuse an existing swatch: a swatch belongs to only one group, so addSwatch() would
               move the user's swatch out of its group. colorToName() collides with the default swatch names. */
            var swatch = doc.swatches.add();
            swatch.name = findUnusedName(colorToName(color), function (candidate) {
                return swatchNameExists(doc, candidate);
            });
            swatch.color = color;
            swatchGroup.addSwatch(swatch);
        } catch (err) {
            logError(err, "addSwatchToGroup");
        }
    }

    /**
     * カラー配列からスウォッチグループを作る
     * @param {Document} doc - 対象ドキュメント
     * @param {string} groupName - スウォッチグループ名
     * @param {Array<object>} colorEntries - { color, area } の配列
     * @returns {SwatchGroup} 作成したスウォッチグループ
     */
    function createSwatchGroupFromColors(doc, groupName, colorEntries) {
        var swatchGroup = doc.swatchGroups.add();

        /* 同名グループがあると name の代入が例外になる（2回目の実行で起きる）
           Assigning a name another group already uses throws, which happens on a second run */
        swatchGroup.name = findUnusedName(groupName, function (candidate) {
            return swatchGroupNameExists(doc, candidate);
        });

        for (var i = 0; i < colorEntries.length; i++) {
            addSwatchToGroup(doc, swatchGroup, colorEntries[i].color);
        }
        return swatchGroup;
    }

    /**
     * パレットのエントリをスウォッチ登録用のカラー配列に変換する
     * @param {Array<object>} rowEntries - { color, area } を持つエントリの配列
     * @param {boolean} useCmykAdjusted - CMYK補正した色にするかどうか
     * @returns {Array<object>} { color, area } の配列
     */
    function toSwatchColors(rowEntries, useCmykAdjusted) {
        var swatchColorEntries = [];
        for (var i = 0; i < rowEntries.length; i++) {
            var baseColor = rowEntries[i].color;
            var color = useCmykAdjusted ? (buildCmykAdjustedColor(baseColor) || baseColor) : baseColor;
            swatchColorEntries.push({ color: color, area: rowEntries[i].area || 1 });
        }
        return swatchColorEntries;
    }

    /**
     * 5色・5色（CMYK補正）のスウォッチグループを作る
     * @param {Document} doc - 対象ドキュメント
     * @param {string} baseName - グループ名の基準となる名前
     * @param {Array<object>} fiveRowEntries - 5色行のエントリ配列
     * @param {object} outputOptions - 出力オプション
     * @returns {void}
     */
    function createSwatchGroupsFor5Only(doc, baseName, fiveRowEntries, outputOptions) {
        if (!fiveRowEntries || !fiveRowEntries.length) return;

        if (outputOptions.out5) {
            createSwatchGroupFromColors(doc, baseName + " - " + buildRowName(5),
                toSwatchColors(fiveRowEntries, false));
        }
        if (outputOptions.out5Adj) {
            createSwatchGroupFromColors(doc, baseName + " - " + getLabel("group.colors5Adjusted"),
                toSwatchColors(fiveRowEntries, true));
        }
    }

    // =========================================
    // パレットの描画 / Palette drawing
    // =========================================

    /**
     * ラベル用のフォントを適用する
     * @param {TextRange} textRange - 対象のテキスト範囲
     * @returns {void}
     */
    function applyLabelFont(textRange) {
        for (var i = 0; i < LABEL_FONT_NAMES.length; i++) {
            try {
                textRange.characterAttributes.textFont = app.textFonts.getByName(LABEL_FONT_NAMES[i]);
                return;
            } catch (e) {
                /* 見つからなければ次の候補を試す / Try the next candidate */
            }
        }
    }

    /**
     * 色玉に添えるラベル文字列を作る
     * @param {Color} color - 対象のカラー
     * @param {string} labelMode - "hex" / "cmyk" / "both"
     * @returns {string} ラベル文字列
     */
    function buildColorLabelText(color, labelMode) {
        var hex = rgbToHex(colorToRGB(color));
        if (labelMode === "hex") return hex;

        var cmyk = colorToCMYKVals(color);
        if (!cmyk) return hex;

        /* 色玉に適用した値をそのまま出す。5%丸めは補正行の塗りの時点で済んでいる
           Print the values actually applied: the 5% rounding already happened on the adjusted row's fill */
        var cmykText = getLabel("prefix.cmyk") +
            Math.round(cmyk[0]) + ", " + Math.round(cmyk[1]) + ", " +
            Math.round(cmyk[2]) + ", " + Math.round(cmyk[3]);

        return (labelMode === "cmyk") ? cmykText : (cmykText + "\r" + hex);
    }

    /**
     * 色玉の下にラベルを追加する
     * @param {Layer} targetLayer - テキストフレームを作るレイヤー
     * @param {Document} doc - 対象ドキュメント
     * @param {PathItem} swatchRect - 対象の色玉
     * @param {number} squareSize - 色玉の一辺
     * @param {GroupItem} labelGroup - ラベルの移動先グループ
     * @param {string} labelMode - "hex" / "cmyk" / "both"
     * @returns {void}
     */
    function addPaletteLabel(targetLayer, doc, swatchRect, squareSize, labelGroup, labelMode) {
        try {
            var fontSize = squareSize / LABEL_SIZE_RATIO;
            var labelFrame = targetLayer.textFrames.add();
            labelFrame.contents = buildColorLabelText(swatchRect.fillColor, labelMode);
            labelFrame.textRange.justification = Justification.LEFT;
            labelFrame.textRange.characterAttributes.size = fontSize;
            labelFrame.textRange.fillColor = getLabelBlackColor(doc);
            applyLabelFont(labelFrame.textRange);
            labelFrame.position = [swatchRect.left, swatchRect.top - swatchRect.height - (fontSize / 2)];
            labelFrame.move(labelGroup, ElementPlacement.PLACEATEND);
        } catch (e) {
            logError(e, "palette label add");
        }
    }

    /**
     * パレット1行分の色玉を描画する
     * @param {GroupItem|Layer} parentContainer - 描画先のグループまたはレイヤー
     * @param {string} rowName - 行のグループ名
     * @param {Array<object>} rowEntries - 行のエントリ配列
     * @param {number} rowLeft - 行の左端
     * @param {number} rowTop - 行の上端
     * @param {number} squareSize - 色玉の一辺
     * @param {number} gap - 色玉の間隔
     * @param {string|null} labelMode - ラベルの種類。null ならラベルなし
     * @param {Layer} targetLayer - ラベルを作るレイヤー
     * @param {Document} doc - 対象ドキュメント
     * @returns {GroupItem} 作成した行グループ
     */
    function drawPaletteRow(parentContainer, rowName, rowEntries, rowLeft, rowTop, squareSize, gap, labelMode, targetLayer, doc) {
        var rowGroup = parentContainer.groupItems.add();
        rowGroup.name = rowName;

        for (var i = 0; i < rowEntries.length; i++) {
            var swatchRect = rowGroup.pathItems.rectangle(rowTop, rowLeft + i * (squareSize + gap), squareSize, squareSize);
            swatchRect.stroked = false;
            swatchRect.filled = true;
            swatchRect.fillColor = rowEntries[i].color;
            if (labelMode) addPaletteLabel(targetLayer, doc, swatchRect, squareSize, rowGroup, labelMode);
        }
        return rowGroup;
    }

    /**
     * 行内の色玉を CMYK補正した色に置き換える
     * @param {GroupItem} rowGroup - 対象の行グループ
     * @returns {void}
     */
    function applyAdjustedColorsToRow(rowGroup) {
        for (var i = 0; i < rowGroup.pathItems.length; i++) {
            var adjustedColor = buildCmykAdjustedColor(rowGroup.pathItems[i].fillColor);
            if (adjustedColor) rowGroup.pathItems[i].fillColor = adjustedColor;
        }
    }

    /**
     * CMYK補正行のラベルを作り直す
     * @param {GroupItem} rowGroup - 対象の行グループ
     * @param {number} squareSize - 色玉の一辺
     * @param {object} outputOptions - 出力オプション
     * @param {Layer} targetLayer - ラベルを作るレイヤー
     * @param {Document} doc - 対象ドキュメント
     * @returns {void}
     */
    function rebuildAdjustedRowLabels(rowGroup, squareSize, outputOptions, targetLayer, doc) {
        for (var i = rowGroup.textFrames.length - 1; i >= 0; i--) {
            rowGroup.textFrames[i].remove();
        }
        if (!outputOptions.showCMYK) return;

        for (var k = 0; k < rowGroup.pathItems.length; k++) {
            addPaletteLabel(targetLayer, doc, rowGroup.pathItems[k], squareSize, rowGroup, "cmyk");
        }
    }

    /**
     * 5色行から CMYK補正した行を作る
     * 「5色」がOFFで「5色（CMYK補正）」だけONのときは、複製せず基準行をそのまま補正する。
     * @param {GroupItem} baseRowGroup - 基準となる5色行
     * @param {boolean} duplicateRow - 複製して別の行を作るかどうか
     * @param {number} squareSize - 色玉の一辺
     * @param {object} outputOptions - 出力オプション
     * @param {Layer} targetLayer - ラベルを作るレイヤー
     * @param {Document} doc - 対象ドキュメント
     * @returns {GroupItem} CMYK補正した行
     */
    function buildAdjustedFiveRow(baseRowGroup, duplicateRow, squareSize, outputOptions, targetLayer, doc) {
        var adjustedRow = baseRowGroup;
        if (duplicateRow) {
            adjustedRow = baseRowGroup.duplicate();
            adjustedRow.translate(0, -(squareSize + squareSize * ADJUSTED_ROW_GAP_RATIO));
        }

        /* 複製した行も、基準行を転用した行も「5色」のままにしない / Neither the duplicate nor the reused base row may stay named "5 Colors" */
        adjustedRow.name = getLabel("group.colors5Adjusted");
        applyAdjustedColorsToRow(adjustedRow);
        rebuildAdjustedRowLabels(adjustedRow, squareSize, outputOptions, targetLayer, doc);
        return adjustedRow;
    }

    /**
     * 指定した色数の行を出力するかどうかを判定する
     * @param {number} rowCount - 行の色数
     * @param {object} outputOptions - 出力オプション
     * @returns {boolean} 出力する場合は true
     */
    function isRowEnabled(rowCount, outputOptions) {
        if (rowCount === 11) return !!outputOptions.out11;
        if (rowCount === 8) return !!outputOptions.out8;
        if (rowCount === 5) return !!(outputOptions.out5 || outputOptions.out5Adj);
        return true;
    }

    /**
     * 行のグループ名を作る
     * @param {number} rowCount - 行の色数
     * @returns {string} グループ名
     */
    function buildRowName(rowCount) {
        var suffix = getLabel("group.colorsSuffix");
        return (uiLang === "ja") ? (rowCount + suffix) : (rowCount + " " + suffix);
    }

    /**
     * 元オブジェクトの下にカラーパレットを描画する
     * @param {Document} doc - 対象ドキュメント
     * @param {PageItem|object} originalItem - 配置の基準となるオブジェクトまたはアンカー
     * @param {object} rowPlan - buildPaletteRowPlan() の戻り値
     * @param {object} outputOptions - 出力オプション
     * @param {GroupItem} paletteContainer - 描画先グループ
     * @returns {void}
     */
    function drawSwatchSquares(doc, originalItem, rowPlan, outputOptions, paletteContainer) {
        var sourceLeft = originalItem.left;
        var sourceWidth = originalItem.width;
        var sourceBottom = originalItem.top - originalItem.height;

        var gap = rowPlan.gap;
        var rowGap = sourceWidth / PALETTE_ROW_GAP_DIVISOR;
        var firstRowTop = sourceBottom - rowPlan.squareSize;
        var targetLayer = originalItem.layer;

        if (outputOptions.out16) {
            drawPaletteRow(paletteContainer, buildRowName(16), rowPlan.rowsByCount[16],
                sourceLeft, firstRowTop, rowPlan.squareSize, gap, null, targetLayer, doc);
        }

        var rowCounts = [11, 8, 5];
        var previousRowBottom = outputOptions.out16 ? (firstRowTop - rowPlan.squareSize) : (firstRowTop + rowGap);

        for (var i = 0; i < rowCounts.length; i++) {
            var rowCount = rowCounts[i];
            if (!isRowEnabled(rowCount, outputOptions)) continue;

            var squareSize = (sourceWidth - gap * (rowCount - 1)) / rowCount;
            var rowTop = previousRowBottom - rowGap;

            /* 「5色」OFF＋「5色（CMYK補正）」ONのときは、基準行をそのまま補正行として使う / Reuse the base row when only the adjusted output is requested */
            var drawBaseRow = !(rowCount === 5 && !outputOptions.out5 && outputOptions.out5Adj);
            var labelMode = (rowCount === 5 && drawBaseRow && outputOptions.showHEX) ? "hex" : null;

            var rowGroup = drawPaletteRow(paletteContainer, buildRowName(rowCount), rowPlan.rowsByCount[rowCount],
                sourceLeft, rowTop, squareSize, gap, labelMode, targetLayer, doc);

            if (rowCount === 5 && outputOptions.out5Adj) {
                try {
                    /* 補正行の作成に失敗しても、ここまでに描いた行は残す / Keep the rows already drawn even if the adjusted row fails */
                    buildAdjustedFiveRow(rowGroup, drawBaseRow, squareSize, outputOptions, targetLayer, doc);
                } catch (e) {
                    logError(e, "adjusted five row");
                }
            }

            previousRowBottom = rowTop - squareSize;
        }
    }

    /**
     * スウォッチ選択から固定サイズの色玉パレットを描画する
     * 代表色の選出は行わず、スウォッチパネルで選んだ順のまま並べる。
     * @param {Document} doc - 対象ドキュメント
     * @param {Array<object>} colorEntries - { color, area } の配列
     * @returns {void}
     */
    function drawPaletteFromSwatches(doc, colorEntries) {
        var targetLayer = doc.activeLayer;
        if (!canHoldPalette(targetLayer)) {
            alert(getLabel("alert.lockedLayer"));
            return;
        }

        var squareSize = SWATCH_MODE_SQUARE_SIZE;
        var gap = squareSize * PALETTE_GAP_RATIO;
        var colorCount = colorEntries.length;

        /* アクティブアートボードの中央に配置 / Place at the center of the active artboard */
        var artboardRect = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
        var totalWidth = colorCount * squareSize + (colorCount - 1) * gap;
        var rowLeft = artboardRect[0] + ((artboardRect[2] - artboardRect[0]) - totalWidth) / 2;
        var rowTop = artboardRect[1] - ((artboardRect[1] - artboardRect[3]) - squareSize) / 2;

        drawPaletteRow(targetLayer, getLabel("group.swatchPalette"), colorEntries,
            rowLeft, rowTop, squareSize, gap, isCmykDocument(doc) ? "both" : "hex", targetLayer, doc);

        try {
            /* スウォッチ登録に失敗しても、描いた色玉は残す / Keep the drawn squares even if the registration fails */
            createSwatchGroupFromColors(doc, getLabel("group.swatchPalette"), colorEntries);
        } catch (e) {
            logError(e, "swatch group registration");
        }

        app.redraw();
    }

    // =========================================
    // ダイアログ / Dialogs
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

    /* 出力オプションダイアログの戻り値 / Return codes of the output options dialog */
    var DIALOG_RESULT_CANCEL = 0;
    var DIALOG_RESULT_OK = 1;
    var DIALOG_RESULT_RETRY = 2;

    /* 「選び直す」が選ばれたことを呼び出し元に伝える値 / Marker telling the caller that Reselect was clicked */
    var RETRY_OPTIONS_RESULT = "__RETRY__";

    /**
     * プリセット名を照合用に正規化する（角カッコ・空白を除き、小文字と半角数字にそろえる）
     * @param {string} presetName - プリセット名
     * @returns {string} 正規化した名前
     */
    function normalizePresetName(presetName) {
        var normalized = String(presetName).replace(/[\[\]\s]/g, "").toLowerCase();
        return normalized.replace(/[０-９]/g, function (fullWidthDigit) {
            return String.fromCharCode(fullWidthDigit.charCodeAt(0) - 0xFEE0);
        });
    }

    /**
     * 既定のトレースプリセットが一覧の何番目にあるかを返す
     * @param {Array<string>} presetNames - プリセット名の配列
     * @returns {number} 見つかった位置。無ければ -1
     */
    function findDefaultPresetIndex(presetNames) {
        for (var i = 0; i < DEFAULT_TRACING_PRESETS.length; i++) {
            var wantedName = normalizePresetName(DEFAULT_TRACING_PRESETS[i]);
            for (var k = 0; k < presetNames.length; k++) {
                if (normalizePresetName(presetNames[k]) === wantedName) return k;
            }
        }
        return -1;
    }

    /**
     * 利用できる既定のトレースプリセット名を返す
     * @returns {string|null} プリセット名。見つからない場合は null
     */
    function getDefaultTracingPresetName() {
        var presetNames = app.tracingPresetsList;
        if (!presetNames || !presetNames.length) return null;

        var defaultIndex = findDefaultPresetIndex(presetNames);
        return (defaultIndex >= 0) ? presetNames[defaultIndex] : null;
    }

    /**
     * トレースプリセットを標準（[]付き）とユーザー定義に分類する
     * @param {Array<string>} presetNames - プリセット名の配列
     * @returns {object} { builtIn: Array<string>, custom: Array<string> }
     */
    function categorizePresets(presetNames) {
        var builtInNames = [];
        var customNames = [];
        for (var i = 0; i < presetNames.length; i++) {
            if (presetNames[i].charAt(0) === "[") {
                builtInNames.push(presetNames[i]);
            } else {
                customNames.push(presetNames[i]);
            }
        }
        return { builtIn: builtInNames, custom: customNames };
    }

    /**
     * 見出し付きのプリセット一覧を追加する
     * @param {Group} parentRow - 追加先の行グループ
     * @param {string} headerText - 一覧の見出し
     * @param {Array<string>} presetNames - プリセット名の配列
     * @param {string} tooltipText - ツールチップ
     * @returns {ListBox} 追加した一覧
     */
    function addPresetList(parentRow, headerText, presetNames, tooltipText) {
        var presetColumn = addColumnGroup(parentRow);
        presetColumn.add("statictext", undefined, headerText);

        var presetList = presetColumn.add("listbox", undefined, presetNames);
        presetList.preferredSize = PRESET_LIST_SIZE;
        presetList.helpTip = tooltipText;
        return presetList;
    }

    /**
     * トレースプリセット選択ダイアログを表示する
     * @param {Array<string>} presetNames - プリセット名の配列
     * @returns {string|null} 選択したプリセット名。キャンセル時は null
     */
    function showPresetDialog(presetNames) {
        var presetCategories = categorizePresets(presetNames);

        var presetDialog = new Window("dialog", getLabel("dialog.preset"));
        setupWindow(presetDialog);

        var presetListRow = presetDialog.add("group");
        setupRow(presetListRow, "fill", COLUMN_SPACING);
        presetListRow.alignChildren = ["fill", "fill"];

        var builtInPresetList = addPresetList(presetListRow, getLabel("listHeader.presetBuiltIn"),
            presetCategories.builtIn, getLabel("tooltip.presetBuiltIn"));
        var customPresetList = addPresetList(presetListRow, getLabel("listHeader.presetCustom"),
            presetCategories.custom, getLabel("tooltip.presetCustom"));

        /* 2つのリストで同時に選択させない / Keep only one list selected at a time */
        builtInPresetList.onChange = function () {
            if (builtInPresetList.selection) customPresetList.selection = null;
        };
        customPresetList.onChange = function () {
            if (customPresetList.selection) builtInPresetList.selection = null;
        };

        /* 既定プリセット（6色変換）を標準・ユーザー定義の順に探し、無ければ最後のユーザー定義を選ぶ
           Look for the default preset (6 Colors) in the built-in list then the custom one, otherwise fall back to the last custom preset */
        var defaultBuiltInIndex = findDefaultPresetIndex(presetCategories.builtIn);
        var defaultCustomIndex = findDefaultPresetIndex(presetCategories.custom);
        if (defaultBuiltInIndex >= 0) {
            builtInPresetList.selection = defaultBuiltInIndex;
        } else if (defaultCustomIndex >= 0) {
            customPresetList.selection = defaultCustomIndex;
        } else if (presetCategories.custom.length > 0) {
            customPresetList.selection = presetCategories.custom.length - 1;
        } else if (presetCategories.builtIn.length > 0) {
            builtInPresetList.selection = 0;
        }

        var presetButtonRow = addButtonRow(presetDialog);
        var btnCancel = presetButtonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnOK = presetButtonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        alignRightOnlyButtonRow(presetButtonRow);

        prepareDialogWindow(presetDialog, SCRIPT_NAME + "_preset");
        if (presetDialog.show() !== 1) return null;
        if (builtInPresetList.selection) return builtInPresetList.selection.text;
        if (customPresetList.selection) return customPresetList.selection.text;
        return null;
    }

    /**
     * 出力オプションダイアログのコントロールを組み立てる
     * @param {Window} outputDialog - 対象のダイアログ
     * @returns {object} 作成したコントロールをまとめたオブジェクト
     */
    function buildOutputOptionsControls(outputDialog) {
        var rowScopeRow = outputDialog.add("group");
        setupRow(rowScopeRow, "center");
        var allRowsRadio = rowScopeRow.add("radiobutton", undefined, getLabel("radio.allRows"));
        allRowsRadio.helpTip = getLabel("tooltip.allRows");
        var fiveRowsOnlyRadio = rowScopeRow.add("radiobutton", undefined, getLabel("radio.fiveRowsOnly"));
        fiveRowsOnlyRadio.helpTip = getLabel("tooltip.fiveRowsOnly");

        var optionColumnsRow = outputDialog.add("group");
        setupRow(optionColumnsRow, "fill", COLUMN_SPACING);
        optionColumnsRow.alignChildren = ["fill", "top"];

        var outputRowsPanel = addPanel(addColumnGroup(optionColumnsRow), getLabel("panel.outputRows"), PANEL_ITEM_SPACING);
        var count16Checkbox = addLeftCheckbox(outputRowsPanel, getLabel("checkbox.count16"), getLabel("tooltip.count16"));
        var count11Checkbox = addLeftCheckbox(outputRowsPanel, getLabel("checkbox.count11"), getLabel("tooltip.count11"));
        var count8Checkbox = addLeftCheckbox(outputRowsPanel, getLabel("checkbox.count8"), getLabel("tooltip.count8"));
        var count5Checkbox = addLeftCheckbox(outputRowsPanel, getLabel("checkbox.count5"), getLabel("tooltip.count5"));
        var count5AdjustedCheckbox = addLeftCheckbox(outputRowsPanel, getLabel("checkbox.count5Adjusted"), getLabel("tooltip.count5Adjusted"));

        var colorInfoPanel = addPanel(addColumnGroup(optionColumnsRow), getLabel("panel.colorInfo"), PANEL_ITEM_SPACING);
        var hexCheckbox = addLeftCheckbox(colorInfoPanel, getLabel("checkbox.hex"), getLabel("tooltip.hexLabel"));
        var cmykCheckbox = addLeftCheckbox(colorInfoPanel, getLabel("checkbox.cmyk"), getLabel("tooltip.cmykLabel"));

        var fitViewRow = outputDialog.add("group");
        setupRow(fitViewRow, "left");
        fitViewRow.margins = FIT_VIEW_ROW_MARGINS;
        var fitViewCheckbox = fitViewRow.add("checkbox", undefined, getLabel("checkbox.fitView"));
        fitViewCheckbox.value = true;
        fitViewCheckbox.helpTip = getLabel("tooltip.fitView");

        return {
            allRowsRadio: allRowsRadio,
            fiveRowsOnlyRadio: fiveRowsOnlyRadio,
            count16Checkbox: count16Checkbox,
            count11Checkbox: count11Checkbox,
            count8Checkbox: count8Checkbox,
            count5Checkbox: count5Checkbox,
            count5AdjustedCheckbox: count5AdjustedCheckbox,
            hexCheckbox: hexCheckbox,
            cmykCheckbox: cmykCheckbox,
            fitViewCheckbox: fitViewCheckbox
        };
    }

    /**
     * 出力オプションダイアログの最下部にボタン列を追加する（左＝選び直す／右＝キャンセル・OK）
     * @param {Window} outputDialog - 対象のダイアログ
     * @param {function} canAccept - OK を受け付けてよいかを返す関数
     * @returns {void}
     */
    function addOutputDialogButtons(outputDialog, canAccept) {
        var buttonRow = addButtonRow(outputDialog);

        var btnRetry = buttonRow.leftGroup.add("button", undefined, getLabel("button.retry"));
        btnRetry.preferredSize = DIALOG_BUTTON_SIZE;
        btnRetry.helpTip = getLabel("tooltip.retry");

        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        btnCancel.preferredSize = DIALOG_BUTTON_SIZE;
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);
        btnOK.preferredSize = DIALOG_BUTTON_SIZE;

        btnRetry.onClick = function () {
            outputDialog.close(DIALOG_RESULT_RETRY);
        };
        btnCancel.onClick = function () {
            outputDialog.close(DIALOG_RESULT_CANCEL);
        };
        btnOK.onClick = function () {
            if (canAccept()) outputDialog.close(DIALOG_RESULT_OK);
        };
    }

    /**
     * 出力オプションダイアログを表示する
     * @param {function} onPreviewChange - 設定変更時に呼ばれるプレビュー更新関数
     * @param {function} onFitView - 「画面にフィット」がONのときに呼ばれる関数
     * @returns {object|string|null} 出力オプション、RETRY_OPTIONS_RESULT、キャンセル時は null
     */
    function showOutputOptionsDialog(onPreviewChange, onFitView) {
        var outputDialog = new Window("dialog", getLabel("dialog.output"));
        setupWindow(outputDialog);

        var controls = buildOutputOptionsControls(outputDialog);
        var allRowsRadio = controls.allRowsRadio;
        var fiveRowsOnlyRadio = controls.fiveRowsOnlyRadio;
        var count16Checkbox = controls.count16Checkbox;
        var count11Checkbox = controls.count11Checkbox;
        var count8Checkbox = controls.count8Checkbox;
        var count5Checkbox = controls.count5Checkbox;
        var count5AdjustedCheckbox = controls.count5AdjustedCheckbox;
        var hexCheckbox = controls.hexCheckbox;
        var cmykCheckbox = controls.cmykCheckbox;
        var fitViewCheckbox = controls.fitViewCheckbox;

        /* CMYKラベルは CMYK ドキュメントでのみ意味を持つ / CMYK labels only make sense in a CMYK document */
        var canUseCmykLabels = isCmykDocument(app.activeDocument);
        if (!canUseCmykLabels) cmykCheckbox.helpTip = getLabel("tooltip.cmykDocOnly");

        /* 「5色の行のみ」で伏せる行と、出力対象になりうる行 / Rows hidden by "5-color rows only", and every row that can be output */
        var wideRowCheckboxes = [count16Checkbox, count11Checkbox, count8Checkbox];
        var rowCheckboxes = [count16Checkbox, count11Checkbox, count8Checkbox, count5Checkbox, count5AdjustedCheckbox];

        var initialOnCheckboxes = rowCheckboxes.concat([hexCheckbox, cmykCheckbox]);
        for (var i = 0; i < initialOnCheckboxes.length; i++) initialOnCheckboxes[i].value = true;
        allRowsRadio.value = false;
        fiveRowsOnlyRadio.value = true;

        var isInitializing = true;
        /* 「すべての行」に戻したときに復元する 16／11／8色の状態 / State of the 16/11/8 rows, restored when switching back to "All rows" */
        var savedWideRowState = null;
        var isFiveRowsOnlyScope = false;

        /**
         * 現在の設定から出力オプションを組み立てる
         * @returns {object} 出力オプション
         */
        function getCurrentOptions() {
            return {
                out16: count16Checkbox.value,
                out11: count11Checkbox.value,
                out8: count8Checkbox.value,
                out5: count5Checkbox.value,
                out5Adj: count5AdjustedCheckbox.value,
                showHEX: hexCheckbox.value,
                showCMYK: cmykCheckbox.value
            };
        }

        /**
         * 「画面にフィット」がONのときだけビューを合わせる
         * @returns {void}
         */
        function applyFitView() {
            if (!onFitView || !fitViewCheckbox.value) return;
            try {
                onFitView();
            } catch (e) {
                logError(e, "fit view");
            }
        }

        /**
         * プレビュー更新を通知する
         * @returns {void}
         */
        function notifyPreviewChange() {
            /* 初期化中の重複描画を避ける / Avoid redundant redraws while initializing */
            if (isInitializing || !onPreviewChange) return;
            try {
                onPreviewChange(getCurrentOptions());
            } catch (e) {
                logError(e, "notify preview");
            }
            applyFitView();
        }

        /**
         * カラー情報チェックボックスの有効／無効を更新する
         * @param {boolean} doNotify - プレビュー更新を通知するかどうか
         * @returns {void}
         */
        function updateColorInfoAvailability(doNotify) {
            hexCheckbox.enabled = count5Checkbox.value;
            if (!count5Checkbox.value) hexCheckbox.value = false;

            cmykCheckbox.enabled = (count5AdjustedCheckbox.value && canUseCmykLabels);
            if (!count5AdjustedCheckbox.value || !canUseCmykLabels) cmykCheckbox.value = false;

            if (doNotify !== false) notifyPreviewChange();
        }

        /**
         * 「すべての行」／「5色の行のみ」の切り替えを反映する
         * @param {boolean} doNotify - プレビュー更新を通知するかどうか
         * @returns {void}
         */
        function updateRowScope(doNotify) {
            var i;
            if (fiveRowsOnlyRadio.value) {
                /* 選択済みのラジオを押し直してもOFFにした状態を控えないようにする
                   Clicking the already-selected radio must not overwrite the snapshot with the cleared state */
                if (!isFiveRowsOnlyScope) {
                    savedWideRowState = [];
                    for (i = 0; i < wideRowCheckboxes.length; i++) savedWideRowState.push(wideRowCheckboxes[i].value);
                }

                /* 5色の行のみ: 他の行をOFFにして操作できないようにする / 5-rows-only: force the other rows off and disable them */
                for (i = 0; i < wideRowCheckboxes.length; i++) {
                    wideRowCheckboxes[i].value = false;
                    wideRowCheckboxes[i].enabled = false;
                }
                isFiveRowsOnlyScope = true;
            } else {
                for (i = 0; i < wideRowCheckboxes.length; i++) {
                    wideRowCheckboxes[i].enabled = true;
                    if (savedWideRowState) wideRowCheckboxes[i].value = !!savedWideRowState[i];
                }
                isFiveRowsOnlyScope = false;
            }

            if (doNotify !== false) notifyPreviewChange();
        }

        allRowsRadio.onClick = function () { updateRowScope(true); };
        fiveRowsOnlyRadio.onClick = function () { updateRowScope(true); };

        fitViewCheckbox.onClick = applyFitView;

        count16Checkbox.onClick = notifyPreviewChange;
        count11Checkbox.onClick = notifyPreviewChange;
        count8Checkbox.onClick = notifyPreviewChange;
        hexCheckbox.onClick = notifyPreviewChange;
        cmykCheckbox.onClick = notifyPreviewChange;

        count5Checkbox.onClick = function () {
            updateColorInfoAvailability(false);
            notifyPreviewChange();
        };
        count5AdjustedCheckbox.onClick = function () {
            updateColorInfoAvailability(false);
            /* 5色（CMYK補正）をONにしたらCMYKラベルも自動でONにする / Turn CMYK labels on together with the adjusted row */
            if (count5AdjustedCheckbox.value && cmykCheckbox.enabled) cmykCheckbox.value = true;
            notifyPreviewChange();
        };

        addOutputDialogButtons(outputDialog, function () {
            for (var k = 0; k < rowCheckboxes.length; k++) {
                if (rowCheckboxes[k].value) return true;
            }
            alert(getLabel("alert.noRow"));
            return false;
        });

        /* すべてのコントロールを作ってから初期状態を反映する / Apply the initial state after every control exists */
        updateColorInfoAvailability(false);
        updateRowScope(false);
        isInitializing = false;
        notifyPreviewChange();

        addVersionFooter(outputDialog);
        prepareDialogWindow(outputDialog, SCRIPT_NAME);
        var dialogResult = outputDialog.show();

        if (dialogResult === DIALOG_RESULT_RETRY) return RETRY_OPTIONS_RESULT;
        if (dialogResult !== DIALOG_RESULT_OK) return null;
        return getCurrentOptions();
    }

    /**
     * 進捗ウィンドウを作る
     * @param {number} maxProgressValue - 進捗バーの最大値
     * @returns {object} { window: Window, set: function, close: function }
     */
    function createProgressWindow(maxProgressValue) {
        var progressWindow = new Window("palette", getLabel("dialog.progress"));
        setupWindow(progressWindow);

        var progressText = progressWindow.add("statictext", undefined, getLabel("progress.preparing"));
        progressText.characters = PROGRESS_TEXT_CHARS;
        progressText.alignment = ["fill", "center"];

        var progressBar = progressWindow.add("progressbar", undefined, 0, Math.max(1, maxProgressValue));
        progressBar.preferredSize = PROGRESS_BAR_SIZE;

        progressWindow.show();
        progressWindow.update();

        return {
            window: progressWindow,
            set: function (value, labelText) {
                try {
                    if (labelText) progressText.text = labelText;
                    progressBar.value = Math.max(0, Math.min(progressBar.maxvalue, value));
                    progressWindow.update();
                    app.redraw();
                } catch (e) {
                    /* 進捗ウィンドウはユーザーが閉じられる。閉じたあとの更新で処理ごと止めない
                       The progress palette can be closed by the user; an update after that must not stop the run */
                    logError(e, "progress update");
                }
            },
            close: function () {
                try {
                    progressWindow.close();
                } catch (e) {
                    logError(e, "progress close");
                }
            }
        };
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
    // 処理対象の組み立て / Building the task list
    // =========================================

    /**
     * 座標範囲からパレット配置用のアンカーを作る
     * @param {Array<number>} bounds - [左, 上, 右, 下]
     * @param {Layer} layer - 対象のレイヤー
     * @returns {object} パレット配置用のアンカー
     */
    function createBoundsAnchor(bounds, layer) {
        return {
            typename: "BoundsAnchor",
            left: bounds[0],
            top: bounds[1],
            width: bounds[2] - bounds[0],
            height: bounds[1] - bounds[3],
            layer: layer,
            geometricBounds: bounds
        };
    }

    /**
     * 複数オブジェクト全体の境界からパレット配置用アンカーを作る
     * @param {Array<PageItem>} targetItems - 対象のオブジェクト配列
     * @param {PageItem} fallbackItem - 境界が取れない場合に返すオブジェクト
     * @returns {object|PageItem} アンカー、または fallbackItem
     */
    function buildPaletteAnchorFromItems(targetItems, fallbackItem) {
        if (!targetItems || !targetItems.length || !fallbackItem) return fallbackItem;

        /* 測れないもの（中身が空のテキストグループなど）は飛ばし、クリップグループはマスクで測る
           Skip items that cannot be measured (an empty text group etc.); clip groups are measured by their mask */
        var unionBounds = getClipAwareUnionBounds(targetItems, false);
        if (!unionBounds) return fallbackItem;
        return createBoundsAnchor(unionBounds, fallbackItem.layer);
    }

    /**
     * ユーザー設定に従ったラスタライズ設定を作る
     * @returns {RasterizeOptions} ラスタライズ設定
     */
    function createRasterizeOptions() {
        var rasterizeOptions = new RasterizeOptions();
        rasterizeOptions.resolution = RASTERIZE_RESOLUTION;
        rasterizeOptions.transparency = RASTERIZE_TRANSPARENCY;
        rasterizeOptions.padding = RASTERIZE_PADDING;
        rasterizeOptions.antiAliasing = RASTERIZE_ANTIALIAS;
        rasterizeOptions.backgroundBlack = false;
        return rasterizeOptions;
    }

    /**
     * 選択を処理対象の一覧に整える
     * クリップグループはここではラスタライズせず、クリップ範囲だけをパレット配置の基準として控える。
     * 実際のラスタライズは作業用レイヤーの複製に対して行うため、元のオブジェクトは変化しない。
     * @param {Array<PageItem>} selection - 選択中のオブジェクト
     * @returns {Array<object>} { item: PageItem, clipAnchor: object|null } の配列
     */
    function buildSourceEntries(selection) {
        var sourceEntries = [];

        for (var i = 0; i < selection.length; i++) {
            if (selection[i].typename !== "GroupItem" || !selection[i].clipped) {
                sourceEntries.push({ item: selection[i], clipAnchor: null });
                continue;
            }

            /* クリップ範囲はパレット配置の基準として控える / Keep the clip bounds as the palette anchor */
            var clipBounds = getClipAwareBounds(selection[i], false) || selection[i].geometricBounds;
            sourceEntries.push({ item: selection[i], clipAnchor: createBoundsAnchor(clipBounds, selection[i].layer) });
        }
        return sourceEntries;
    }

    /**
     * 処理対象を「何から色を取るか」と「どこにパレットを置くか」に分けて組み立てる
     * ラスター／配置画像は個別に、ベクターとテキストはまとめて1件として扱う。
     * @param {Array<object>} sourceEntries - buildSourceEntries() の戻り値
     * @returns {object} { tasks, vectorItems, textItems }
     */
    function buildExtractionPlan(sourceEntries) {
        var paletteTasks = [];
        var vectorItems = [];
        var textItems = [];

        for (var i = 0; i < sourceEntries.length; i++) {
            var item = sourceEntries[i].item;
            var clipAnchor = sourceEntries[i].clipAnchor;
            var typeName = item.typename;

            if (clipAnchor) {
                /* クリップグループは複製をラスタライズしてから扱い、配置はクリップ範囲を基準にする
                   A clipped group is rasterized as a duplicate, and the palette is placed by the clip bounds */
                paletteTasks.push({
                    type: "raster",
                    originalItem: clipAnchor,
                    workSource: item,
                    rasterizeBounds: clipAnchor.geometricBounds
                });
            } else if (typeName === "PlacedItem" || typeName === "RasterItem") {
                paletteTasks.push({
                    type: "raster",
                    originalItem: item,
                    workSource: null,
                    rasterizeBounds: null
                });
            } else if (typeName === "PathItem" || typeName === "CompoundPathItem" || typeName === "GroupItem") {
                vectorItems.push(item);
            } else if (typeName === "TextFrame") {
                textItems.push(item);
            }
        }

        if (vectorItems.length > 0 || textItems.length > 0) {
            var anchorItems = vectorItems.concat(textItems);
            var anchorBase = (vectorItems.length > 0) ? vectorItems[0] : textItems[0];
            paletteTasks.push({ type: "vector", originalItem: buildPaletteAnchorFromItems(anchorItems, anchorBase) });
        }

        return { tasks: paletteTasks, vectorItems: vectorItems, textItems: textItems };
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * ベクターとテキストを作業用レイヤーに複製し、1つのグループにまとめる
     * テキストは複製後にアウトライン化する。
     * @param {Layer} workLayer - 作業用レイヤー
     * @param {Array<PageItem>} vectorItems - ベクターオブジェクトの配列
     * @param {Array<TextFrame>} textItems - テキストフレームの配列
     * @returns {GroupItem} 複製をまとめたグループ
     */
    function duplicateVectorsAndText(workLayer, vectorItems, textItems) {
        var vectorGroup = workLayer.groupItems.add();

        for (var i = vectorItems.length - 1; i >= 0; i--) {
            vectorItems[i].duplicate().move(vectorGroup, ElementPlacement.PLACEATEND);
        }

        for (var k = textItems.length - 1; k >= 0; k--) {
            var duplicatedText = textItems[k].duplicate();
            duplicatedText.move(vectorGroup, ElementPlacement.PLACEATEND);

            try {
                /* createOutline() の戻り値を明示的に扱う。環境によっては新規オブジェクトが返り、
                   元の TextFrame が残ることがあるため、戻り値を無視しない。
                   失敗した場合は複製テキストを残して続行する（collectFillColors() は TextFrame を拾わないため色抽出の対象外になる）。 */
                var outlinedText = duplicatedText.createOutline();
                if (outlinedText) outlinedText.move(vectorGroup, ElementPlacement.PLACEATEND);
            } catch (e) {
                logError(e, "text outline");
            }
        }

        return vectorGroup;
    }

    /**
     * 処理対象を作業用レイヤーに複製する
     * クリップグループの複製は、ここでクリップ範囲どおりにラスタライズする。
     * @param {Document} doc - 対象ドキュメント
     * @param {Layer} workLayer - 作業用レイヤー
     * @param {object} extractionPlan - buildExtractionPlan() の戻り値
     * @returns {Array<object>} { type, originalItem, workItem } の配列
     */
    function duplicateTasksToWorkLayer(doc, workLayer, extractionPlan) {
        var workTasks = [];

        for (var i = 0; i < extractionPlan.tasks.length; i++) {
            var paletteTask = extractionPlan.tasks[i];
            if (paletteTask.type === "vector") {
                workTasks.push({
                    type: "vector",
                    originalItem: paletteTask.originalItem,
                    workItem: duplicateVectorsAndText(workLayer, extractionPlan.vectorItems, extractionPlan.textItems)
                });
            } else {
                var duplicatedItem = (paletteTask.workSource || paletteTask.originalItem).duplicate();
                duplicatedItem.move(workLayer, ElementPlacement.PLACEATEND);

                /* クリップグループの複製はここでラスタライズする（元のオブジェクトは触らない）
                   Rasterize the clipped duplicate here so the original stays untouched */
                if (paletteTask.rasterizeBounds) {
                    duplicatedItem = doc.rasterize(duplicatedItem, paletteTask.rasterizeBounds, createRasterizeOptions());
                }
                workTasks.push({ type: "raster", originalItem: paletteTask.originalItem, workItem: duplicatedItem });
            }
        }
        return workTasks;
    }

    /**
     * ラスター／配置画像をトレースして拡張する
     * @param {PageItem} itemToTrace - トレース対象のオブジェクト
     * @param {string|null} tracingPresetName - 適用するプリセット名
     * @returns {GroupItem|null} 拡張結果。失敗時は null
     */
    function traceAndExpand(itemToTrace, tracingPresetName) {
        try {
            var traceObject = itemToTrace.trace();
            if (tracingPresetName) {
                try {
                    traceObject.tracing.tracingOptions.loadFromPreset(tracingPresetName);
                } catch (e) {
                    logError(e, "trace preset");
                }
            }
            return traceObject.tracing.expandTracing();
        } catch (e) {
            logError(e, "trace expand");
            return null;
        }
    }

    /**
     * 処理対象からカラーを抽出する
     * ベクターは直接、ラスター／配置画像はトレース→拡張してから抽出する。
     * ベクターに読めない塗りが含まれていた場合は、そのパスだけをラスタライズして色を補う。
     * （全体をラスタライズすると既定プリセットの色数に丸められ、読めた色まで失うため）
     * @param {Document} doc - 対象ドキュメント
     * @param {object} workTask - { type, originalItem, workItem }
     * @param {string|null} tracingPresetName - 適用するプリセット名
     * @returns {Array<object>|null} { color, area } の配列。抽出できない場合は null
     */
    function extractTaskColors(doc, workTask, tracingPresetName) {
        if (workTask.type !== "vector") {
            var expanded = traceAndExpand(workTask.workItem, tracingPresetName);
            return expanded ? deduplicateColors(collectFillColors(expanded, [])) : null;
        }

        var unreadableStats = { entries: [] };
        var colorEntries = collectFillColors(workTask.workItem, [], unreadableStats);
        if (unreadableStats.entries.length === 0) return deduplicateColors(colorEntries);

        /* 読めない塗りのパスだけを複製してトレースし、読めた色に足す
           Trace only the paths whose fill could not be read, and add their colors to the ones that were read */
        var fallbackEntries = extractColorsByRasterizing(doc, workTask.workItem.layer, unreadableStats.entries, tracingPresetName);
        if (fallbackEntries && fallbackEntries.length > 0) {
            colorEntries = colorEntries.concat(fallbackEntries);
        } else {
            /* トレースできなかったときは、DOM が返した色（グレー0% など）をそのまま使う / Fall back to the colors the DOM reported */
            for (var i = 0; i < unreadableStats.entries.length; i++) {
                if (unreadableStats.entries[i].color) colorEntries.push(unreadableStats.entries[i]);
            }
        }
        return deduplicateColors(colorEntries);
    }

    /**
     * 読めない塗りのパスを複製してまとめ、ラスタライズ→トレースしてカラーを抽出する
     * フリーグラデーションなど、DOM から塗りを読めないオブジェクトの受け皿。
     * @param {Document} doc - 対象ドキュメント
     * @param {Layer} workLayer - 作業用レイヤー
     * @param {Array<object>} unreadableEntries - collectFillColors() が控えた { item, color, area } の配列
     * @param {string|null} tracingPresetName - 適用するプリセット名
     * @returns {Array<object>|null} { color, area } の配列。失敗した場合は null
     */
    function extractColorsByRasterizing(doc, workLayer, unreadableEntries, tracingPresetName) {
        var rasterizedItem;
        try {
            var unreadableGroup = workLayer.groupItems.add();
            for (var i = 0; i < unreadableEntries.length; i++) {
                unreadableEntries[i].item.duplicate(unreadableGroup, ElementPlacement.PLACEATEND);
            }
            rasterizedItem = doc.rasterize(unreadableGroup, unreadableGroup.geometricBounds, createRasterizeOptions());
        } catch (e) {
            logError(e, "vector fallback rasterize");
            return null;
        }

        /* ベクター選択ではプリセット選択ダイアログを出さないため、既定プリセットで補う
           The preset dialog is skipped for a vector selection, so fall back to the default preset */
        var presetName = tracingPresetName || getDefaultTracingPresetName();
        var expanded = traceAndExpand(rasterizedItem, presetName);
        return expanded ? deduplicateColors(collectFillColors(expanded, [])) : null;
    }

    /**
     * パレットのグループ名を決める
     * @param {PageItem|object} originalItem - 配置の基準となるオブジェクト
     * @param {number} taskIndex - 処理対象の連番（0起点）
     * @returns {string} グループ名
     */
    function buildPaletteGroupName(originalItem, taskIndex) {
        if (originalItem.typename === "PlacedItem" && originalItem.file) return originalItem.file.name;
        return getLabel("fallbackName.itemPrefix") + (taskIndex + 1);
    }

    /**
     * パレット描画用の空グループを作る
     * @param {PageItem|object} originalItem - 配置の基準となるオブジェクト
     * @param {string} groupName - グループ名
     * @returns {GroupItem|null} 作成したグループ。失敗時は null
     */
    function createPaletteContainer(originalItem, groupName) {
        try {
            var paletteContainer = originalItem.layer.groupItems.add();
            paletteContainer.name = groupName;
            return paletteContainer;
        } catch (e) {
            logError(e, "palette group create");
            return null;
        }
    }

    /**
     * そのレイヤーにパレットを描き込めるかを判定する
     * @param {Layer} targetLayer - 対象のレイヤー
     * @returns {boolean} 描き込める場合は true
     */
    function canHoldPalette(targetLayer) {
        return !!targetLayer && targetLayer.visible && !targetLayer.locked;
    }

    /**
     * パレットを描き込めるレイヤーの処理対象だけを残す
     * @param {Array<object>} paletteTasks - 処理対象の配列
     * @returns {Array<object>} 描き込める処理対象の配列
     */
    function filterDrawableTasks(paletteTasks) {
        var drawableTasks = [];
        for (var i = 0; i < paletteTasks.length; i++) {
            if (canHoldPalette(paletteTasks[i].originalItem.layer)) drawableTasks.push(paletteTasks[i]);
        }
        return drawableTasks;
    }

    /**
     * グループを安全に削除する
     * @param {GroupItem} targetGroup - 削除するグループ
     * @returns {void}
     */
    function removeGroup(targetGroup) {
        if (!targetGroup) return;
        try {
            /* 既に削除済みのグループを指していることがある / The group may already be gone */
            targetGroup.remove();
        } catch (e) {
            logError(e, "group remove");
        }
    }

    /**
     * 1件分のスウォッチ登録とパレット描画を行う
     * @param {Document} doc - 対象ドキュメント
     * @param {object} workTask - { type, originalItem, workItem }
     * @param {number} taskIndex - 処理対象の連番（0起点）
     * @param {object} rowPlan - buildPaletteRowPlan() の戻り値
     * @param {object} outputOptions - 出力オプション
     * @returns {void}
     */
    function outputPaletteForTask(doc, workTask, taskIndex, rowPlan, outputOptions) {
        var paletteContainer = createPaletteContainer(workTask.originalItem, PALETTE_GROUP_NAME);
        if (!paletteContainer) return;

        try {
            /* スウォッチ登録が失敗しても描画は続ける / A failed swatch registration must not drop the palette */
            createSwatchGroupsFor5Only(doc, buildPaletteGroupName(workTask.originalItem, taskIndex),
                rowPlan.rowsByCount[5], outputOptions);
        } catch (e) {
            logError(e, "swatch group registration");
        }

        try {
            drawSwatchSquares(doc, workTask.originalItem, rowPlan, outputOptions, paletteContainer);
        } catch (e) {
            logError(e, "palette draw");
        }
    }

    /**
     * 対象オブジェクトとプレビューが収まるようにビューを合わせる
     * @param {Document} doc - 対象ドキュメント
     * @param {Array<PageItem>} targetItems - 対象のオブジェクト配列
     * @returns {void}
     */
    function fitViewToItems(doc, targetItems) {
        if (!targetItems.length) return;

        var unionBounds = getClipAwareUnionBounds(targetItems, false);
        if (!unionBounds) return;
        var left = unionBounds[0];
        var top = unionBounds[1];
        var right = unionBounds[2];
        var bottom = unionBounds[3];

        var activeView = doc.activeView;
        activeView.centerPoint = [(left + right) / 2, (top + bottom) / 2];

        var viewBounds = activeView.bounds;
        var itemWidth = right - left;
        var itemHeight = top - bottom;
        if (itemWidth > 0 && itemHeight > 0) {
            var scale = Math.min(
                (viewBounds[2] - viewBounds[0]) / itemWidth,
                (viewBounds[1] - viewBounds[3]) / itemHeight
            ) / FIT_VIEW_MARGIN;
            activeView.zoom = activeView.zoom * scale;
        }
        app.redraw();
    }

    /**
     * 今の表示位置と倍率を控える
     * @param {Document} doc - 対象ドキュメント
     * @returns {object|null} { centerPoint, zoom }（読めなければ null）
     */
    function captureViewState(doc) {
        try {
            var activeView = doc.activeView;
            return { centerPoint: activeView.centerPoint, zoom: activeView.zoom };
        } catch (e) {
            logError(e, "capture view");
            return null;
        }
    }

    /**
     * 控えた表示位置と倍率に戻す
     * @param {Document} doc - 対象ドキュメント
     * @param {object|null} viewState - captureViewState() の戻り値
     * @returns {void}
     */
    function restoreViewState(doc, viewState) {
        if (!viewState) return;
        try {
            var activeView = doc.activeView;
            activeView.zoom = viewState.zoom;
            activeView.centerPoint = viewState.centerPoint;
            app.redraw();
        } catch (e) {
            logError(e, "restore view");
        }
    }

    /**
     * プレビューを表示しながら出力オプションを尋ねる
     * @param {Document} doc - 対象ドキュメント
     * @param {Layer} workLayer - 作業用レイヤー
     * @param {object} workTask - { type, originalItem, workItem }
     * @param {object} rowPlan - buildPaletteRowPlan() の戻り値
     * @param {object} progress - 進捗ウィンドウ
     * @returns {object} { result: "ok"|"retry"|"cancel", options, previewGroup }
     */
    function askOutputOptions(doc, workLayer, workTask, rowPlan, progress) {
        var previewGroup = null;
        var isFirstPreview = true;

        /* ［画面にフィット］で変えた表示を、キャンセル・選び直すのときに戻せるよう控える
           Remember the view so Cancel and Reselect can undo the Fit View change */
        var savedViewState = captureViewState(doc);

        /* トレースした複製が元のオブジェクトに重なって見えないよう、ダイアログの間は作業用レイヤーを隠す
           Hide the work layer so the traced duplicate does not cover the original while the dialog is open */
        workLayer.visible = false;
        progress.window.hide();

        var outputOptions;
        try {
            outputOptions = showOutputOptionsDialog(function (currentOptions) {
                /* 取り残しを防ぐため、プレビューグループは毎回作り直す / Recreate the preview group each time so nothing lingers */
                removeGroup(previewGroup);
                previewGroup = createPaletteContainer(workTask.originalItem, PREVIEW_GROUP_NAME);
                if (previewGroup) {
                    try {
                        drawSwatchSquares(doc, workTask.originalItem, rowPlan, currentOptions, previewGroup);
                    } catch (e) {
                        logError(e, "preview draw");
                    }
                }
                app.redraw();

                /* 最初の1回だけ、モーダルが開く前に描き切らせる / Let only the first preview finish rendering before the modal opens */
                if (isFirstPreview) {
                    $.sleep(80);
                    isFirstPreview = false;
                }
            }, function () {
                var fitTargets = [workTask.originalItem];
                if (previewGroup) fitTargets.push(previewGroup);
                fitViewToItems(doc, fitTargets);
            });
        } finally {
            workLayer.visible = true;
            progress.window.show();
        }

        if (outputOptions === RETRY_OPTIONS_RESULT || !outputOptions) {
            removeGroup(previewGroup);
            restoreViewState(doc, savedViewState);
            return {
                result: (outputOptions === RETRY_OPTIONS_RESULT) ? "retry" : "cancel",
                options: null,
                previewGroup: null
            };
        }

        /* 最終出力を描き終えるまでプレビューは残す / Keep the preview until the final output is drawn */
        return { result: "ok", options: outputOptions, previewGroup: previewGroup };
    }

    /**
     * 処理対象を順に処理する
     * 最初にカラーを取得できた時点で出力オプションを尋ね、以降はその設定を使う。
     * @param {Document} doc - 対象ドキュメント
     * @param {Layer} workLayer - 作業用レイヤー
     * @param {Array<object>} workTasks - duplicateTasksToWorkLayer() の戻り値
     * @param {object} progress - 進捗ウィンドウ
     * @param {string|null} tracingPresetName - 適用するプリセット名
     * @returns {string} "done" または "retry"
     */
    function processPaletteTasks(doc, workLayer, workTasks, progress, tracingPresetName) {
        var outputOptions = null;
        /* トレースに失敗した・色が0件だった対象の数（最後にまとめて知らせる） / Tasks that yielded no colors, reported at the end */
        var failedTaskCount = 0;

        for (var i = 0; i < workTasks.length; i++) {
            try {
                var workTask = workTasks[i];

                progress.set(i * 2 + 1, getLabel("progress.tracing"));
                var colorEntries = extractTaskColors(doc, workTask, tracingPresetName);

                progress.set(i * 2 + 2, getLabel("progress.palette"));
                if (!colorEntries || colorEntries.length === 0) {
                    failedTaskCount++;
                    continue;
                }

                /* 行の選出は出力オプションに依存しないので、1件につき1回だけ求めて描画と登録で使い回す
                   The row selection does not depend on the options: compute it once and reuse it */
                var rowPlan = buildPaletteRowPlan(workTask.originalItem.width, colorEntries);

                if (outputOptions !== null) {
                    outputPaletteForTask(doc, workTask, i, rowPlan, outputOptions);
                    continue;
                }

                var optionsChoice = askOutputOptions(doc, workLayer, workTask, rowPlan, progress);
                if (optionsChoice.result !== "ok") {
                    return (optionsChoice.result === "retry") ? "retry" : "done";
                }

                outputOptions = optionsChoice.options;
                outputPaletteForTask(doc, workTask, i, rowPlan, outputOptions);
                removeGroup(optionsChoice.previewGroup);
            } catch (e) {
                failedTaskCount++;
                logError(e, "per-item processing");
            }
        }
        if (failedTaskCount > 0) alert(getLabel("alert.noColorsExtracted", { count: failedTaskCount }));
        return "done";
    }

    /**
     * ラスター／配置画像の処理対象が含まれるかを判定する
     * @param {Array<object>} paletteTasks - 処理対象の配列
     * @returns {boolean} 含まれる場合は true
     */
    function hasRasterTask(paletteTasks) {
        for (var i = 0; i < paletteTasks.length; i++) {
            if (paletteTasks[i].type === "raster") return true;
        }
        return false;
    }

    /**
     * プリセット選択からパレット出力までを1回分実行する
     * @param {Document} doc - 対象ドキュメント
     * @param {object} extractionPlan - buildExtractionPlan() の戻り値
     * @returns {string} "done" または "retry"
     */
    function runPaletteSession(doc, extractionPlan) {
        var tracingPresetName = null;

        /* プリセット選択はラスター／配置画像があるときだけ尋ねる / Ask for a preset only when a raster task exists */
        if (hasRasterTask(extractionPlan.tasks)) {
            var tracingPresets = app.tracingPresetsList;
            if (tracingPresets && tracingPresets.length) {
                tracingPresetName = showPresetDialog(tracingPresets);
                if (tracingPresetName === null) return "done";
            }
        }

        var progress = createProgressWindow(extractionPlan.tasks.length * 2);
        progress.set(0, getLabel("progress.preparing"));

        /* 作業用レイヤーを足すとアクティブレイヤーが替わるので、元に戻せるよう控える
           Adding the work layer changes the active layer; remember it to restore afterwards */
        var savedActiveLayer = null;
        try {
            savedActiveLayer = doc.activeLayer;
        } catch (e) {
            logError(e, "active layer");
        }

        var workLayer = doc.layers.add();
        workLayer.name = WORK_LAYER_NAME;

        var sessionResult = "done";
        try {
            var workTasks = duplicateTasksToWorkLayer(doc, workLayer, extractionPlan);
            sessionResult = processPaletteTasks(doc, workLayer, workTasks, progress, tracingPresetName);
            progress.set(extractionPlan.tasks.length * 2, getLabel("progress.done"));
        } finally {
            try {
                workLayer.remove();
            } catch (e) {
                logError(e, "work layer remove");
            }
            if (savedActiveLayer) {
                try {
                    doc.activeLayer = savedActiveLayer;
                } catch (e) {
                    logError(e, "active layer restore");
                }
            }
            progress.close();
        }

        app.redraw();
        return sessionResult;
    }

    /**
     * メイン処理
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }

        var doc = app.activeDocument;
        var selectedItems = doc.selection;
        /* 文字ツールで文字を選んでいるときは TextRange が返るので、それを含むテキストフレームを対象にする
           With characters selected by the Type tool the selection is a TextRange: use its text frame instead */
        var selectionTypeName = "";
        try {
            selectionTypeName = (selectedItems && selectedItems.typename) || "";
        } catch (e) {
            logError(e, "selection type");
        }
        if (selectionTypeName === "TextRange" || selectionTypeName === "InsertionPoint") {
            var selectedTextFrame = resolveTextRangeFrame(selectedItems);
            selectedItems = selectedTextFrame ? [selectedTextFrame] : [];
        }
        var extractionPlan = buildExtractionPlan(buildSourceEntries(selectedItems || []));

        /* オブジェクト未選択のときはスウォッチパネルの選択を使う / With no objects selected, fall back to the swatch selection */
        if (extractionPlan.tasks.length === 0) {
            var swatchColorEntries = getSelectedSwatchColors(doc);
            if (swatchColorEntries.length === 0) {
                alert(getLabel("alert.noSwatchSelected"));
                return;
            }
            drawPaletteFromSwatches(doc, swatchColorEntries);
            return;
        }

        /* 描き込めないレイヤーの対象は、複製やトレースを始める前に落とす
           Drop the tasks we cannot draw for before any duplicating or tracing starts */
        var drawableTasks = filterDrawableTasks(extractionPlan.tasks);
        if (drawableTasks.length < extractionPlan.tasks.length) alert(getLabel("alert.lockedLayer"));
        if (drawableTasks.length === 0) return;
        extractionPlan.tasks = drawableTasks;

        while (runPaletteSession(doc, extractionPlan) === "retry") {
            /* 「選び直す」が選ばれている間は繰り返す / Repeat while the user keeps choosing Reselect */
        }
    }

    main();

})();
