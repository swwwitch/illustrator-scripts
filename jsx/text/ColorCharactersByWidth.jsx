#target illustrator
#targetengine "ColorNumberByWidthEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.ColorCharactersByWidth
Meta-Default-language=ja
Name=全角・半角の英数字と等幅字形を色で塗り分け
Name[en]=Color full-width and half-width alphanumerics and fixed-width glyphs differently
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.4.3
Release-Date=2026-10-16
Tags=text,テキスト
X-com.swwwitch-Script-Name=ColorCharactersByWidth
X-com.swwwitch-Updated=2027-01-02
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ColorCharactersByWidth.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ColorCharactersByWidth.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/ColorCharactersByWidth.jsx
Description-BEGIN
[ja]
選択したテキストのうち、全角の英数字と「！？」を赤、半角の英数字と「!?」を青、等幅字形の文字を緑に塗ります。ほかの文字はベースの色（黒）にします。
半角・全角のスペースは塗れないので、専用のレイヤーに色付きの長方形を描きます。
色はダイアログボックスの色見本をクリックして、カラーピッカーで変えられます。
[en]
Colors full-width alphanumerics and "！？" red, half-width alphanumerics and "!?" blue, and characters set to fixed-width glyphs green in the selected text. All other characters get the base color (black).
Half-width and full-width spaces cannot be colored, so colored rectangles are drawn on a dedicated layer.
Click a swatch in the dialog to change the color with the color picker.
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
    "Version": "1.4.3",
    "Name": "全角・半角の英数字と等幅字形を色で塗り分け",
    "X-com.swwwitch-Script-Name": "ColorCharactersByWidth",
    "X-com.swwwitch-Updated": "2027-01-02",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ColorCharactersByWidth.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ColorCharactersByWidth.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/ColorCharactersByWidth.jsx"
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
    /* ベースの色（ほかの文字）の初期値 / initial base color for all other characters */
    var BASE_RGB  = [0, 0, 0];
    var BASE_CMYK = [0, 0, 0, 100];

    /* 全角の色の初期値 / initial color for full-width characters */
    var FULL_WIDTH_RGB  = [255, 0, 0];
    var FULL_WIDTH_CMYK = [0, 100, 100, 0];

    /* 半角の色の初期値 / initial color for half-width characters */
    var HALF_WIDTH_RGB  = [0, 153, 255];   /* #0099ff */
    var HALF_WIDTH_CMYK = [100, 40, 0, 0];

    /* 等幅字形の色の初期値 / initial color for fixed-width glyphs */
    var GLYPH_WIDTH_RGB  = [0, 170, 0];
    var GLYPH_WIDTH_CMYK = [80, 0, 100, 0];

    /* 半角スペースの長方形の色の初期値 / initial color for half-width space rectangles */
    var HALF_SPACE_RGB  = [0, 0, 0];
    var HALF_SPACE_CMYK = [0, 0, 0, 100];

    /* 全角スペースの長方形の色の初期値 / initial color for full-width space rectangles */
    var FULL_SPACE_RGB  = [0, 0, 0];
    var FULL_SPACE_CMYK = [0, 0, 0, 100];

    /* スペースの長方形を描くレイヤーの名前。実行のたびに中身を描き直す / layer for space rectangles, redrawn on every run */
    var SPACE_LAYER_NAME = "ColorNumberByWidth Spaces";
    /* スペースの長方形の不透明度（%） / opacity of space rectangles (%) */
    var SPACE_RECT_OPACITY = 50;
    /* ［スペースを描画する］の初期値。オフならスペースのレイヤーには触れない / initial state of "Draw spaces"; when off, the space layer is left untouched */
    var DRAW_SPACES = true;
    /* ［スペースの長方形をグループ化］の初期値 / initial state of "Group space rectangles" */
    var GROUP_SPACE_RECTS = true;

    /* 各設定のチェックボックスの初期値。オフにした種類は塗らない・描かない / initial state of each setting's checkbox; unchecked kinds are left alone */
    var ENABLED_DEFAULTS = {
        base: true,
        fullWidth: true,
        halfWidth: true,
        glyphWidth: true,
        halfSpace: true,
        fullSpace: true
    };

    /* 全角：０-９ Ａ-Ｚ ａ-ｚ ！？、半角：0-9 A-Z a-z !? / full-width and half-width alphanumerics, ! and ? */
    var FULL_WIDTH_PATTERN = /[０-９Ａ-Ｚａ-ｚ！？]/;
    var HALF_WIDTH_PATTERN = /[0-9A-Za-z!?]/;

    // =========================================
    // レイアウト / Layout
    // =========================================
    var COLOR_SWATCH_SIZE = [60, 20]; /* 色見本の大きさ / swatch size */

    /**
     * 複数のラベル（statictext）の幅を最長のものへ揃え、指定方向に揃えます。
     * 実際の描画幅（preferredSize.width）を測るため、文言長やロケールに依存しません。
     * @param {StaticText[]} labelControls - 幅を揃える statictext の配列。
     * @param {string} [justify] - 揃え方向 "left" | "center" | "right"（省略時は "right"）。
     * @returns {number} 揃えた後の共通ラベル幅（px）。
     */
    function alignLabelWidths(labelControls, justify) {
        if (!labelControls || !labelControls.length) return 0;
        justify = justify || 'right';

        /* 1パス目：各ラベルの自然幅を測り、最大値を求める / Pass 1: find the widest natural width */
        var maxLabelWidth = 0;
        for (var i = 0; i < labelControls.length; i++) {
            /* preferredSize を返さない環境では実サイズで代用する / fall back to the laid-out size */
            var naturalWidth = labelControls[i].preferredSize.width || labelControls[i].size.width;
            if (naturalWidth > maxLabelWidth) maxLabelWidth = naturalWidth;
        }

        /* 2パス目：全ラベルを最大幅に固定し、揃え方向を適用 / Pass 2: apply common width and justification */
        for (var j = 0; j < labelControls.length; j++) {
            labelControls[j].preferredSize.width = maxLabelWidth;
            labelControls[j].justify = justify;
        }

        return maxLabelWidth;
    }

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
    var LABELS = {
        dialog: {
            title: { ja: "全角・半角の英数字を塗り分け", en: "Color Alphanumerics by Width" }
        },
        panel: {
            characterType: { ja: "文字種", en: "Character Types" },
            space: { ja: "スペース", en: "Spaces" }
        },
        fieldLabel: {
            base: { ja: "ベース", en: "Base" },
            fullWidth: { ja: "全角", en: "Full-width" },
            halfWidth: { ja: "半角", en: "Half-width" },
            glyphWidth: { ja: "等幅字形", en: "Fixed-width glyphs" },
            halfSpace: { ja: "半角スペース", en: "Half-width space" },
            fullSpace: { ja: "全角スペース", en: "Full-width space" }
        },
        checkbox: {
            drawSpaces: { ja: "スペースを描画する", en: "Draw spaces" },
            groupSpaceRects: { ja: "スペースの長方形をグループ化", en: "Group space rectangles" }
        },
        tooltip: {
            base: {
                ja: "全角・半角・等幅字形のどれにも当たらない文字の色。クリックするとカラーピッカーが開きます。",
                en: "Color for characters that are not full-width, half-width or fixed-width glyphs. Click to open the color picker."
            },
            fullWidth: {
                ja: "全角の英数字と「！？」の色。クリックするとカラーピッカーが開きます。",
                en: "Color for full-width alphanumerics and \"！？\". Click to open the color picker."
            },
            halfWidth: {
                ja: "半角の英数字と「!?」の色。クリックするとカラーピッカーが開きます。",
                en: "Color for half-width alphanumerics and \"!?\". Click to open the color picker."
            },
            glyphWidth: {
                ja: "等幅全角・半角・1/3・1/4字形にした文字の色（全角・半角より優先）。クリックするとカラーピッカーが開きます。",
                en: "Color for characters set to full-, half-, third- or quarter-width glyphs (takes priority over full- and half-width). Click to open the color picker."
            },
            halfSpace: {
                ja: "半角スペースに重ねる長方形の色（専用レイヤーに描きます）。クリックするとカラーピッカーが開きます。",
                en: "Color for the rectangles over half-width spaces (drawn on a dedicated layer). Click to open the color picker."
            },
            fullSpace: {
                ja: "全角スペースに重ねる長方形の色（専用レイヤーに描きます）。クリックするとカラーピッカーが開きます。",
                en: "Color for the rectangles over full-width spaces (drawn on a dedicated layer). Click to open the color picker."
            },
            drawSpaces: {
                ja: "半角・全角のスペースに長方形を描きます。オフにすると、スペースのレイヤーには手を付けません。",
                en: "Draws rectangles over half-width and full-width spaces. When off, the space layer is left as is."
            },
            groupSpaceRects: {
                ja: "スペースに重ねた長方形を1つのグループにまとめます。",
                en: "Puts the rectangles over spaces into one group."
            }
        },
        button: {
            ok: { ja: "OK", en: "OK" },
            cancel: { ja: "キャンセル", en: "Cancel" }
        }
    };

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

    // =========================================
    // 色 / Colors
    // =========================================

    /**
     * ドキュメントのカラーモードに合わせて色を作る
     * @param {Document} doc - 対象ドキュメント
     * @param {number[]} rgbValues - R, G, B
     * @param {number[]} cmykValues - C, M, Y, K
     * @returns {Color} RGBColor または CMYKColor
     */
    function createDocumentColor(doc, rgbValues, cmykValues) {
        if (doc.documentColorSpace === DocumentColorSpace.CMYK) {
            var cmykColor = new CMYKColor();
            cmykColor.cyan = cmykValues[0];
            cmykColor.magenta = cmykValues[1];
            cmykColor.yellow = cmykValues[2];
            cmykColor.black = cmykValues[3];
            return cmykColor;
        }
        var rgbColor = new RGBColor();
        rgbColor.red = rgbValues[0];
        rgbColor.green = rgbValues[1];
        rgbColor.blue = rgbValues[2];
        return rgbColor;
    }

    /**
     * 色を色見本に描くための RGB（0〜1）にする（CMYK・グレーは簡易換算）
     * @param {Color} swatchColor - 色
     * @returns {number[]} [r, g, b]（0〜1）
     */
    function colorToScreenRgb(swatchColor) {
        if (swatchColor.typename === "RGBColor") return [swatchColor.red / 255, swatchColor.green / 255, swatchColor.blue / 255];
        if (swatchColor.typename === "GrayColor") return [1 - swatchColor.gray / 100, 1 - swatchColor.gray / 100, 1 - swatchColor.gray / 100];
        if (swatchColor.typename === "CMYKColor") {
            var blackRatio = 1 - swatchColor.black / 100;
            return [
                (1 - swatchColor.cyan / 100) * blackRatio,
                (1 - swatchColor.magenta / 100) * blackRatio,
                (1 - swatchColor.yellow / 100) * blackRatio
            ];
        }
        /* スポットカラーなどは灰色で示す / show other color types in gray */
        return [0.5, 0.5, 0.5];
    }

    // =========================================
    // 対象の収集 / Target collection
    // =========================================

    /**
     * 選択からテキストフレームを集める（グループの中も含む）
     * @param {Array} items - 選択されたオブジェクト
     * @param {TextFrame[]} textFrames - 集めたテキストフレームの格納先
     * @returns {void}
     */
    function collectTextFrames(items, textFrames) {
        for (var i = 0; i < items.length; i++) {
            var item = items[i];
            if (item.typename === "TextFrame") {
                textFrames.push(item);
            } else if (item.typename === "GroupItem") {
                collectTextFrames(item.pageItems, textFrames);
            }
        }
    }

    /**
     * 選択から、スペースを測るテキストフレームと文字の範囲を集める。
     * スレッドでつないだテキストは対象にしない
     * @param {Object} currentSelection - doc.selection
     * @returns {{textFrame: TextFrame, startIndex: number, endIndex: number, isVertical: boolean}[]} フレームと、その中の文字の範囲（終わりは含まない）、縦組みか
     */
    function collectSpaceTargets(currentSelection) {
        var spaceTargets = [];
        if (currentSelection.typename === "TextRange") {
            var rangeStory = currentSelection.story;
            if (rangeStory.textFrames.length !== 1) return spaceTargets;
            /* characterOffset は1始まり / characterOffset is 1-based */
            var startIndex = currentSelection.characterOffset - 1;
            spaceTargets.push({ textFrame: rangeStory.textFrames[0], startIndex: startIndex, endIndex: startIndex + currentSelection.length });
        } else {
            var textFrames = [];
            collectTextFrames(currentSelection, textFrames);
            for (var i = 0; i < textFrames.length; i++) {
                if (textFrames[i].story.textFrames.length !== 1) continue;
                spaceTargets.push({ textFrame: textFrames[i], startIndex: 0, endIndex: textFrames[i].contents.length });
            }
        }
        for (var j = 0; j < spaceTargets.length; j++) {
            spaceTargets[j].isVertical = (spaceTargets[j].textFrame.orientation === TextOrientation.VERTICAL);
        }
        return spaceTargets;
    }

    /**
     * 選択から塗り分けるテキスト範囲を集める
     * @param {Object} currentSelection - doc.selection
     * @returns {TextRange[]} テキスト範囲
     */
    function collectTargetRanges(currentSelection) {
        /* テキスト編集モードでは selection が TextRange 単体になる / In text-edit mode the selection is a single TextRange */
        if (currentSelection.typename === "TextRange") return [currentSelection];
        var textFrames = [];
        collectTextFrames(currentSelection, textFrames);
        var targetRanges = [];
        for (var i = 0; i < textFrames.length; i++) {
            targetRanges.push(textFrames[i].textRange);
        }
        return targetRanges;
    }

    // =========================================
    // 着色 / Coloring
    // =========================================

    /**
     * 等幅字形（等幅全角・半角・1/3・1/4字形）の AlternateGlyphsForm を集める
     * @returns {Array} AlternateGlyphsForm の値
     */
    function getFixedWidthGlyphForms() {
        return [
            AlternateGlyphsForm.FULLWIDTH,
            AlternateGlyphsForm.HALFWIDTH,
            AlternateGlyphsForm.THIRDWIDTH,
            AlternateGlyphsForm.QUARTERWIDTH
        ];
    }

    /**
     * 文字が等幅字形になっているかを返す
     * @param {TextRange} targetCharacter - 1文字の範囲
     * @param {Array} glyphForms - getFixedWidthGlyphForms() の戻り値
     * @returns {boolean} 等幅字形なら true
     */
    function isFixedWidthGlyph(targetCharacter, glyphForms) {
        var glyphForm;
        /* 字形を読めない文字は等幅字形ではないとみなす / treat characters whose glyph form cannot be read as not fixed-width */
        try {
            glyphForm = targetCharacter.characterAttributes.alternateGlyphs;
        } catch (e) {
            return false;
        }
        for (var i = 0; i < glyphForms.length; i++) {
            if (glyphForm === glyphForms[i]) return true;
        }
        return false;
    }

    /**
     * テキスト範囲を塗り分ける（全体をベースの色にし、等幅字形の文字を緑、英数字と「!?」を全角は赤・半角は青）。
     * 色が null の種類は塗らない。等幅字形が null なら、その文字も全角・半角で判定する
     * @param {TextRange} targetRange - 対象のテキスト範囲
     * @param {{baseColor: Color|null, fullWidthColor: Color|null, halfWidthColor: Color|null, glyphWidthColor: Color|null}} chosenColors - 塗る色（オフにした種類は null）
     * @param {Array} glyphForms - getFixedWidthGlyphForms() の戻り値
     * @returns {void}
     */
    function colorCharactersInRange(targetRange, chosenColors, glyphForms) {
        var rangeCharacters = targetRange.characters;
        var characterCount = rangeCharacters.length;
        var rangeContents = targetRange.contents;
        /* contents と文字の番号がずれるときは1文字ずつ読む / read each character when the indices do not line up */
        var useContents = (rangeContents.length === characterCount);

        /* 先に全体をベースの色にし、当たる文字だけ塗り直す / paint the whole range with the base color first, then recolor matches */
        if (chosenColors.baseColor) targetRange.characterAttributes.fillColor = chosenColors.baseColor;
        if (!chosenColors.fullWidthColor && !chosenColors.halfWidthColor && !chosenColors.glyphWidthColor) return;

        for (var i = 0; i < characterCount; i++) {
            var characterText = useContents ? rangeContents.charAt(i) : rangeCharacters[i].contents;
            var characterColor = null;
            /* 等幅字形は全角・半角より優先する / fixed-width glyphs take priority over full- and half-width */
            if (chosenColors.glyphWidthColor && isFixedWidthGlyph(rangeCharacters[i], glyphForms)) {
                characterColor = chosenColors.glyphWidthColor;
            } else if (FULL_WIDTH_PATTERN.test(characterText)) {
                characterColor = chosenColors.fullWidthColor;
            } else if (HALF_WIDTH_PATTERN.test(characterText)) {
                characterColor = chosenColors.halfWidthColor;
            }
            if (!characterColor) continue;
            rangeCharacters[i].characterAttributes.fillColor = characterColor;
        }
    }

    // =========================================
    // スペースの長方形 / Space rectangles
    // =========================================
    /* スペースは字形が無く、アウトライン化しても何も残らない。測る用の複製のスペースに下線を付けてアウトライン化し、
       下線のパスから位置を取る。下線の色は文字の色と合わないので、半角・全角は読み順でスペースと対応させて見分ける。
       続いたスペースの下線は1本につながるので、偶数番目と奇数番目で複製を分け、2つのアウトラインの差を下線とみなす
       Spaces have no glyphs, so outlining leaves nothing. Underline the spaces in a measuring duplicate and read their
       positions from the underline paths. Underline colors do not follow the text color, so half/full width is told by
       matching underlines to spaces in reading order. Adjacent underlines merge, so even and odd spaces are outlined in
       separate duplicates and the paths found in only one of the two outlines are the underlines.
       縦組みの下線は字の枠の右辺を中心に、縦にスペースの送り幅ぶん引かれる（実測）
       In vertical text the underline is centered on the right edge of the em box and runs down the advance (measured) */

    var HALF_WIDTH_SPACE = " ";
    var FULL_WIDTH_SPACE = "\u3000";
    var UNDERLINE_THICKNESS_PER_EM = 0.05; /* 下線の太さは文字サイズの 1/20（実測） / underline thickness is 1/20 em (measured) */
    var COORDINATE_KEY_OFFSET = 100000;    /* 並べ替えキーを正の数にするためのずらし / keeps sort keys positive */

    /**
     * フレームの文字の範囲からスペースを集める
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @param {number} startIndex - 範囲の始まり（0始まり）
     * @param {number} endIndex - 範囲の終わり（含まない）
     * @param {boolean} includeHalfWidth - 半角スペースを集めるか
     * @param {boolean} includeFullWidth - 全角スペースを集めるか
     * @param {boolean} isVertical - 縦組みか（字の枠の大きさに効く比率が変わる）
     * @returns {{index: number, isFullWidth: boolean, emSize: number}[]} スペースの位置・全角か・字の枠の大きさ（横組みは高さ、縦組みは幅）
     */
    function findSpaces(textFrame, startIndex, endIndex, includeHalfWidth, includeFullWidth, isVertical) {
        var frameText = textFrame.contents;
        var frameCharacters = textFrame.textRange.characters;
        var lastIndex = Math.min(endIndex, frameText.length);
        var spaces = [];
        for (var i = startIndex; i < lastIndex; i++) {
            var characterText = frameText.charAt(i);
            if (!(includeHalfWidth && characterText === HALF_WIDTH_SPACE) && !(includeFullWidth && characterText === FULL_WIDTH_SPACE)) continue;
            var spaceAttributes = frameCharacters[i].characterAttributes;
            spaces.push({
                index: i,
                isFullWidth: characterText === FULL_WIDTH_SPACE,
                emSize: spaceAttributes.size * (isVertical ? spaceAttributes.horizontalScale : spaceAttributes.verticalScale) / 100
            });
        }
        return spaces;
    }

    /**
     * グループの中まで、パスの geometricBounds を集める
     * @param {PageItem} outlineItem - アウトラインのグループまたはパス
     * @param {number[][]} boundsList - 集めた geometricBounds の格納先
     * @returns {void}
     */
    function collectLeafBounds(outlineItem, boundsList) {
        if (outlineItem.typename !== "GroupItem") {
            boundsList.push(outlineItem.geometricBounds);
            return;
        }
        for (var i = 0; i < outlineItem.pageItems.length; i++) {
            collectLeafBounds(outlineItem.pageItems[i], boundsList);
        }
    }

    /**
     * 複製のスペースのうち、偶数番目か奇数番目だけに下線を付けてアウトライン化し、パスの範囲を返す
     * @param {TextFrame} textFrame - 元のテキストフレーム（変更しない）
     * @param {{index: number}[]} spaces - findSpaces() の戻り値
     * @param {number} parity - 0 なら偶数番目、1 なら奇数番目
     * @param {Layer} workLayer - 複製を置くレイヤー
     * @returns {number[][]} アウトラインの各パスの geometricBounds
     */
    function outlineWithSpaceUnderlines(textFrame, spaces, parity, workLayer) {
        var measureFrame = textFrame.duplicate(workLayer, ElementPlacement.PLACEATEND);
        /* 元の下線は外し、対象のスペースだけに付ける / clear existing underlines, then underline only the target spaces */
        measureFrame.textRange.characterAttributes.underline = false;
        var measureCharacters = measureFrame.textRange.characters;
        for (var k = parity; k < spaces.length; k += 2) {
            measureCharacters[spaces[k].index].characterAttributes.underline = true;
        }
        var outlineGroup = measureFrame.createOutline();
        var boundsList = [];
        collectLeafBounds(outlineGroup, boundsList);
        outlineGroup.remove();
        return boundsList;
    }

    /**
     * 範囲を比べるための文字列キーを返す
     * @param {number[]} itemBounds - geometricBounds
     * @returns {string} キー
     */
    function boundsKey(itemBounds) {
        return [itemBounds[0].toFixed(3), itemBounds[1].toFixed(3), itemBounds[2].toFixed(3), itemBounds[3].toFixed(3)].join(",");
    }

    /**
     * 片方のアウトラインにだけあるパス（＝下線）の範囲を返す
     * @param {number[][]} boundsList - 調べる側の範囲
     * @param {number[][]} otherBoundsList - 比べる側の範囲
     * @returns {number[][]} boundsList にだけある範囲
     */
    function findBoundsOnlyIn(boundsList, otherBoundsList) {
        var otherKeys = {};
        for (var i = 0; i < otherBoundsList.length; i++) {
            otherKeys[boundsKey(otherBoundsList[i])] = true;
        }
        var uniqueBounds = [];
        for (var j = 0; j < boundsList.length; j++) {
            if (!otherKeys[boundsKey(boundsList[j])]) uniqueBounds.push(boundsList[j]);
        }
        return uniqueBounds;
    }

    /**
     * 数値を、並べ替え用の桁をそろえた文字列にする
     * @param {number} sortValue - 0 以上の数値
     * @returns {string} 12桁の文字列
     */
    function padSortKey(sortValue) {
        var keyText = String(Math.round(sortValue * 1000));
        while (keyText.length < 12) keyText = "0" + keyText;
        return keyText;
    }

    /**
     * 範囲を指定したキーの昇順に並べる（比較関数つき sort() は遅く並びも狂うので、文字列キーで並べる）
     * @param {number[][]} boundsList - geometricBounds の配列
     * @param {Function} getSortValue - 範囲から 0 以上の数値を返す関数
     * @returns {number[][]} 並べ替えた配列
     */
    function sortBoundsBy(boundsList, getSortValue) {
        var sortKeys = [];
        for (var i = 0; i < boundsList.length; i++) {
            sortKeys.push(padSortKey(getSortValue(boundsList[i])) + "|" + i);
        }
        sortKeys.sort();
        var sortedBounds = [];
        for (var j = 0; j < sortKeys.length; j++) {
            sortedBounds.push(boundsList[Number(sortKeys[j].split("|")[1])]);
        }
        return sortedBounds;
    }

    /**
     * 下線の範囲を読み順に並べる（横組みは上の行から・行の中は左から、縦組みは右の行から・行の中は上から）
     * @param {number[][]} underlineBounds - 下線の geometricBounds
     * @param {boolean} isVertical - 縦組みか
     * @returns {number[][]} 読み順に並べた配列
     */
    function sortInReadingOrder(underlineBounds, isVertical) {
        /* 行を並べる座標（横組みは上端、縦組みは右端）と、行の中を並べるキー / line coordinate (top or right edge) and in-line sort key */
        var lineEdgeIndex = isVertical ? 2 : 1;
        var getLineKey = function (itemBounds) { return COORDINATE_KEY_OFFSET - itemBounds[lineEdgeIndex]; };
        var getInLineKey = isVertical
            ? function (itemBounds) { return COORDINATE_KEY_OFFSET - itemBounds[1]; }
            : function (itemBounds) { return COORDINATE_KEY_OFFSET + itemBounds[0]; };
        var byLine = sortBoundsBy(underlineBounds, getLineKey);
        var orderedBounds = [];
        var lineBounds = [];
        var lineEdge = null;
        for (var i = 0; i <= byLine.length; i++) {
            /* 下線の位置が字の枠の半分以上離れたら次の行 / a new line starts when the underline moves by half an em or more */
            var isNewLine = (i === byLine.length) || (lineEdge !== null && Math.abs(byLine[i][lineEdgeIndex] - lineEdge) >= estimateEmSize(byLine[i], isVertical) / 2);
            if (isNewLine) {
                orderedBounds = orderedBounds.concat(sortBoundsBy(lineBounds, getInLineKey));
                lineBounds = [];
            }
            if (i === byLine.length) break;
            if (lineBounds.length === 0) lineEdge = byLine[i][lineEdgeIndex];
            lineBounds.push(byLine[i]);
        }
        return orderedBounds;
    }

    /**
     * 下線の太さから字の枠の大きさを見積もる（スペースと対応できなかったときに使う）
     * @param {number[]} underlineBounds - 下線の geometricBounds
     * @param {boolean} isVertical - 縦組みか（下線の太さが横幅になる）
     * @returns {number} 字の枠の大きさ（pt）
     */
    function estimateEmSize(underlineBounds, isVertical) {
        var thickness = isVertical ? (underlineBounds[2] - underlineBounds[0]) : (underlineBounds[1] - underlineBounds[3]);
        return thickness / UNDERLINE_THICKNESS_PER_EM;
    }

    /**
     * 下線の位置にスペースの長方形を描く。横組みは下線の上端を字面の下端とみなし、字の高さぶん上へ伸ばす。
     * 縦組みは下線の中心を字の枠の右辺とみなし、字の枠の幅ぶん左へ伸ばす
     * @param {Layer|GroupItem} spaceContainer - 描く先のレイヤーまたはグループ
     * @param {number[][]} underlineBounds - 読み順に並べた下線の範囲
     * @param {{isFullWidth: boolean, emSize: number}[]} underlinedSpaces - 下線を付けたスペース（文字順）
     * @param {{halfSpaceColor: Color|null, fullSpaceColor: Color|null}} chosenColors - 塗る色（オフにした種類は null）
     * @param {boolean} isVertical - 縦組みか
     * @returns {void}
     */
    function drawSpaceRectangles(spaceContainer, underlineBounds, underlinedSpaces, chosenColors, isVertical) {
        /* 数が合えば文字順と読み順で対応させる。合わなければ下線の幅と太さから見分ける
           When the counts match, pair them in order; otherwise tell the width from the underline itself */
        var isMatched = (underlineBounds.length === underlinedSpaces.length);
        for (var i = 0; i < underlineBounds.length; i++) {
            var itemBounds = underlineBounds[i];
            /* 送り幅は下線の長さ（横組みは幅、縦組みは高さ） / the advance is the underline length */
            var advance = isVertical ? (itemBounds[1] - itemBounds[3]) : (itemBounds[2] - itemBounds[0]);
            var emSize = isMatched ? underlinedSpaces[i].emSize : estimateEmSize(itemBounds, isVertical);
            var isFullWidth = isMatched ? underlinedSpaces[i].isFullWidth : (advance >= emSize * 0.75);
            var spaceColor = isFullWidth ? chosenColors.fullSpaceColor : chosenColors.halfSpaceColor;
            /* 見分けた種類がオフなら描かない / skip when the kind told from the underline is turned off */
            if (!spaceColor) continue;
            var spaceRect;
            if (isVertical) {
                var emBoxRight = (itemBounds[0] + itemBounds[2]) / 2;
                spaceRect = spaceContainer.pathItems.rectangle(itemBounds[1], emBoxRight - emSize, emSize, advance);
            } else {
                spaceRect = spaceContainer.pathItems.rectangle(itemBounds[1] + emSize, itemBounds[0], advance, emSize);
            }
            spaceRect.stroked = false;
            spaceRect.filled = true;
            spaceRect.fillColor = spaceColor;
            spaceRect.opacity = SPACE_RECT_OPACITY;
        }
    }

    /**
     * スペースの長方形を描くレイヤーを用意する。あれば中身を消し、無ければ作って最前面に置く
     * @param {Document} doc - 対象ドキュメント
     * @param {boolean} shouldCreate - 無いときに作るか
     * @returns {Layer|null} レイヤー。無くて作らないときは null
     */
    function prepareSpaceLayer(doc, shouldCreate) {
        var spaceLayer = null;
        /* getByName は見つからないと例外になる / getByName throws when the layer is missing */
        try {
            spaceLayer = doc.layers.getByName(SPACE_LAYER_NAME);
        } catch (e) {
            spaceLayer = null;
        }
        if (spaceLayer) {
            spaceLayer.locked = false;
            spaceLayer.visible = true;
            while (spaceLayer.pageItems.length > 0) spaceLayer.pageItems[0].remove();
        } else {
            if (!shouldCreate) return null;
            var previousActiveLayer = doc.activeLayer;
            spaceLayer = doc.layers.add();
            spaceLayer.name = SPACE_LAYER_NAME;
            doc.activeLayer = previousActiveLayer; /* layers.add() で作業中のレイヤーが変わるので戻す / restore the active layer */
        }
        spaceLayer.zOrder(ZOrderMethod.BRINGTOFRONT);
        return spaceLayer;
    }

    /**
     * 対象のスペースに長方形を描く。スペースが無いときは前回の長方形を消すだけ
     * @param {Document} doc - 対象ドキュメント
     * @param {{textFrame: TextFrame, startIndex: number, endIndex: number, isVertical: boolean}[]} spaceTargets - collectSpaceTargets() の戻り値
     * @param {{halfSpaceColor: Color|null, fullSpaceColor: Color|null}} chosenColors - 塗る色（オフにした種類は null で、長方形を描かない）
     * @param {boolean} shouldGroup - 描いた長方形を1つのグループにまとめるか
     * @returns {void}
     */
    function markSpaces(doc, spaceTargets, chosenColors, shouldGroup) {
        var spacesByTarget = [];
        var hasSpaces = false;
        var includeHalfWidth = !!chosenColors.halfSpaceColor;
        var includeFullWidth = !!chosenColors.fullSpaceColor;
        for (var i = 0; i < spaceTargets.length; i++) {
            var targetSpaces = findSpaces(spaceTargets[i].textFrame, spaceTargets[i].startIndex, spaceTargets[i].endIndex, includeHalfWidth, includeFullWidth, spaceTargets[i].isVertical);
            spacesByTarget.push(targetSpaces);
            if (targetSpaces.length > 0) hasSpaces = true;
        }
        var spaceLayer = prepareSpaceLayer(doc, hasSpaces);
        if (!spaceLayer) return;
        if (!hasSpaces) {
            spaceLayer.remove();
            return;
        }

        /* グループの中に直接描く。測る用の複製はレイヤーに置く / draw straight into the group; measuring duplicates stay on the layer */
        var spaceContainer = shouldGroup ? spaceLayer.groupItems.add() : spaceLayer;
        for (var j = 0; j < spaceTargets.length; j++) {
            var spaces = spacesByTarget[j];
            if (spaces.length === 0) continue;
            var evenBounds = outlineWithSpaceUnderlines(spaceTargets[j].textFrame, spaces, 0, spaceLayer);
            var oddBounds = outlineWithSpaceUnderlines(spaceTargets[j].textFrame, spaces, 1, spaceLayer);
            for (var parity = 0; parity < 2; parity++) {
                var underlinedSpaces = [];
                for (var k = parity; k < spaces.length; k += 2) underlinedSpaces.push(spaces[k]);
                var underlineBounds = (parity === 0) ? findBoundsOnlyIn(evenBounds, oddBounds) : findBoundsOnlyIn(oddBounds, evenBounds);
                drawSpaceRectangles(spaceContainer, sortInReadingOrder(underlineBounds, spaceTargets[j].isVertical), underlinedSpaces, chosenColors, spaceTargets[j].isVertical);
            }
        }
    }

    // =========================================
    // ダイアログ / Dialog
    // =========================================

    /**
     * オンオフのチェックボックス（項目名つき）と、クリックでカラーピッカーを開く色見本の1行を作る
     * @param {Panel} parentPanel - 追加先のパネル
     * @param {string} labelKey - LABELS.fieldLabel / LABELS.tooltip / ENABLED_DEFAULTS のキー
     * @param {Color} initialColor - 最初の色
     * @returns {{label: Checkbox, isEnabled: Function, getColor: Function, setActive: Function}} 項目名のチェックボックスと、オンオフを返す isEnabled、今の色（オフなら null）を返す getColor、行全体をディムする setActive を持つオブジェクト
     */
    function addColorSwatchRow(parentPanel, labelKey, initialColor) {
        var swatchColor = initialColor;
        var swatchRow = parentPanel.add("group");
        setupRow(swatchRow, "left", 8);

        /* show() 前に代入した value は読み戻せないので、オンオフは変数で持つ / value set before show() cannot be read back, so keep the state in a variable */
        var isEnabled = ENABLED_DEFAULTS[labelKey];
        var enabledCheckbox = swatchRow.add("checkbox", undefined, labelText("fieldLabel." + labelKey));
        enabledCheckbox.value = isEnabled;
        /* 行全体を使えるか（パネル側のスイッチでディムする） / whether the whole row is usable (dimmed by a panel-level switch) */
        var isRowActive = true;

        var colorSwatch = swatchRow.add("group");
        colorSwatch.preferredSize = COLOR_SWATCH_SIZE;
        colorSwatch.helpTip = getLabel("tooltip." + labelKey);
        colorSwatch.onDraw = function () {
            var swatchGraphics = colorSwatch.graphics;
            var swatchWidth = colorSwatch.size[0];
            var swatchHeight = colorSwatch.size[1];
            /* オフの行は色見本を薄く描く（自作描画は enabled で淡色にならない） / draw faintly when off; custom drawing does not dim itself */
            var swatchAlpha = (isEnabled && isRowActive) ? 1 : 0.25;
            swatchGraphics.newPath();
            swatchGraphics.rectPath(0, 0, swatchWidth, swatchHeight);
            swatchGraphics.fillPath(swatchGraphics.newBrush(swatchGraphics.BrushType.SOLID_COLOR, colorToScreenRgb(swatchColor).concat(swatchAlpha)));
            swatchGraphics.newPath();
            swatchGraphics.rectPath(0.5, 0.5, swatchWidth - 1, swatchHeight - 1);
            swatchGraphics.strokePath(swatchGraphics.newPen(swatchGraphics.PenType.SOLID_COLOR, [0.5, 0.5, 0.5, swatchAlpha], 1));
        };
        /* group には notify() が無いので、隠して再表示して描き直す。オフならディム / group has no notify(), so hide and show to redraw; dimmed when off */
        function redrawSwatch() {
            colorSwatch.enabled = isEnabled && isRowActive;
            colorSwatch.hide();
            colorSwatch.show();
        }
        /* クリックで標準のカラーピッカーを開く。キャンセルは渡した色が返る
           Clicking opens the standard color picker; Cancel returns the color passed in */
        colorSwatch.addEventListener("click", function () {
            if (!isEnabled || !isRowActive) return;
            swatchColor = app.showColorPicker(swatchColor);
            redrawSwatch();
        });
        enabledCheckbox.addEventListener("click", function () {
            isEnabled = enabledCheckbox.value;
            redrawSwatch();
        });
        colorSwatch.enabled = isEnabled;

        return {
            label: enabledCheckbox,
            isEnabled: function () { return isEnabled; },
            getColor: function () { return isEnabled ? swatchColor : null; },
            /* 親を無効にしても子はディムされないことがあるので、チェックボックスと色見本を直接無効にする
               disabling the parent may not dim the children, so disable the checkbox and swatch directly */
            setActive: function (isActive) {
                isRowActive = isActive;
                enabledCheckbox.enabled = isActive;
                redrawSwatch();
            }
        };
    }

    /**
     * 色を選ぶダイアログボックスを表示する
     * @param {Document} doc - 対象ドキュメント
     * @returns {{baseColor: Color|null, fullWidthColor: Color|null, halfWidthColor: Color|null, glyphWidthColor: Color|null, halfSpaceColor: Color|null, fullSpaceColor: Color|null, drawSpaces: boolean, groupSpaceRects: boolean}|null} 選んだ色（オフにした種類は null）と、スペースを描くか・グループ化の指定。キャンセルなら null
     */
    function showColorDialog(doc) {
        var colorDialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(colorDialog);

        var characterTypePanel = colorDialog.add("panel", undefined, getLabel("panel.characterType"));
        setupPanel(characterTypePanel, 8);
        var baseRow = addColorSwatchRow(characterTypePanel, "base", createDocumentColor(doc, BASE_RGB, BASE_CMYK));
        var fullWidthRow = addColorSwatchRow(characterTypePanel, "fullWidth", createDocumentColor(doc, FULL_WIDTH_RGB, FULL_WIDTH_CMYK));
        var halfWidthRow = addColorSwatchRow(characterTypePanel, "halfWidth", createDocumentColor(doc, HALF_WIDTH_RGB, HALF_WIDTH_CMYK));
        var glyphWidthRow = addColorSwatchRow(characterTypePanel, "glyphWidth", createDocumentColor(doc, GLYPH_WIDTH_RGB, GLYPH_WIDTH_CMYK));

        var spacePanel = colorDialog.add("panel", undefined, getLabel("panel.space"));
        setupPanel(spacePanel, 8);
        /* show() 前に代入した value は読み戻せないので、オンオフは変数で持つ / value set before show() cannot be read back, so keep the state in a variable */
        var isDrawSpaces = DRAW_SPACES;
        var drawSpacesCheckbox = spacePanel.add("checkbox", undefined, getLabel("checkbox.drawSpaces"));
        drawSpacesCheckbox.value = isDrawSpaces;
        drawSpacesCheckbox.helpTip = getLabel("tooltip.drawSpaces");
        var halfSpaceRow = addColorSwatchRow(spacePanel, "halfSpace", createDocumentColor(doc, HALF_SPACE_RGB, HALF_SPACE_CMYK));
        var fullSpaceRow = addColorSwatchRow(spacePanel, "fullSpace", createDocumentColor(doc, FULL_SPACE_RGB, FULL_SPACE_CMYK));
        /* 2つのパネルで色見本の位置をそろえる / line up the swatches across both panels */
        alignLabelWidths([baseRow.label, fullWidthRow.label, halfWidthRow.label, glyphWidthRow.label, halfSpaceRow.label, fullSpaceRow.label], "left");

        var groupSpaceRectsCheckbox = spacePanel.add("checkbox", undefined, getLabel("checkbox.groupSpaceRects"));
        groupSpaceRectsCheckbox.value = GROUP_SPACE_RECTS;
        groupSpaceRectsCheckbox.helpTip = getLabel("tooltip.groupSpaceRects");
        /* スペースの長方形をどちらも描かないときはグループ化を選べなくする / disable grouping when neither space kind is drawn */
        function updateGroupSpaceRectsEnabled() {
            groupSpaceRectsCheckbox.enabled = isDrawSpaces && (halfSpaceRow.isEnabled() || fullSpaceRow.isEnabled());
        }
        /* ［スペースを描画する］がオフなら、パネルの残りをすべてディム / dim the rest of the panel when "Draw spaces" is off */
        function updateSpaceRowsActive() {
            halfSpaceRow.setActive(isDrawSpaces);
            fullSpaceRow.setActive(isDrawSpaces);
            updateGroupSpaceRectsEnabled();
        }
        halfSpaceRow.label.addEventListener("click", updateGroupSpaceRectsEnabled);
        fullSpaceRow.label.addEventListener("click", updateGroupSpaceRectsEnabled);
        /* onClick は value が切り替わったあとに呼ばれる / onClick runs after the value has toggled */
        drawSpacesCheckbox.onClick = function () {
            isDrawSpaces = drawSpacesCheckbox.value;
            updateSpaceRowsActive();
        };
        if (!isDrawSpaces) updateSpaceRowsActive();
        else updateGroupSpaceRectsEnabled();

        var buttonRow = addButtonRow(colorDialog);
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);

        addVersionFooter(colorDialog);
        prepareDialogWindow(colorDialog, SCRIPT_NAME);
        if (colorDialog.show() !== 1) return null;
        return {
            baseColor: baseRow.getColor(),
            fullWidthColor: fullWidthRow.getColor(),
            halfWidthColor: halfWidthRow.getColor(),
            glyphWidthColor: glyphWidthRow.getColor(),
            halfSpaceColor: halfSpaceRow.getColor(),
            fullSpaceColor: fullSpaceRow.getColor(),
            drawSpaces: isDrawSpaces,
            groupSpaceRects: groupSpaceRectsCheckbox.value
        };
    }

    // =========================================
    // メイン処理 / Main
    // =========================================
    if (app.documents.length === 0) return;
    var doc = app.activeDocument;
    var currentSelection = doc.selection;
    if (!currentSelection) return;

    var targetRanges = collectTargetRanges(currentSelection);
    if (targetRanges.length === 0) return;
    /* 選択は描画で変わることがあるので先に集める / collect before drawing, which may change the selection */
    var spaceTargets = collectSpaceTargets(currentSelection);

    var chosenColors = showColorDialog(doc);
    if (!chosenColors) return;

    var glyphForms = getFixedWidthGlyphForms();
    for (var i = 0; i < targetRanges.length; i++) {
        colorCharactersInRange(targetRanges[i], chosenColors, glyphForms);
    }
    if (chosenColors.drawSpaces) markSpaces(doc, spaceTargets, chosenColors, chosenColors.groupSpaceRects);
})();
