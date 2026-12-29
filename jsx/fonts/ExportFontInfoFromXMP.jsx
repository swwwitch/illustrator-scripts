#target illustrator
#targetengine "ExportFontInfoFromXMPEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.ExportFontInfoFromXMP
Meta-Default-language=ja
Name=ドキュメントで使用しているフォント情報を書き出す
Name[en]=Export the font information used in a document
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.1.6
Release-Date=2025-05-10
Tags=font,フォント
X-com.swwwitch-Script-Name=ExportFontInfoFromXMP
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ExportFontInfoFromXMP.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ExportFontInfoFromXMP.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n16e7e95652b6
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fonts/ExportFontInfoFromXMP.jsx
Description-BEGIN
[ja]
ドキュメントに埋め込まれたXMPメタデータから使用フォント情報を抽出し、TXT / CSV / Markdownで書き出します。
XMPで足りない分はドキュメント内のテキストから補い、環境にないフォントだけに絞り込んで書き出すこともできます。
[en]
Extracts font usage information from the XMP metadata embedded in the document and exports it as TXT / CSV / Markdown.
What the XMP lacks is topped up from the text in the document, and the export can be narrowed to the fonts this machine does not have.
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
    "Version": "1.1.6",
    "Name": "ドキュメントで使用しているフォント情報を書き出す",
    "X-com.swwwitch-Script-Name": "ExportFontInfoFromXMP",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ExportFontInfoFromXMP.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ExportFontInfoFromXMP.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n16e7e95652b6",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fonts/ExportFontInfoFromXMP.jsx"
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
    /* 出力ファイル名のサフィックスと区切り線 / Output filename suffix and section divider */
    var FILENAME_SUFFIX = "_fontInfo";
    var SECTION_DIVIDER = "-----------------------------";

    /* ［見つからないフォントのみ］で書き出したときに足すサフィックス / Extra suffix for a "missing fonts only" export */
    var MISSING_FILENAME_SUFFIX = "_missing";

    /* ［書き出し後にフォルダーを開く］の初期値 / Default for "Open the folder after exporting" */
    var OPEN_FOLDER_DEFAULT = true;

    /* ［見つからないフォントのみ］の初期値 / Default for "Missing fonts only" */
    var MISSING_ONLY_DEFAULT = false;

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

    // ファイルビューアで表示（再利用パーツ） / Show in file viewer (reusable)

    /**
     * Path Finder（起動中のとき）か Finder で、フォルダーを開くかファイルを選択して表示する。
     * 補助アプリ /Applications/OpenInFileViewer.app に一時ファイルでパスを渡して起動する。
     * 補助アプリは illustrator-scripts の helpers/OpenInFileViewer.applescript から作る
     * @param {File|Folder} targetItem - 開くフォルダーか、選択して表示するファイル
     * @returns {boolean} 補助アプリを起動できたら true。無い・起動できない・macOS 以外のときは false
     */
    function openInFileViewer(targetItem) {
        /* 定数は巻き上げで未定義にならないよう関数内に置く / Kept local so hoisting never leaves them undefined */
        var viewerAppPath = "/Applications/OpenInFileViewer.app";
        var pathFilePath = "/tmp/open_in_file_viewer_path.txt";

        if ($.os.indexOf("Mac") === -1) return false;
        /* .app は実体がディレクトリなので Folder でも確かめる / An .app is a directory, so check it as a Folder too */
        if (!new Folder(viewerAppPath).exists && !new File(viewerAppPath).exists) return false;

        var pathFile = new File(pathFilePath);
        var written = false;
        try {
            pathFile.encoding = "UTF-8";
            pathFile.lineFeed = "Unix";
            if (pathFile.open("w")) {
                /* fsName で ~ ではなく絶対パスを渡す / fsName gives the absolute POSIX path */
                written = pathFile.write(targetItem.fsName);
            }
        } catch (e) {
        } finally {
            try { pathFile.close(); } catch (closeError) {}
        }
        return written && new File(viewerAppPath).execute();
    }

    // ファイルビューアで表示（再利用パーツ）ここまで / End of the reusable file viewer

    /**
     * UIと出力に使う文言の定義。末端は { ja, en } の組。
     *
     * @type {object}
     */
    var LABELS = {
        dialog: {
            title: { ja: "フォント情報を書き出し", en: "Export Font Info" }
        },
        format: {
            title: { ja: "書き出し形式", en: "Export Format" },
            text: { ja: "テキストファイル（.txt）", en: "Text File (.txt)" },
            csv: { ja: "CSVファイル（.csv）", en: "CSV File (.csv)" },
            markdown: { ja: "Markdownファイル（.md）", en: "Markdown File (.md)" },
            all: { ja: "すべて（3種類書き出し）", en: "All Formats (TXT + CSV + MD)" }
        },
        destination: {
            title: { ja: "書き出し先", en: "Destination" },
            desktop: { ja: "デスクトップ", en: "Desktop" },
            sameFolder: { ja: "ファイルと同じ階層", en: "Same folder as the file" },
            openFolder: { ja: "書き出し後にフォルダーを開く", en: "Open the folder after exporting" }
        },
        tooltip: {
            formatText:     { ja: "タブ区切りのテキストファイルとして書き出します。", en: "Writes a tab-separated text file." },
            formatCsv:      { ja: "カンマ区切りのCSVとして書き出します。表計算ソフトで開けます。", en: "Writes a CSV file that opens in a spreadsheet." },
            formatMarkdown: { ja: "Markdown の表として書き出します。", en: "Writes a Markdown table." },
            formatAll:      { ja: "上の3つの形式をすべて書き出します。", en: "Writes all three formats." },
            destDesktop:    { ja: "デスクトップに保存します。", en: "Saves to the desktop." },
            destSameFolder: { ja: "ドキュメントと同じフォルダーに保存します。未保存のドキュメントでは使えません。", en: "Saves next to the document. Unavailable for unsaved documents." },
            openFolder:     { ja: "書き出したあと、保存先のフォルダーを開きます。", en: "Opens the destination folder once the files are written." },
            missingOnly:    { ja: "この環境に入っていないフォントだけを書き出します。", en: "Writes only the fonts that are missing from this machine." }
        },
        exportOptions: {
            title: { ja: "オプション", en: "Options" },
            missingOnly: { ja: "見つからないフォントのみ", en: "Missing fonts only" }
        },
        button: {
            cancel: { ja: "キャンセル", en: "Cancel" }
        },
        alert: {
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            noFonts: { ja: "フォント情報が見つかりませんでした。", en: "No font information found." },
            noMissingFonts: { ja: "見つからないフォントはありませんでした。", en: "No missing fonts found." },
            done: { ja: "書き出しました。", en: "Exported." },
            writeFailed: { ja: "ファイルを書き込めませんでした：\n", en: "Could not write the file:\n" },
            alreadyWritten: { ja: "書き出し済みのファイル：\n", en: "Already exported:\n" },
            error: { ja: "エラーが発生しました：\n", en: "An error occurred:\n" }
        },
        output: {
            bullet: { ja: "・", en: "- " },
            fontListHeading: { ja: "使用フォント一覧", en: "Font List" },
            fontCount: { ja: "使用フォント数", en: "Font Count" },
            missingFontListHeading: { ja: "見つからないフォント一覧", en: "Missing Font List" },
            missingFontCount: { ja: "見つからないフォント数", en: "Missing Font Count" },
            fontDetailHeading: { ja: "各フォントの情報", en: "Font Details" },
            compositeFonts: { ja: "構成フォント", en: "Composite Fonts" },
            compositeType: { ja: "合成フォント", en: "Composite Font" }
        }
    };

    /**
     * 件数を括弧付きで添えたラベルを返します（日本語は全角括弧、英語は半角括弧）。
     *
     * @param {string} path - ドット区切りのラベルキー。
     * @param {number} count - 括弧内に表示する件数。
     * @returns {string} 件数付きのラベル。
     */
    function labelWithCount(path, count) {
        if (uiLang === "ja") return getLabel(path) + "（" + count + "）";
        return getLabel(path) + " (" + count + ")";
    }

    // =========================================
    // 書き出し形式 / Export Formats
    // =========================================
    /**
     * 書き出し形式ごとの設定。
     *
     * @typedef {object} FormatSpec
     * @property {string} encoding - ファイルのエンコーディング。
     * @property {string} bom - 先頭に書き込むBOM。不要な形式では空文字。
     * @property {string} newline - 行の区切り文字。
     * @property {function} build - 行を生成する関数。(FontEntry[], string, boolean) => string[]
     */

    /**
     * 形式キー（"txt" / "csv" / "md"）から設定を引くテーブル。
     *
     * @type {object}
     */
    var FORMAT_SPECS = {
        txt: { encoding: "UTF-8", bom: "", newline: "\n", build: buildTxtLines },
        /* CSVはExcel向けにBOM付きUTF-16、改行はCRLF / CSV: UTF-16 with BOM and CRLF for Excel */
        csv: { encoding: "UTF-16", bom: "\uFEFF", newline: "\r\n", build: buildCsvLines },
        md: { encoding: "UTF-8", bom: "", newline: "\n", build: buildMarkdownLines }
    };

    // =========================================
    // メイン処理 / Main
    // =========================================
    if (app.documents.length === 0) {
        alert(getLabel("alert.noDocument"));
        return;
    }

    var dialogResult = showFormatDialog();
    if (!dialogResult) return;

    exportFontInfo(dialogResult);

    /**
     * ドキュメントの保存先フォルダーを返します。
     *
     * @param {Document} doc - 対象のドキュメント。
     * @returns {Folder|null} 保存先フォルダー。未保存なら null。
     */
    function getDocumentFolder(doc) {
        /* path は未保存でも実在するフォルダーを返しうるので、ファイル自体の有無で判定する
           / path can point at an existing folder even when unsaved, so test the file itself */
        try {
            var file = doc.fullName;
            return (file && file.exists) ? file.parent : null;
        } catch (e) {
            return null;
        }
    }

    // =========================================
    // UI ヘルパー / UI Helpers
    // =========================================
    /**
     * 指定インデックスのラジオボタンだけを選択し、フォーカスも移します。
     *
     * @param {Array<RadioButton>} radios - 同じグループのラジオボタン。
     * @param {number} index - 選択するラジオボタンのインデックス。
     * @returns {void}
     */
    function selectRadio(radios, index) {
        for (var idx = 0; idx < radios.length; idx++) {
            radios[idx].value = (idx === index);
        }
        /* フォーカスを移さないとキーイベントが元のボタンから発火し続ける / Without moving focus, key events keep firing from the original button */
        radios[index].active = true;
    }

    /**
     * 指定方向で次に選べるラジオボタンのインデックスを返します。
     *
     * @param {Array<RadioButton>} radios - 同じグループのラジオボタン。
     * @param {number} index - 現在のインデックス。
     * @param {number} step - -1 で前、1 で次。
     * @returns {number} 次に選べるインデックス。無ければ index。
     */
    function nextEnabledRadioIndex(radios, index, step) {
        var candidate = index;
        for (var i = 0; i < radios.length; i++) {
            candidate = (candidate + step + radios.length) % radios.length;
            if (radios[candidate].enabled) return candidate;
        }
        return index;
    }

    /**
     * 上下キーでラジオボタンを循環移動できるようにします。
     *
     * @param {Array<RadioButton>} radios - 同じグループのラジオボタン。
     * @returns {void}
     */
    function enableArrowKeyNavigation(radios) {
        for (var i = 0; i < radios.length; i++) {
            (function (index) {
                radios[index].addEventListener("keydown", function (event) {
                    var key = event.keyName;
                    /* 無効なラジオは飛ばす（未保存時の［ファイルと同じ階層］など） / Skip disabled radios, e.g. "Same folder" while unsaved */
                    if (key === "Up" || key === "ArrowUp") {
                        selectRadio(radios, nextEnabledRadioIndex(radios, index, -1));
                    } else if (key === "Down" || key === "ArrowDown") {
                        selectRadio(radios, nextEnabledRadioIndex(radios, index, 1));
                    }
                });
            })(i);
        }
    }

    // =========================================
    // ダイアログ / Dialog
    // =========================================
    /**
     * ダイアログで選択された書き出し条件。
     *
     * @typedef {object} ExportOptions
     * @property {string[]} formats - 書き出す形式（"txt" / "csv" / "md"）の配列。
     * @property {string} destination - "desktop" または "sameFolder"。
     * @property {boolean} openFolder - 書き出し後にフォルダーを開く場合は true。
     * @property {boolean} missingOnly - 見つからないフォントだけを書き出す場合は true。
     */

    /**
     * 書き出し形式と書き出し先を選ぶダイアログを表示します。
     *
     * @returns {ExportOptions|null} 選択された条件。キャンセル時は null。
     */
    function showFormatDialog() {
        var dialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(dialog);

        /* 書き出し形式パネル / Export format panel */
        var formatPanel = dialog.add("panel", undefined, getLabel("format.title"));
        setupPanel(formatPanel, 6);

        var radioText = formatPanel.add("radiobutton", undefined, getLabel("format.text"));
        radioText.helpTip = getLabel("tooltip.formatText");
        var radioCsv = formatPanel.add("radiobutton", undefined, getLabel("format.csv"));
        radioCsv.helpTip = getLabel("tooltip.formatCsv");
        var radioMarkdown = formatPanel.add("radiobutton", undefined, getLabel("format.markdown"));
        radioMarkdown.helpTip = getLabel("tooltip.formatMarkdown");
        var radioAll = formatPanel.add("radiobutton", undefined, getLabel("format.all"));
        radioAll.helpTip = getLabel("tooltip.formatAll");
        radioText.value = true;
        radioText.active = true;
        enableArrowKeyNavigation([radioText, radioCsv, radioMarkdown, radioAll]);

        /* 書き出し先パネル / Destination panel */
        var destinationPanel = dialog.add("panel", undefined, getLabel("destination.title"));
        setupPanel(destinationPanel, 6);

        var radioDesktop = destinationPanel.add("radiobutton", undefined, getLabel("destination.desktop"));
        radioDesktop.helpTip = getLabel("tooltip.destDesktop");
        var radioSameFolder = destinationPanel.add("radiobutton", undefined, getLabel("destination.sameFolder"));
        radioSameFolder.helpTip = getLabel("tooltip.destSameFolder");
        radioDesktop.value = true;
        /* 未保存のドキュメントには同じ階層が無いのでデスクトップだけにする / A never-saved document has no folder of its own, so leave only Desktop */
        radioSameFolder.enabled = !!getDocumentFolder(app.activeDocument);
        enableArrowKeyNavigation([radioDesktop, radioSameFolder]);

        /* ラジオボタンと同じ間隔だと選択肢に見えるため、少し離す / Nudge it down so it doesn't read as a third radio option */
        var openFolderGroup = destinationPanel.add("group");
        setupRow(openFolderGroup);
        openFolderGroup.margins = [0, 4, 0, 0];

        var openFolderCheckbox = openFolderGroup.add("checkbox", undefined, getLabel("destination.openFolder"));
        openFolderCheckbox.helpTip = getLabel("tooltip.openFolder");
        openFolderCheckbox.value = OPEN_FOLDER_DEFAULT;

        /* オプションパネル / Options panel */
        var exportOptionsPanel = dialog.add("panel", undefined, getLabel("exportOptions.title"));
        setupPanel(exportOptionsPanel, 6);

        var missingOnlyCheckbox = exportOptionsPanel.add("checkbox", undefined, getLabel("exportOptions.missingOnly"));
        missingOnlyCheckbox.helpTip = getLabel("tooltip.missingOnly");
        missingOnlyCheckbox.value = MISSING_ONLY_DEFAULT;

        var buttonRow = addButtonRow(dialog);
        var btnCancel = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnOK = buttonRow.rightGroup.add("button", undefined, "OK", { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);

        addVersionFooter(dialog);
        prepareDialogWindow(dialog, SCRIPT_NAME);
        if (dialog.show() !== 1) return null;

        var formats;
        if (radioAll.value) formats = ["txt", "csv", "md"];
        else if (radioCsv.value) formats = ["csv"];
        else if (radioMarkdown.value) formats = ["md"];
        else formats = ["txt"];

        return {
            formats: formats,
            destination: radioSameFolder.value ? "sameFolder" : "desktop",
            openFolder: openFolderCheckbox.value,
            missingOnly: missingOnlyCheckbox.value
        };
    }

    // =========================================
    // 書き出し / Export
    // =========================================
    /**
     * フォント情報を集め、指定された各形式でファイルを書き出します。
     *
     * @param {ExportOptions} exportOptions - ダイアログで選択された書き出し条件。
     * @returns {void}
     */
    function exportFontInfo(exportOptions) {
        /* 途中で失敗しても書けた分を知らせるため、catch から見える位置で宣言する
           / Declared where the catch can see it, so a failure can still report what was written */
        var writtenNames = [];

        try {
            var doc = app.activeDocument;
            var entries = collectFontEntries(doc, exportOptions.missingOnly);
            if (entries.length === 0) {
                alert(getLabel("alert.noFonts"));
                return;
            }

            if (exportOptions.missingOnly) {
                entries = filterMissingFonts(entries);
                if (entries.length === 0) {
                    alert(getLabel("alert.noMissingFonts"));
                    return;
                }
            }

            /* デスクトップ、またはドキュメントと同じフォルダー / Desktop, or the document's own folder */
            var docFolder = getDocumentFolder(doc);
            var outputFolder = (exportOptions.destination === "sameFolder" && docFolder) ? docFolder : Folder.desktop;
            writeFontInfoFiles(entries, exportOptions, outputFolder, doc.name, writtenNames);

            if (exportOptions.openFolder) {
                if (!openInFileViewer(outputFolder)) outputFolder.execute();
            } else {
                /* フォルダーを開かない場合だけ、書き出し結果をアラートで知らせる / Report the result only when the folder is not opened */
                alert(getLabel("alert.done") + "\n" + writtenNames.join("\n"));
            }

        } catch (e) {
            alert(exportErrorMessage(e, writtenNames));
        }
    }

    /**
     * 書き出し中の例外から、アラートに表示する文面を組み立てます。
     *
     * @param {Error} e - 捕捉した例外。
     * @param {string[]} writtenNames - そこまでに書き出せたファイル名の配列。
     * @returns {string} アラートに表示する文面。
     */
    function exportErrorMessage(e, writtenNames) {
        var message = e.message ? e.message : String(e);

        /* 書き込み失敗は自前の見出しを持つので、汎用のエラー見出しを重ねない
           / A write failure carries its own heading, so don't stack the generic one on top of it */
        if (!e.isWriteFailure) {
            message = getLabel("alert.error") + message + (e.line ? "\n(line " + e.line + ")" : "");
        }

        /* 3種類書き出しでは一部だけ書けていることがあるので、その分も知らせる
           / A multi-format export may have written part of its files, so report those too */
        if (writtenNames.length > 0) {
            message += "\n\n" + getLabel("alert.alreadyWritten") + writtenNames.join("\n");
        }

        return message;
    }

    /**
     * 指定された各形式でファイルを書き出します。
     *
     * @param {FontEntry[]} entries - 抽出済みのフォント情報。
     * @param {ExportOptions} exportOptions - ダイアログで選択された書き出し条件。
     * @param {Folder} outputFolder - 書き出し先フォルダー。
     * @param {string} docName - 拡張子を含むドキュメント名。
     * @param {string[]} writtenNames - 書き出せたファイル名を追記する配列。
     * @returns {void}
     */
    function writeFontInfoFiles(entries, exportOptions, outputFolder, docName, writtenNames) {
        var formats = exportOptions.formats;
        /* 絞り込んだ結果を全件の一覧と取り違えないよう、ファイル名を分ける
           / Give the filtered export its own name so it can't be mistaken for a full font list */
        var baseName = docName.replace(/\.[^\.]+$/, "") + FILENAME_SUFFIX +
            (exportOptions.missingOnly ? MISSING_FILENAME_SUFFIX : "");

        for (var i = 0; i < formats.length; i++) {
            var spec = FORMAT_SPECS[formats[i]];
            var file = uniqueOutputFile(outputFolder, baseName, "." + formats[i]);
            writeLines(file, spec, spec.build(entries, docName, exportOptions.missingOnly));
            writtenNames.push(decodeURI(file.name));
        }
    }

    /**
     * 指定フォルダー内で重複しないファイルオブジェクトを返します。
     *
     * @param {Folder} folder - 書き出し先フォルダー。
     * @param {string} baseName - 拡張子を除いたファイル名。
     * @param {string} ext - ドットを含む拡張子（".csv" など）。
     * @returns {File} 既存ファイルと重複しない File。
     */
    function uniqueOutputFile(folder, baseName, ext) {
        var file = new File(folder + "/" + baseName + ext);
        var counter = 2;
        while (file.exists) {
            file = new File(folder + "/" + baseName + "_" + counter + ext);
            counter++;
        }
        return file;
    }

    /**
     * 形式ごとの設定にしたがって行を書き込みます。
     *
     * @param {File} file - 書き出し先ファイル。
     * @param {FormatSpec} spec - 形式ごとの設定。
     * @param {string[]} lines - 書き込む行の配列。
     * @returns {void}
     */
    function writeLines(file, spec, lines) {
        file.encoding = spec.encoding;
        /* 権限が無い場合などは無音で失敗するため、必ず戻り値を確認 / open() fails silently (e.g. no write permission), so always check it */
        if (!file.open("w")) {
            var writeError = new Error(getLabel("alert.writeFailed") + decodeURI(file.fsName));
            /* 見出し付きのメッセージであることの目印 / Marks the message as already carrying its own heading */
            writeError.isWriteFailure = true;
            throw writeError;
        }
        file.write(spec.bom + lines.join(spec.newline));
        file.close();
    }

    // =========================================
    // フォント情報の抽出 / Font Data Extraction
    // =========================================
    /**
     * フォント1件分の情報。
     *
     * @typedef {object} FontEntry
     * @property {FontFields} fields - フォント属性。
     * @property {string[]} members - 構成フォント名の配列。合成フォントでなければ空配列。
     */

    /**
     * ドキュメントからフォント情報を集めます。
     *
     * @param {Document} doc - 対象のドキュメント。
     * @param {boolean} missingOnly - 見つからないフォントだけを書き出す場合は true。
     * @returns {FontEntry[]} フォント情報の配列。1件も無ければ空配列。
     */
    function collectFontEntries(doc, missingOnly) {
        var xmpEntries = extractFontEntriesFromXMP(readXMPString(doc));

        /* 保存済みならXMPが現状と一致する。未保存・編集中のXMPは前回保存時のままなので、
           テキストから拾った分を足して補う（テキスト走査は重いのでここでしか走らせない）
           / A saved document's XMP matches what's on screen; an unsaved or edited one still holds the
             last-saved XMP, so top it up from the text (the costly scan runs only in that case).
           保存済みでもXMPにフォント情報が無いことがある（旧バージョンでの保存、メタデータの除去）ので、
           そのときもテキストから拾う
           / A saved document can still carry no font block at all (saved by an older Illustrator,
             or stripped by a preflight tool), so fall back to the text scan there as well.
           見つからないフォントを探すときは、保存済みでも必ず走査する。プレビュー表示だけの
           埋め込みフォントは、XMPではなくDOMのファミリー名にしか印が残らないため
           / When hunting for missing fonts, scan even a saved document: a face shown only as an
             embedded preview is marked in the DOM's family name and nowhere in the XMP */
        if (doc.saved && xmpEntries.length > 0 && !missingOnly) return xmpEntries;

        return mergeFontEntries(xmpEntries, extractFontEntriesFromText(doc));
    }

    /**
     * XMP由来のフォント情報に、そこに無いテキスト由来の分だけを足します。
     *
     * @param {FontEntry[]} xmpEntries - XMPから抽出したフォント情報。
     * @param {FontEntry[]} textEntries - テキストから集めたフォント情報。
     * @returns {FontEntry[]} マージ後の配列。XMP由来を先に並べる。
     */
    function mergeFontEntries(xmpEntries, textEntries) {
        var seen = {};
        var merged = [];
        var i;

        /* XMP由来は version やフォントファイル名まで揃っているので、重複時はこちらを残す
           / XMP entries carry version and file name, so they win on a duplicate */
        for (i = 0; i < xmpEntries.length; i++) {
            markFontEntrySeen(seen, xmpEntries[i]);
            merged.push(xmpEntries[i]);
        }

        for (i = 0; i < textEntries.length; i++) {
            var existing = seenFontEntry(seen, textEntries[i]);
            if (existing) {
                /* 埋め込みの印はDOMにしか出ないので、残すXMP側のエントリへ引き継ぐ
                   / The embedded marker shows up only in the DOM, so carry it over to the XMP entry we keep */
                if (textEntries[i].fields.isEmbedded) existing.fields.isEmbedded = true;
                continue;
            }
            markFontEntrySeen(seen, textEntries[i]);
            merged.push(textEntries[i]);
        }

        return merged;
    }

    /**
     * フォント1件を「既出」として記録します。
     *
     * @param {object} seen - 既出フォントの索引。
     * @param {FontEntry} entry - 記録するフォント。
     * @returns {void}
     */
    function markFontEntrySeen(seen, entry) {
        var keys = fontEntryKeys(entry);
        for (var i = 0; i < keys.length; i++) {
            seen[keys[i]] = entry;
        }
    }

    /**
     * 同じフォントとして既出のエントリを返します。
     *
     * PostScript名はフォントを一意に決めるので、あるときはそれだけで判定します。
     * 「ファミリー フェイス」は別フォントどうしでも一致しうるため、PostScript名が無いときの代用にとどめます。
     *
     * @param {object} seen - 既出フォントの索引。
     * @param {FontEntry} entry - 判定するフォント。
     * @returns {FontEntry|null} 既出ならそのエントリ。無ければ null。
     */
    function seenFontEntry(seen, entry) {
        if (entry.fields.name) return seen["postScript:" + entry.fields.name] || null;

        var displayName = fontDisplayName(entry.fields);
        return displayName ? (seen["display:" + displayName] || null) : null;
    }

    /**
     * 重複判定に使うキーを返します。
     *
     * XMPとDOMで綴りが揃わないことがあるため、PostScript名と表示名の両方を登録します。
     *
     * @param {FontEntry} entry - 対象のフォント。
     * @returns {string[]} 照合に使うキーの配列。
     */
    function fontEntryKeys(entry) {
        var keys = [];
        var displayName = fontDisplayName(entry.fields);
        /* Object のプロパティ名と衝突させないため接頭辞を付ける / Prefix the keys so font names can't collide with Object members */
        if (entry.fields.name) keys.push("postScript:" + entry.fields.name);
        if (displayName) keys.push("display:" + displayName);
        return keys;
    }

    /**
     * ドキュメントのXMP文字列を取得します。
     *
     * @param {Document} doc - 対象のドキュメント。
     * @returns {string} XMP文字列。取得できない場合は空文字。
     */
    function readXMPString(doc) {
        /* 文字列として読むだけなので AdobeXMPScript の読み込みは要らない
           / Read as a plain string, so there's no need to load AdobeXMPScript */
        try {
            return doc.XMPString || "";
        } catch (e) {
            return "";
        }
    }

    /**
     * XMP文字列から主フォントと構成フォントを抽出します。
     *
     * @param {string} xmpString - ドキュメントのXMP文字列。
     * @returns {FontEntry[]} 抽出結果。フォント情報が無い場合は空配列。
     */
    function extractFontEntriesFromXMP(xmpString) {
        var fontsMatch = xmpString.match(/<xmpTPg:Fonts>[\s\S]*?<\/xmpTPg:Fonts>/);
        if (!fontsMatch) return [];

        /* 構成フォントは主フォントの rdf:li に入れ子で並ぶため、主フォントの開始タグで分割する
           / Composite members are nested inside the primary rdf:li, so split on the primary's start tag */
        var chunks = fontsMatch[0].split(/<rdf:li[^>]*rdf:parseType="Resource"[^>]*>/);

        var entries = [];

        /* chunks[0] は最初の主フォントより前の部分なので読み飛ばす / chunks[0] precedes the first primary font */
        for (var i = 1; i < chunks.length; i++) {
            entries.push({
                fields: fontFields(chunks[i]),
                members: extractCompositeMembers(chunks[i])
            });
        }

        return entries;
    }

    /**
     * ドキュメント内のテキストから使用フォントを集めます（XMPを補うための走査）。
     *
     * バージョンやフォントファイル名はDOMから取得できないため空になります。
     *
     * @param {Document} doc - 対象のドキュメント。
     * @returns {FontEntry[]} フォント情報の配列。テキストが無ければ空配列。
     */
    function extractFontEntriesFromText(doc) {
        var seen = {};
        var entries = [];
        var frames = doc.textFrames;
        var frameCount = frames.length;

        for (var i = 0; i < frameCount; i++) {
            var chars;
            /* 壊れたストーリーやプラグイン所有のテキストでは参照自体が失敗するので、そのフレームだけ飛ばす
               / A broken story or plugin-owned text throws on access, so skip just that frame */
            try {
                /* フォントは文字単位で変わるため、1文字ずつ見るしかない（範囲単位では混在時に先頭の書式しか返らない）
                   / Fonts change per character, and a mixed range reports only its first character's font */
                chars = frames[i].textRange.characters;
            } catch (eFrame) {
                continue;
            }

            /* 長さはDOM参照なので、ループ条件で毎回読み直さない / chars.length hits the DOM, so read it once */
            var charCount = chars.length;

            for (var j = 0; j < charCount; j++) {
                var font;
                try {
                    font = chars[j].characterAttributes.textFont;
                } catch (e) {
                    continue;
                }
                if (!font) continue;

                /* キーの体系は mergeFontEntries と揃える（DOM由来は必ずPostScript名を持つ）
                   / Same key scheme as mergeFontEntries; a DOM font always carries a PostScript name */
                if (seen["postScript:" + font.name]) continue;

                var entry = {
                    fields: {
                        name: font.name,
                        family: font.family,
                        face: font.style,
                        type: "",
                        version: "",
                        fileName: "",
                        isComposite: false,
                        isEmbedded: isEmbeddedSubsetFamily(font.family)
                    },
                    members: []
                };
                markFontEntrySeen(seen, entry);
                entries.push(entry);
            }
        }

        return entries;
    }

    /**
     * 主フォントのXML断片から、構成フォント名（合成フォントの中身）を取り出します。
     *
     * @param {string} entryXml - 主フォント1件分のXML断片。
     * @returns {string[]} 構成フォント名の配列。合成フォントでなければ空配列。
     */
    function extractCompositeMembers(entryXml) {
        var memberEntries = entryXml.match(/<rdf:li[^>]*>[\s\S]*?<\/rdf:li>/g);
        if (!memberEntries) return [];

        var members = [];
        for (var i = 0; i < memberEntries.length; i++) {
            /* タグを除いたプレーンな構成フォント名 / Plain composite member name with tags stripped */
            members.push(decodeXmlEntities(memberEntries[i].replace(/<[^>]+>/g, "")));
        }
        return members;
    }

    // =========================================
    // 見つからないフォントの判定 / Missing Font Detection
    // =========================================
    /**
     * インストール済みフォント名の索引。初回参照時に作る。
     *
     * 代入付きの宣言は巻き上げでメイン処理より後に走り、初期化子が死ぬので付けない。
     *
     * @type {object|undefined}
     */
    var installedFontIndex;

    /**
     * インストール済みフォントの名前を引ける索引を返します。
     *
     * @returns {object} 名前をキーにした索引。
     */
    function getInstalledFontIndex() {
        if (installedFontIndex) return installedFontIndex;

        installedFontIndex = {};
        var fonts = app.textFonts;
        /* 長さはDOM参照なので、ループ条件で毎回読み直さない / fonts.length hits the DOM, so read it once */
        var fontCount = fonts.length;

        for (var i = 0; i < fontCount; i++) {
            var font = fonts[i];
            /* 環境にないフォントの仮エントリは導入済みとして数えない / A placeholder is not an installed font */
            if (isPlaceholderFont(font)) continue;

            /* XMPの値がPostScript名・表示名のどちらで入っていても引けるようにする。
               ファミリー名だけのキーは作らない（未導入のフェイスまで導入済みと判定してしまう）
               / Index the PostScript and display spellings, since XMP may carry either.
                 Never index the bare family: it would pass off an absent face as installed */
            installedFontIndex["font:" + font.name] = true;
            installedFontIndex["font:" + trimSpaces(font.family + " " + font.style)] = true;
        }
        return installedFontIndex;
    }

    /**
     * 環境にないフォントの代わりにIllustratorが置く仮エントリかを判定します。
     *
     * 環境にないフォントも app.textFonts に並ぶため、名前の照合だけでは導入済みと区別できません。
     * 仮エントリはフェイス情報を持たないため style が空になり、ファミリー名にPostScript名がそのまま入ります。
     * 合成フォントも style は空ですが、ファミリー名は合成フォント名なので当たりません。
     *
     * @param {TextFont} font - app.textFonts の1件。
     * @returns {boolean} 仮エントリなら true。
     */
    function isPlaceholderFont(font) {
        var name, family, style;
        try {
            name = font.name;
            family = font.family;
            style = font.style;
        } catch (e) {
            /* 読めないものは判定できないので、導入済みのまま扱う / Unreadable entries stay indexed */
            return false;
        }
        return style === "" && family === name;
    }

    /**
     * ドキュメントに埋め込まれたフォントのファミリー名かを判定します。
     *
     * 環境にないフォントをプレビューだけ表示している場合、ファミリー名に
     * "YAYCIH+" のようなサブセット接頭辞（英大文字6文字＋"+"）が付きます。
     * 同名のフォントが app.textFonts にあっても、実際に使われているのは埋め込みの方です。
     *
     * @param {string} family - ファミリー名。
     * @returns {boolean} 埋め込み由来なら true。
     */
    function isEmbeddedSubsetFamily(family) {
        return !!family && /^[A-Z]{6}\+/.test(family);
    }

    /**
     * 指定名のフォントがインストールされているかを判定します。
     *
     * @param {string} fontName - フォント名。
     * @returns {boolean} インストール済み、または名前が空なら true。
     */
    function isFontInstalled(fontName) {
        /* 名前が無いものは判定できないので、見つからない扱いにはしない / An empty name can't be judged, so don't call it missing */
        if (!fontName) return true;
        return getInstalledFontIndex()["font:" + fontName] === true;
    }

    /**
     * フォントファイル名から拡張子を取り除きます。
     *
     * 合成フォントの構成フォントは "RyoGothicStd-Bold.otf" のようにファイル名で記録されるため、
     * 拡張子を落とすとPostScript名や「ファミリー フェイス」と照合できます。
     *
     * @param {string} memberName - 構成フォント名。
     * @returns {string} 拡張子を除いた名前。既知の拡張子でなければそのまま返す。
     */
    function stripFontFileExtension(memberName) {
        if (!memberName) return "";
        /* フォント名自体にドットが入ることがあるので、既知のフォント拡張子だけを落とす
           / A font name can contain dots, so strip only the known font extensions */
        return memberName.replace(/\.(otf|ttf|ttc|otc|dfont|pfb|pfm|suit)$/i, "");
    }

    /**
     * フォント1件が見つからないフォントかを判定します。
     *
     * @param {FontEntry} entry - 判定対象のフォント。
     * @returns {boolean} 見つからないフォントなら true。
     */
    function isFontMissing(entry) {
        var f = entry.fields;

        /* 埋め込みのサブセットで表示しているものは、この環境には入っていない
           / A face shown from an embedded subset is not installed on this machine */
        if (f.isEmbedded) return true;

        /* 合成フォントは app.textFonts に "ATC-<合成フォント名のhex>" として並ぶ（style は空、ファミリー名は合成フォント名）。
           本体が無ければその時点で欠落、あれば構成フォントの側で判定する。
           構成フォントが取れないときは判定できないため、欠落とは見なさない
           / A composite is listed as "ATC-<hex of its name>" with an empty style and the composite's name as its family.
             Missing composite: report it outright; otherwise judge by the members.
             With no members to judge by, treat it as undetermined rather than missing */
        if (f.isComposite) {
            if (!isFontInstalled(f.name)) return true;

            for (var i = 0; i < entry.members.length; i++) {
                /* 構成フォントはファイル名で記録されるので、拡張子を落としてから照合する
                   / Members are recorded as file names, so drop the extension before the lookup */
                if (!isFontInstalled(stripFontFileExtension(entry.members[i]))) return true;
            }
            return false;
        }

        return !isFontInstalled(f.name);
    }

    /**
     * 見つからないフォントだけを抜き出します。
     *
     * @param {FontEntry[]} entries - フォント情報の配列。
     * @returns {FontEntry[]} 見つからないフォントだけの配列。
     */
    function filterMissingFonts(entries) {
        var missing = [];
        for (var i = 0; i < entries.length; i++) {
            if (isFontMissing(entries[i])) missing.push(entries[i]);
        }
        return missing;
    }

    // =========================================
    // 行の生成 / Line Builders
    // =========================================
    /**
     * 一覧見出しに使うラベルキーを返します。
     *
     * @param {boolean} missingOnly - 見つからないフォントだけの一覧なら true。
     * @returns {string} ラベルキー。
     */
    function fontListHeadingKey(missingOnly) {
        return missingOnly ? "output.missingFontListHeading" : "output.fontListHeading";
    }

    /**
     * フォント数に使うラベルキーを返します。
     *
     * @param {boolean} missingOnly - 見つからないフォントだけの一覧なら true。
     * @returns {string} ラベルキー。
     */
    function fontCountKey(missingOnly) {
        return missingOnly ? "output.missingFontCount" : "output.fontCount";
    }

    /**
     * テキスト形式（タブ区切り）の行を生成します。
     *
     * @param {FontEntry[]} entries - 抽出済みのフォント情報。
     * @param {string} fileName - 見出しに使うドキュメント名。
     * @param {boolean} missingOnly - 見つからないフォントだけの一覧なら true。
     * @returns {string[]} 書き込む行の配列。
     */
    function buildTxtLines(entries, fileName, missingOnly) {
        var bullet = getLabel("output.bullet");
        var lines = [];

        lines.push(labelText(fontListHeadingKey(missingOnly)) + " " + fileName + "\n");
        lines.push(labelWithCount(fontCountKey(missingOnly), entries.length) + "\n");

        for (var i = 0; i < entries.length; i++) {
            lines.push(bullet + fontDisplayName(entries[i].fields));
        }

        lines.push("\n" + SECTION_DIVIDER);

        for (i = 0; i < entries.length; i++) {
            lines = lines.concat(txtFontBlock(entries[i]));
        }

        return lines;
    }

    /**
     * テキスト形式の、フォント1件分の行を生成します。
     *
     * @param {FontEntry} entry - 出力するフォント。
     * @returns {string[]} フォント1件分の行。
     */
    function txtFontBlock(entry) {
        var f = entry.fields;
        var pairs = fontDetailPairs(f, true);
        var lines = [];

        for (var i = 0; i < pairs.length; i++) {
            lines.push(pairs[i][0] + ":\t" + pairs[i][1]);
        }

        if (hasCompositeMembers(f, entry.members)) {
            var bullet = getLabel("output.bullet");
            lines.push(labelText("output.compositeFonts"));
            for (var j = 0; j < entry.members.length; j++) {
                lines.push(bullet + entry.members[j]);
            }
        }

        lines.push(SECTION_DIVIDER);
        return lines;
    }

    /**
     * Markdown形式の行を生成します。
     *
     * @param {FontEntry[]} entries - 抽出済みのフォント情報。
     * @param {string} fileName - 見出しに使うドキュメント名。
     * @param {boolean} missingOnly - 見つからないフォントだけの一覧なら true。
     * @returns {string[]} 書き込む行の配列。
     */
    function buildMarkdownLines(entries, fileName, missingOnly) {
        var headingKey = fontListHeadingKey(missingOnly);
        var lines = [];

        lines.push("# " + getLabel(headingKey) + " " + escapeMarkdown(fileName) + "\n");
        // lines.push("[TOC]");
        lines.push("");
        lines.push("## " + getLabel(headingKey) + "\n");
        lines.push(labelWithCount(fontCountKey(missingOnly), entries.length) + "\n");

        for (var i = 0; i < entries.length; i++) {
            lines.push("- " + escapeMarkdown(fontDisplayName(entries[i].fields)));
        }

        lines.push("\n## " + getLabel("output.fontDetailHeading") + "\n");

        for (i = 0; i < entries.length; i++) {
            lines = lines.concat(markdownFontBlock(entries[i]));
        }

        return lines;
    }

    /**
     * Markdown形式の、フォント1件分の行を生成します。
     *
     * @param {FontEntry} entry - 出力するフォント。
     * @returns {string[]} フォント1件分の行。
     */
    function markdownFontBlock(entry) {
        var f = entry.fields;
        /* ファミリー名は見出しに出るので詳細では省く / The family is already in the heading, so skip it in the details */
        var pairs = fontDetailPairs(f, false);
        var lines = [];

        /* 同じファミリーで複数フェイスがあると見出しが重複するため、フェイスまで含める / Include the face; family alone duplicates headings across faces */
        lines.push("### " + escapeMarkdown(fontDisplayName(f)));
        lines.push("");

        for (var i = 0; i < pairs.length; i++) {
            lines.push("- " + pairs[i][0] + ": " + escapeMarkdown(pairs[i][1]));
        }

        if (hasCompositeMembers(f, entry.members)) {
            lines.push("");
            lines.push("#### " + getLabel("output.compositeFonts"));
            lines.push("");
            for (var j = 0; j < entry.members.length; j++) {
                lines.push("- " + escapeMarkdown(entry.members[j]));
            }
            lines.push("");
        }

        lines.push("");
        return lines;
    }

    /**
     * CSV形式の行を生成します。
     *
     * @param {FontEntry[]} entries - 抽出済みのフォント情報。
     * @returns {string[]} ヘッダー行を含む、書き込む行の配列。
     */
    function buildCsvLines(entries) {
        var lines = ["fontName,fontFamily,fontFace,fontType,version,fileName"];

        for (var i = 0; i < entries.length; i++) {
            var f = entries[i].fields;
            lines.push([
                escapeCsv(f.name),
                escapeCsv(f.family),
                escapeCsv(f.face),
                escapeCsv(f.type),
                escapeCsv(f.version),
                escapeCsv(f.fileName)
            ].join(","));
        }

        return lines;
    }

    /**
     * 詳細セクションに並べる「項目名・値」の組を返します。
     *
     * @param {FontFields} f - フォント属性。
     * @param {boolean} includeFamily - fontFamily を含める場合は true。
     * @returns {Array<string[]>} [項目名, 値] の配列。
     */
    function fontDetailPairs(f, includeFamily) {
        var pairs = [["fontName", f.name]];
        if (includeFamily) pairs.push(["fontFamily", f.family]);
        pairs.push(["fontFace", f.face]);
        pairs.push(["fontType", f.type]);
        /* 合成フォントにバージョンは無い / Composite fonts carry no version */
        if (!f.isComposite) pairs.push(["version", f.version]);
        pairs.push(["fileName", f.fileName]);
        return pairs;
    }

    /**
     * 構成フォントの一覧を出力すべきかを判定します。
     *
     * @param {FontFields} f - フォント属性。
     * @param {string[]} members - 構成フォント名の配列。
     * @returns {boolean} 出力すべきなら true。
     */
    function hasCompositeMembers(f, members) {
        return f.isComposite && !!members && members.length > 0;
    }

    // =========================================
    // フォント情報の取り出し / Font Field Extraction
    // =========================================
    /**
     * 1フォント分の属性。
     *
     * @typedef {object} FontFields
     * @property {string} name - フォント名（PostScript名）。
     * @property {string} family - ファミリー名。
     * @property {string} face - フェイス名。
     * @property {string} type - フォント種別。合成フォントの場合はローカライズした表記。
     * @property {string} version - バージョン文字列。合成フォントの場合は空文字。
     * @property {string} fileName - フォントファイル名。
     * @property {boolean} isComposite - 合成フォントなら true。
     * @property {boolean} isEmbedded - ドキュメント埋め込みのサブセットで表示されているなら true。
     */

    /**
     * 1エントリ分のフォント属性をまとめて取り出します。
     *
     * @param {string} entryXml - 主フォント1件分のXML断片。
     * @returns {FontFields} 取り出した属性。
     */
    function fontFields(entryXml) {
        var isComposite = getFontProp(entryXml, "composite") === "True";
        var family = getFontProp(entryXml, "fontFamily");
        return {
            name: getFontProp(entryXml, "fontName"),
            family: family,
            face: getFontProp(entryXml, "fontFace"),
            type: isComposite ? getLabel("output.compositeType") : getFontProp(entryXml, "fontType"),
            version: isComposite ? "" : getFontProp(entryXml, "versionString"),
            fileName: getFontProp(entryXml, "fontFileName"),
            isComposite: isComposite,
            isEmbedded: isEmbeddedSubsetFamily(family)
        };
    }

    /**
     * 一覧表示用の「ファミリー フェイス」名を返します。
     *
     * @param {FontFields} f - フォント属性。
     * @returns {string} ファミリー名とフェイス名を連結した名前。前後の空白は除去。
     */
    function fontDisplayName(f) {
        return trimSpaces(f.family + " " + f.face);
    }

    /**
     * 前後の空白を取り除きます。
     *
     * @param {string} value - 対象の文字列。
     * @returns {string} 前後の空白を除いた文字列。
     */
    function trimSpaces(value) {
        return value ? value.toString().replace(/^\s+|\s+$/g, "") : "";
    }

    /**
     * stFnt: 名前空間のタグ値を取得します。
     *
     * @param {string} entryXml - 主フォント1件分のXML断片。
     * @param {string} tag - 名前空間を除いたタグ名（"fontName" など）。
     * @returns {string} タグの値。見つからない場合は空文字。
     */
    function getFontProp(entryXml, tag) {
        return getTagValue(entryXml, "stFnt:" + tag);
    }

    /**
     * 指定タグの内側テキストを取得します（値に改行を含む場合も対応）。
     *
     * @param {string} str - 検索対象のXML断片。
     * @param {string} tag - 名前空間を含むタグ名（"stFnt:fontName" など）。
     * @returns {string} 実体参照を復号した値。見つからない場合は空文字。
     */
    function getTagValue(str, tag) {
        var tagPattern = new RegExp("<" + tag + ">([\\s\\S]*?)</" + tag + ">");
        var match = str.match(tagPattern);
        return (match && match[1]) ? decodeXmlEntities(match[1]) : "";
    }

    // =========================================
    // エスケープ / Escaping
    // =========================================
    /**
     * XMLの実体参照を復号します。
     *
     * @param {string} value - 復号する文字列。
     * @returns {string} 復号した文字列。
     */
    function decodeXmlEntities(value) {
        if (!value) return "";
        /* &amp; は二重復号を避けるため最後に処理 / Decode &amp; last to avoid double decoding */
        return value.toString()
            .replace(/&lt;/g, "<")
            .replace(/&gt;/g, ">")
            .replace(/&quot;/g, '"')
            .replace(/&apos;/g, "'")
            .replace(/&#x([0-9a-fA-F]+);/g, function (whole, hex) {
                return String.fromCharCode(parseInt(hex, 16));
            })
            .replace(/&#([0-9]+);/g, function (whole, dec) {
                return String.fromCharCode(parseInt(dec, 10));
            })
            .replace(/&amp;/g, "&");
    }

    /**
     * CSVセル用にエスケープします（必要なときだけダブルクォートで囲む）。
     *
     * @param {string} value - エスケープする値。
     * @returns {string} エスケープ後の文字列。
     */
    function escapeCsv(value) {
        if (!value) return "";
        value = value.toString();
        /* 改行は CR / LF どちらでも行が壊れるため、両方を対象にする / Both CR and LF break the row, so quote either one */
        return value.match(/[",\r\n]/) ? '"' + value.replace(/"/g, '""') + '"' : value;
    }

    /**
     * Markdown用にエスケープします（アンダースコアのみ）。
     *
     * @param {string} value - エスケープする値。
     * @returns {string} エスケープ後の文字列。
     */
    function escapeMarkdown(value) {
        return value ? value.toString().replace(/_/g, "\\_") : "";
    }

})();
