#targetengine "SwwwitchPalettes"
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
Script-ID=com.swwwitch.illustrator.TypeBasicsPalette
Meta-Default-language=ja
Name=基本的な文字組み設定を調整するパネル
Name[en]=Set the basic text-composition attributes from a palette
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.2.6
Release-Date=2026-07-07
Tags=text,テキスト
X-com.swwwitch-Script-Name=TypeBasicsPalette
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/TypeBasicsPalette.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/TypeBasicsPalette.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n29e7115b5e70
X-com.swwwitch-Pro-URL=https://note.com/dtp_tranist/n/n4e2b79cf2891
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/TypeBasicsPalette.jsx
Description-BEGIN
[ja]
選択したテキストの基本的な文字組み設定（フォントサイズと行送り・自動カーニング・プロポーショナルメトリクス・文字ツメ・トラッキング）だけをまとめて行う常駐パレットです。
[en]
A persistent palette covering just the basics of typography for the selected text: font size and leading, auto-kerning, proportional metrics, tsume and tracking.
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
    "Version": "1.2.6",
    "Name": "基本的な文字組み設定を調整するパネル",
    "X-com.swwwitch-Script-Name": "TypeBasicsPalette",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/TypeBasicsPalette.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/TypeBasicsPalette.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n29e7115b5e70",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/TypeBasicsPalette.jsx"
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

    var ROW_SPACING           = 8;                 /* 行・グループ内の既定の間隔 / default row and group spacing */
    var INNER_PANEL_SPACING   = 6;                 /* 各パネル内の間隔 / spacing inside each panel */
    var MAIN_COLUMN_SPACING   = 8;                 /* パネルどうしの間隔 / spacing between panels */
    var LEADING_LABEL_WIDTH   = 68;                /* サイズ／行送りの項目名の幅 / width of the size and leading labels */
    var LEADING_FIELD_CHARS   = 4;                 /* サイズ／行送りの入力欄の幅 / width of the size and leading fields */
    var SPACING_FIELD_CHARS   = 3;                 /* 文字ツメ／トラッキングの入力欄の幅 / width of the tsume and tracking fields */
    var PROP_METRICS_MARGINS  = [0, 0, 0, 4];      /* プロポーショナルメトリクス行の余白 / margins of the proportional metrics row */

    // =========================================
    // 値の範囲 / Value ranges
    // =========================================
    var TSUME_MIN     = 0;    /* 文字ツメ（%） / tsume (%) */
    var TSUME_MAX     = 100;
    var TRACKING_MIN  = -100; /* トラッキング（1/1000 em） / tracking (1/1000 em) */
    var TRACKING_MAX  = 500;
    var FONT_SIZE_STEP_MIN = 0.1; /* ∧∨・↑↓で下げられるフォントサイズの下限 / lowest font size reachable with the steppers */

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

    /* ラベル定義 / Label definitions */
    var LABELS = {
        dialog: {
            title: { ja: "文字組み基本パネル", en: "Type Basics Panel" }
        },
        panel: {
            sizeAndLeading: { ja: "フォントサイズと行送り", en: "Font Size & Leading" },
            autoKern: { ja: "自動カーニング", en: "Auto Kerning" },
            spacingAdjust: { ja: "字間調整", en: "Letter Spacing" }
        },
        fieldLabel: {
            fontSize: { ja: "サイズ", en: "Size" },
            leading: { ja: "行送り", en: "Leading" },
            leadingPercent: { ja: "行送り%", en: "Leading %" },
            tsume: { ja: "文字ツメ", en: "Tsume" },
            tracking: { ja: "トラッキング", en: "Tracking" }
        },
        checkbox: {
            propMetrics: { ja: "プロポーショナルメトリクス", en: "Proportional Metrics" }
        },
        radio: {
            kernMono: { ja: "和文等幅", en: "Metrics - Roman Only" },
            kernZero: { ja: "0", en: "0" },
            kernMetrics: { ja: "メトリクス", en: "Metrics" },
            kernOptical: { ja: "オプティカル", en: "Optical" }
        },
        button: {
            reload: { ja: "再読み込み", en: "Reload" }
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
            fontSize: { ja: "選択テキストのフォントサイズ。", en: "Font size of the selection." },
            autoKern: {
                ja: "自動カーニング方式（和文等幅／0／メトリクス／オプティカル）。",
                en: "Auto-kerning method (Japanese equal width / 0 / Metrics / Optical)."
            },
            kernMono: {
                ja: "欧文だけメトリクスで詰め、和文は等幅のままにします。プロポーショナルメトリクスはオフにします。",
                en: "Kerns only Roman text by its metrics and keeps Japanese equal width. Turns proportional metrics off."
            },
            kernZero: {
                ja: "自動カーニングを使いません。プロポーショナルメトリクスはオフにします。",
                en: "Turns auto-kerning off. Also turns proportional metrics off."
            },
            kernMetrics: {
                ja: "フォントのメトリクスで詰め、プロポーショナルメトリクスもオンにします。",
                en: "Kerns by the font's metrics and turns proportional metrics on."
            },
            kernOptical: {
                ja: "字形の形から自動で詰めます。プロポーショナルメトリクスはオフにします。",
                en: "Kerns from the glyph shapes. Turns proportional metrics off."
            },
            tsume: { ja: "文字ツメ（0〜100%）。隣接する文字の食い込み量。", en: "Tsume (0–100%): how much adjacent characters tighten." },
            tsumeSlider: {
                ja: "文字ツメを 0〜100% で調整します。Shift キーを押しながら動かすと 10% 刻みになります。",
                en: "Adjusts tsume from 0 to 100%. Hold Shift while dragging to snap to steps of 10%."
            },
            tracking: { ja: "字間（1/1000em）をまとめて調整します（-100〜500）。", en: "Adjusts overall letter spacing in 1/1000 em (-100 to 500)." },
            trackingSlider: {
                ja: "トラッキングを -100〜500 で調整します。Shift キーを押しながら動かすと 10 刻みになります。",
                en: "Adjusts tracking from -100 to 500. Hold Shift while dragging to snap to steps of 10."
            },
            leading: {
                ja: "行送り。% を段落の自動行送り量に設定し、行送りはサイズに自動追従します。",
                en: "Leading: sets the % as the paragraph's auto-leading amount; leading follows the font size."
            },
            leadingEffective: {
                ja: "実質の行送り（フォントサイズ×行送り%）。ここに値を入れると % を逆算して設定します。",
                en: "The effective leading (font size × leading %). Enter a value here to set the leading by back-calculating the %."
            },
            reload: {
                ja: "選択中のテキストの現在値を読み取り直して UI に反映します。",
                en: "Re-read the current values from the selection and reflect them in the UI."
            },
            leadingAuto: {
                ja: "自動計算：現在の行送り（絶対値）からフォントサイズに対する％を計算し、行送り（%）に反映して適用します。",
                en: "Auto: compute the % of the current (absolute) leading relative to the font size, set it in Leading (%), and apply."
            },
            proportionalMetrics: {
                ja: "プロポーショナルメトリクス（和文プロポーショナル字形／メトリクス由来のツメ）をオン／オフします。",
                en: "Toggle proportional metrics (proportional CJK glyph spacing from font metrics)."
            }
        },
        status: {
            stepReloaded: { ja: "選択が変わったので読み直しました", en: "Selection changed; reloaded" }
        },
        alert: {
            applyError: { ja: "適用に失敗しました", en: "Apply failed" },
            partialApply: { ja: "{total}件のうち{failed}件に適用できませんでした", en: "Could not apply to {failed} of {total} items" }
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

    /**
     * 行送りの単位ラベルを返す（文字サイズが Q のとき、行送りは「H」と呼ぶ）
     * @param {{code: number, label: string}} textUnit - 文字サイズの単位
     * @returns {string} 行送りの単位ラベル
     */
    function getLeadingUnitLabel(textUnit) {
        return (textUnit.code === 5) ? "H" : textUnit.label;
    }

    // =========================================
    // メインエンジンで実行する DOM 処理 / DOM helpers run on the main engine
    //
    // 以下の関数群は toString() で連結し、BridgeTalk 本文に同梱して
    // メインエンジン（生きた DOM を持つ）で eval される。常駐エンジン側
    // からは直接呼ばず、本文への埋め込み用途のみ。
    // toString() で送るため JSDoc は付けず、関数内のコメントも /* */ だけにする
    // These are serialized with toString(), so they carry no JSDoc and only /* */ comments
    // =========================================

    /* 型名を安全に取得 / Safely resolve a type name */
    function getTypeName(domObject) {
        if (domObject === null || domObject === undefined) return "";
        if (domObject.typename) return domObject.typename;
        try {
            return domObject.constructor ? domObject.constructor.name : "";
        } catch (e) {
            return "";
        }
    }

    /* 例外を短いメッセージ文字列へ / Reduce an exception to a short message string */
    function errMessage(e) {
        return (e && e.message) ? e.message : String(e);
    }

    /* 1 アイテムからテキスト範囲を収集（グループは中を再帰）/ Collect text ranges from one item (descend into groups) */
    function collectTextRangesFromItem(pageItem, selectedRanges) {
        if (!pageItem) return;
        var itemType = getTypeName(pageItem);
        if (itemType === "TextFrame") {
            selectedRanges.push(pageItem.textRange);
        } else if (itemType === "TextRange") {
            selectedRanges.push(pageItem);
        } else if (itemType === "GroupItem" && pageItem.pageItems) {
            for (var i = 0; i < pageItem.pageItems.length; i++) collectTextRangesFromItem(pageItem.pageItems[i], selectedRanges);
        }
    }

    /* 選択中のテキスト範囲を取得 / Get selected text ranges from current document */
    function getSelectedTextRanges() {
        var currentSelection = app.activeDocument.selection;
        var selectedRanges = [];
        if (!currentSelection) return selectedRanges;
        /* テキスト編集モードでは selection が配列でなく TextRange になる / In text-edit mode the selection is a TextRange, not an array */
        if (getTypeName(currentSelection) === "TextRange") {
            selectedRanges.push(currentSelection);
            return selectedRanges;
        }
        if (currentSelection.length === 0) return selectedRanges;
        for (var i = 0; i < currentSelection.length; i++) {
            collectTextRangesFromItem(currentSelection[i], selectedRanges);
        }
        return selectedRanges;
    }

    /* 選択が触れている段落を「段落全体の範囲」で取得 / Get the full paragraphs the selection touches */
    function getSelectedParagraphRanges() {
        var textRanges = getSelectedTextRanges();
        var paragraphRanges = [];
        for (var i = 0; i < textRanges.length; i++) {
            try {
                var paragraphs = textRanges[i].paragraphs;
                for (var j = 0; j < paragraphs.length; j++) paragraphRanges.push(paragraphs[j]);
            } catch (e) { }
        }
        return paragraphRanges;
    }

    /* 方式 ID を AutoKernType の列挙値へ変換 / Resolve a method id to an AutoKernType enum value
       和文等幅は欧文のみメトリクス＝和文は等幅（METRICSROMANONLY）*/
    function resolveAutoKernType(methodId) {
        if (methodId === "mono") return AutoKernType.METRICSROMANONLY;
        if (methodId === "metrics") return AutoKernType.AUTO;
        if (methodId === "optical") return AutoKernType.OPTICAL;
        return AutoKernType.NOAUTOKERN;
    }

    /* 選択範囲にカーニング方式を適用 / Apply a kerning method to the given ranges
       メトリクスのときのみプロポーショナルメトリクスをON、それ以外はOFF */
    function applyKerningToRanges(textRanges, kerningMethod) {
        var failedCount = 0;
        var useProportionalMetrics = (kerningMethod === AutoKernType.AUTO);
        for (var i = 0; i < textRanges.length; i++) {
            try {
                textRanges[i].characterAttributes.kerningMethod = kerningMethod;
                textRanges[i].characterAttributes.proportionalMetrics = useProportionalMetrics;
            } catch (e) {
                /* 適用できない範囲はスキップして数える / Skip and count ranges that can't take these attributes */
                failedCount++;
            }
        }
        return failedCount;
    }

    /* 選択範囲にプロポーショナルメトリクスを適用 / Apply proportional metrics to the given ranges */
    function applyPropMetricsToRanges(textRanges, useProportionalMetrics) {
        var failedCount = 0;
        for (var i = 0; i < textRanges.length; i++) {
            try {
                textRanges[i].characterAttributes.proportionalMetrics = useProportionalMetrics;
            } catch (e) {
                /* 適用できない範囲はスキップして数える / Skip and count ranges that can't take this attribute */
                failedCount++;
            }
        }
        return failedCount;
    }

    /* 選択範囲に文字ツメを適用 / Apply Tsume to the given ranges（0〜100 の百分率）*/
    function applyTsumeToRanges(textRanges, tsumePercent) {
        var failedCount = 0;
        for (var i = 0; i < textRanges.length; i++) {
            try {
                textRanges[i].characterAttributes.Tsume = tsumePercent;
            } catch (e) {
                /* 適用できない範囲はスキップして数える / Skip and count ranges that can't take this attribute */
                failedCount++;
            }
        }
        return failedCount;
    }

    /* 選択範囲にトラッキングを適用 / Apply tracking to the given ranges（1/1000 em 単位）*/
    function applyTrackingToRanges(textRanges, trackingValue) {
        var failedCount = 0;
        for (var i = 0; i < textRanges.length; i++) {
            try {
                textRanges[i].characterAttributes.tracking = trackingValue;
            } catch (e) {
                /* 適用できない範囲はスキップして数える / Skip and count ranges that can't take this attribute */
                failedCount++;
            }
        }
        return failedCount;
    }

    /* 自動カーニング method を ID 文字列へ / Convert a kerning method (AutoKernType) to an id string */
    function kernMethodToId(kerningMethod) {
        var methodText = String(kerningMethod);
        if (methodText === String(AutoKernType.AUTO)) return "metrics";
        if (methodText === String(AutoKernType.OPTICAL)) return "optical";
        if (methodText === String(AutoKernType.METRICSROMANONLY)) return "mono";
        if (methodText === String(AutoKernType.NOAUTOKERN)) return "zero";
        return "";
    }

    /* テキスト範囲っぽい型か / Is this a text-range-like type */
    function isTextRangeLikeType(typeName) {
        return typeName === "TextRange" || typeName === "InsertionPoint" || typeName === "Character" ||
            typeName === "Word" || typeName === "Line" || typeName === "Paragraph";
    }

    /* 親をたどって TextFrame を返す / Walk up parents to the enclosing TextFrame */
    function findParentTextFrame(textItem) {
        var currentItem = textItem;
        for (var i = 0; i < 20; i++) {
            if (!currentItem) return null;
            if (getTypeName(currentItem) === "TextFrame") return currentItem;
            try { currentItem = currentItem.parent; } catch (e) { return null; }
        }
        return null;
    }

    /* TextFrame の重複判定キー / A dedup key for a TextFrame */
    function getTextFrameKey(textFrame) {
        try { if (textFrame.uuid) return textFrame.uuid; } catch (e) { }
        var bounds = textFrame.visibleBounds;
        var frameContents = "";
        try { frameContents = String(textFrame.contents); } catch (eContents) { }
        var contentKey = frameContents.length + ":" + frameContents.substring(0, 16);
        return textFrame.typename + ":" + textFrame.position[0] + ":" + textFrame.position[1] + ":" + bounds.join(":") + ":" + contentKey;
    }

    /* 処理可能なテキストフレームか判定し、該当すれば返す / Return the item if it is a processable TextFrame */
    function getProcessableTextFrame(pageItem) {
        if (!pageItem || pageItem.typename !== "TextFrame") return null;
        if (!pageItem.contents) return null;
        if (!pageItem.lines || pageItem.lines.length === 0) return null;
        return pageItem;
    }

    /* 選択から重複なしの処理対象テキストフレームを収集 / Collect unique processable text frames from the selection */
    function collectLeadingFrames(selectionItems) {
        var textFrames = [];
        var seenFrameKeys = {};
        var itemList = (selectionItems && selectionItems.typename) ? [selectionItems] : (selectionItems || []);
        for (var i = 0; i < itemList.length; i++) collectLeadingFramesFromItem(itemList[i], textFrames, seenFrameKeys);
        return textFrames;
    }

    /* 1 アイテムからフレームを収集（グループは中を走査、テキスト編集モードの範囲は親フレームへ）/ Collect frames from one item */
    function collectLeadingFramesFromItem(pageItem, textFrames, seenFrameKeys) {
        if (!pageItem) return;
        var typeName = getTypeName(pageItem);
        if (typeName === "TextFrame") { addLeadingFrame(pageItem, textFrames, seenFrameKeys); return; }
        if (isTextRangeLikeType(typeName)) { addLeadingFrame(findParentTextFrame(pageItem), textFrames, seenFrameKeys); return; }
        if (typeName === "GroupItem" && pageItem.pageItems) {
            for (var i = 0; i < pageItem.pageItems.length; i++) collectLeadingFramesFromItem(pageItem.pageItems[i], textFrames, seenFrameKeys);
        }
    }

    /* 処理可能なフレームを重複なく追加 / Add a processable frame, skipping duplicates */
    function addLeadingFrame(candidateFrame, textFrames, seenFrameKeys) {
        var textFrame = getProcessableTextFrame(candidateFrame);
        if (!textFrame) return;
        var frameKey = getTextFrameKey(textFrame);
        if (seenFrameKeys[frameKey]) return;
        seenFrameKeys[frameKey] = true;
        textFrames.push(textFrame);
    }

    /* 段落に自動行送りを設定：自動行送り量（%）を段落属性に、各文字を autoLeading=true に
       これにより Illustrator 上は常に「自動」表示となり、行送りはフォントサイズに追従する */
    function applyAutoLeadingToParagraphs(paragraphRanges, percent) {
        var failedCount = 0;
        for (var i = 0; i < paragraphRanges.length; i++) {
            try {
                paragraphRanges[i].paragraphAttributes.autoLeadingAmount = percent;
                paragraphRanges[i].characterAttributes.autoLeading = true;
            } catch (e) {
                /* 適用できない範囲はスキップして数える / Skip and count ranges that can't take these attributes */
                failedCount++;
            }
        }
        return failedCount;
    }

    /* 選択の現在値を読み取り、初期表示用にエンコード / Read the selection's current state for reflection
       戻り値: count|fontSizePt|autoAmount|kernId|tsume|tracking|propMetrics|leadingPt
       注意: 文字属性は「最初のフレームの先頭文字」を代表値として読む簡略化。
       行送り%（autoAmount）は適用先と揃えるため、選択が触れている先頭段落から読む */
    function readState(textFrames, paragraphRanges) {
        var count = textFrames.length;
        var fontSizePt = NaN, autoAmount = NaN, kernId = "", tsume = NaN, tracking = NaN, propMetrics = 0, leadingPt = NaN;
        for (var i = 0; i < textFrames.length; i++) {
            try {
                var lines = textFrames[i].lines;
                if (lines && lines.length > 0 && lines[0].characters.length > 0) {
                    var charAttributes = lines[0].characters[0].characterAttributes;
                    fontSizePt = charAttributes.size;
                    leadingPt = charAttributes.leading;
                    kernId = kernMethodToId(charAttributes.kerningMethod);
                    tsume = charAttributes.Tsume;
                    tracking = charAttributes.tracking;
                    propMetrics = charAttributes.proportionalMetrics ? 1 : 0;
                    break;
                }
            } catch (e) { }
        }
        if (paragraphRanges && paragraphRanges.length > 0) {
            try { autoAmount = paragraphRanges[0].paragraphAttributes.autoLeadingAmount; } catch (eAuto) { }
        }
        return [count, fontSizePt, autoAmount, kernId, tsume, tracking, propMetrics, leadingPt].join("|");
    }

    /* 選択の実際の行送り（絶対値 pt）とフォントサイズを読む / Read the actual leading (absolute pt) and font size
       戻り値: leadingPt|sizePt（先頭フレームの先頭文字を代表値として読む）*/
    function readLeadingAbs(textFrames) {
        var leadingPt = NaN, sizePt = NaN;
        for (var i = 0; i < textFrames.length; i++) {
            try {
                var lines = textFrames[i].lines;
                if (lines && lines.length > 0 && lines[0].characters.length > 0) {
                    var charAttributes = lines[0].characters[0].characterAttributes;
                    leadingPt = charAttributes.leading;
                    sizePt = charAttributes.size;
                    break;
                }
            } catch (e) { }
        }
        return leadingPt + "|" + sizePt;
    }

    /* 選択範囲へ作用する定型アクションの共通処理（空チェック→try→redraw→件数返却）/ Shared wrapper for range actions
       applyToRanges は適用できなかった件数を返す。1件でもあれば "ERR:PART:<失敗>/<全体>" / applyToRanges returns the failed count; any failure gives "ERR:PART:<failed>/<total>" */
    function runRangeAction(textRanges, applyToRanges) {
        if (textRanges.length === 0) return "OK:0";
        var failedCount = 0;
        try { failedCount = applyToRanges() || 0; } catch (e) { return "ERR:" + errMessage(e); }
        app.redraw();
        if (failedCount > 0) return "ERR:PART:" + failedCount + "/" + textRanges.length;
        return "OK:" + textRanges.length;
    }

    /* ドキュメントの識別子（パス。保存していなければ名前）/ Document key: the full path, or the name when unsaved */
    function getStepDocKey(doc) {
        var docPath = "";
        try { docPath = doc.fullName.fsName; } catch (e) { docPath = ""; }
        if (!docPath) { try { docPath = doc.name; } catch (e2) { docPath = ""; } }
        return docPath;
    }

    /* 選択の目印（選択した項目の参照。テキスト編集中は親フレームと、範囲の位置・長さ）/ Selection anchors: the selected items, or in text-edit mode the parent frame plus the range offset and length */
    function getStepAnchors(currentSelection) {
        var anchors = [];
        if (!currentSelection) return anchors;
        if (getTypeName(currentSelection) === "TextRange") {
            var rangeKey = "";
            try { rangeKey = currentSelection.characterOffset + ":" + currentSelection.length; } catch (e) { rangeKey = ""; }
            anchors.push({ item: findParentTextFrame(currentSelection), range: rangeKey });
            return anchors;
        }
        for (var i = 0; i < currentSelection.length; i++) anchors.push({ item: currentSelection[i], range: "" });
        return anchors;
    }

    /* getState で値を読んだ選択を控え、照合用の番号を返す（直近16件）/ Record the selection getState read and return its token (last 16 kept) */
    function recordStepTargets(doc) {
        var targetStore = $.global.__TypeBasicsStepTargets;
        if (!targetStore) {
            targetStore = { lastToken: 0, snapshots: [] };
            $.global.__TypeBasicsStepTargets = targetStore;
        }
        targetStore.lastToken++;
        targetStore.snapshots.push({ token: targetStore.lastToken, docKey: getStepDocKey(doc), anchors: getStepAnchors(doc.selection) });
        while (targetStore.snapshots.length > 16) targetStore.snapshots.shift();
        return targetStore.lastToken;
    }

    /* 番号の選択と今の選択が同じか（ドキュメント・項目・範囲）/ Whether the current selection is the one recorded under this token */
    function isSameStepTarget(doc, stepToken) {
        var targetStore = $.global.__TypeBasicsStepTargets;
        if (!targetStore) return false;
        var snapshot = null;
        for (var i = 0; i < targetStore.snapshots.length; i++) {
            if (targetStore.snapshots[i].token === stepToken) { snapshot = targetStore.snapshots[i]; break; }
        }
        if (!snapshot) return false;
        if (getStepDocKey(doc) !== snapshot.docKey) return false;
        var anchors = getStepAnchors(doc.selection);
        if (anchors.length !== snapshot.anchors.length) return false;
        try {
            for (var k = 0; k < anchors.length; k++) {
                if (anchors[k].item !== snapshot.anchors[k].item) return false;
                if (anchors[k].range !== snapshot.anchors[k].range) return false;
            }
        } catch (e) {
            return false;
        }
        return true;
    }

    // =========================================
    // メインエンジン委譲 / Main-engine delegation (BridgeTalk)
    // =========================================

    /* メインエンジンへ送る処理関数（上で定義済みのものを再利用）
       Functions shipped to the main engine (reuse of the helpers above) */
    var WORKER_FUNCS = [
        getTypeName, errMessage, runRangeAction, collectTextRangesFromItem, getSelectedTextRanges, getSelectedParagraphRanges,
        resolveAutoKernType, applyKerningToRanges, applyPropMetricsToRanges, applyTsumeToRanges, applyTrackingToRanges, kernMethodToId,
        isTextRangeLikeType, findParentTextFrame, getTextFrameKey,
        getProcessableTextFrame, collectLeadingFrames, collectLeadingFramesFromItem, addLeadingFrame,
        applyAutoLeadingToParagraphs, readState, readLeadingAbs,
        getStepDocKey, getStepAnchors, recordStepTargets, isSameStepTarget
    ];

    var workerLibCache = null;

    /**
     * 送る関数を toString() で連結したソース文字列を返す（初回だけ組み立てる）
     * @returns {string} メインエンジンへ同梱するソース
     */
    function getWorkerLibSource() {
        if (workerLibCache === null) {
            workerLibCache = "";
            for (var i = 0; i < WORKER_FUNCS.length; i++) workerLibCache += WORKER_FUNCS[i].toString() + "\n";
        }
        return workerLibCache;
    }

    /* メインエンジンで実行されるディスパッチャ / Dispatcher executed on the main engine
       結果は "OK:<payload>" または "ERR:<msg>" の文字列で返す（toString() で送るので JSDoc なし）
       ∧∨・↑↓の増減（params.stepToken あり）は、値を読んだ選択と今の選択が異なれば何もせず "STALE" を返す
       A step (params.stepToken set) returns "STALE" without changing anything when the selection is not the one its values were read from */
    function dispatchAction(actionId, params) {
        if (app.documents.length === 0) return "ERR:nodoc";
        try { app.activeDocument; } catch (e) { return "ERR:nodoc"; }
        if (params && params.stepToken !== undefined && !isSameStepTarget(app.activeDocument, params.stepToken)) return "STALE";

        var textRanges = getSelectedTextRanges();
        if (actionId === "count") {
            return "OK:" + textRanges.length;
        }
        if (actionId === "getState") {
            /* the last field is the token a later step sends back */
            return "OK:" + readState(collectLeadingFrames(app.activeDocument.selection), getSelectedParagraphRanges()) + "|" + recordStepTargets(app.activeDocument);
        }
        if (actionId === "getLeadingAbs") {
            return "OK:" + readLeadingAbs(collectLeadingFrames(app.activeDocument.selection));
        }
        /* 自動カーニング・文字ツメは段落単位（選択が触れた段落全体へ）/ Auto-kerning & Tsume apply per paragraph */
        if (actionId === "apply") { var kernParas = getSelectedParagraphRanges(); return runRangeAction(kernParas, function () { return applyKerningToRanges(kernParas, resolveAutoKernType(params.method)); }); }
        if (actionId === "applyPropMetrics") { var propParas = getSelectedParagraphRanges(); return runRangeAction(propParas, function () { return applyPropMetricsToRanges(propParas, params.propMetrics === 1); }); }
        if (actionId === "applyTsume") { var tsumeParas = getSelectedParagraphRanges(); return runRangeAction(tsumeParas, function () { return applyTsumeToRanges(tsumeParas, params.value); }); }
        /* トラッキングはラン（選択）単位のまま / Tracking stays per selection (run) */
        if (actionId === "applyTracking") return runRangeAction(textRanges, function () { return applyTrackingToRanges(textRanges, params.tracking); });
        if (actionId === "applyFontSize") return runRangeAction(textRanges, function () {
            for (var rangeIndex = 0; rangeIndex < textRanges.length; rangeIndex++) textRanges[rangeIndex].characterAttributes.size = params.sizePt;
        });
        if (actionId === "applyLeading") {
            var leadingFrames = collectLeadingFrames(app.activeDocument.selection);
            if (leadingFrames.length === 0) return "OK:0";
            var leadingParas = getSelectedParagraphRanges();
            var leadingFailed = 0;
            try {
                /* 自動行送り量（%）を段落ごとに設定し、常に自動行送りに / Set the auto-leading amount (%) per paragraph; always auto-leading
                   行送りの基準（leadingType）はUIで扱わないため触らない / The leading basis is not exposed in the UI, so leave it alone */
                leadingFailed = applyAutoLeadingToParagraphs(leadingParas, params.percent);
            } catch (errLeading) {
                return "ERR:" + errMessage(errLeading);
            }
            app.redraw();
            if (leadingFailed > 0) return "ERR:PART:" + leadingFailed + "/" + leadingParas.length;
            return "OK:" + leadingFrames.length;
        }
        return "OK:0";
    }
    var DISPATCH_SRC = "(" + dispatchAction.toString() + ")";

    /**
     * パラメータを安全な JS リテラル文字列にする
     * @param {Object|null} params - 送るパラメータ
     * @returns {string} オブジェクトリテラルのソース
     */
    function paramsToSource(params) {
        if (!params) return "{}";
        var literalParts = [];
        if (params.method !== undefined) literalParts.push('method:decodeURIComponent("' + encodeURIComponent(params.method) + '")');
        if (params.value !== undefined) literalParts.push("value:" + parseInt(params.value, 10));
        if (params.propMetrics !== undefined) literalParts.push("propMetrics:" + (params.propMetrics ? 1 : 0));
        if (params.tracking !== undefined) literalParts.push("tracking:" + parseInt(params.tracking, 10));
        if (params.sizePt !== undefined) literalParts.push("sizePt:" + params.sizePt);
        if (params.percent !== undefined) literalParts.push("percent:" + params.percent);
        if (params.stepToken !== undefined) literalParts.push("stepToken:" + parseInt(params.stepToken, 10));
        return "{" + literalParts.join(",") + "}";
    }

    /**
     * ソースをメインエンジンへ送り、結果マーカーを解析して onDone(status, payload) を呼ぶ。
     * BridgeTalk は本文送信時にバックスラッシュをエスケープするため、コード全体を
     * encodeURIComponent で包んで送り、ターゲットで decodeURIComponent + eval して復元する
     * @param {string} workerCode - 実行するソース
     * @param {Function} onDone - 完了時に呼ぶ関数（"ok" / "stale" / "error" と本文。"stale" は値を読んだ選択と異なり、何もしなかったとき）
     * @returns {void}
     */
    function sendWorker(workerCode, onDone) {
        var bridgeTalk = new BridgeTalk();
        bridgeTalk.target = BridgeTalk.appSpecifier;
        bridgeTalk.body = "eval(decodeURIComponent(\"" + encodeURIComponent(workerCode) + "\"));";
        bridgeTalk.onResult = function (response) {
            var payload = response.body || "";
            var colonIndex = payload.indexOf(":");
            var marker = colonIndex >= 0 ? payload.substring(0, colonIndex) : payload;
            var rest = colonIndex >= 0 ? payload.substring(colonIndex + 1) : "";
            if (marker === "OK") onDone("ok", rest);
            else if (marker === "STALE") onDone("stale", rest);
            else onDone("error", rest);
        };
        bridgeTalk.onError = function (response) { onDone("error", response && response.body ? response.body : "BridgeTalk error"); };
        bridgeTalk.send();
    }

    /**
     * メインエンジンへアクションを委譲する（非同期）
     * @param {string} actionId - dispatchAction() に渡すアクション名
     * @param {Object|null} params - パラメータ
     * @param {Function} onDone - 完了時に呼ぶ関数
     * @returns {void}
     */
    function runWorker(actionId, params, onDone) {
        var workerCode = getWorkerLibSource() + "\nvar __r=" + DISPATCH_SRC + "(\"" + actionId + "\"," + paramsToSource(params) + ");__r;";
        sendWorker(workerCode, onDone);
    }

    // =========================================
    // UI部品 / UI helpers
    // =========================================

    /**
     * グループの共通設定（row / column で整列を切り替え）
     * @param {Group} targetGroup - 対象のグループ
     * @param {string} [orientation] - "row" または "column"（既定）
     * @param {number} [spacing] - 間隔（省略時は ROW_SPACING）
     * @returns {void}
     */
    function setupGroup(targetGroup, orientation, spacing) {
        var groupOrientation = orientation || "column";
        targetGroup.orientation = groupOrientation;
        targetGroup.alignChildren = (groupOrientation === "row") ? ["left", "center"] : ["left", "top"];
        targetGroup.alignment = "fill";
        targetGroup.spacing = (typeof spacing === "number") ? spacing : ROW_SPACING;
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
     * 同じ行に∧∨と入力欄を隙間0で並べて追加する（↑↓キーも∧∨と同じ処理で増減する）。
     * 下限・上限と増減後の処理は、イベント接続時に .stepOptions へ入れる
     * @param {Group} parent - 追加先の行
     * @param {string} initialText - 初期値
     * @param {boolean} [isInteger] - 整数の欄なら true（∧∨のツールチップが変わる）
     * @returns {EditText} 入力欄（∧∨は .stepperGroup、増減の設定は .stepOptions で参照できる）
     */
    function addStepperEditText(parent, initialText, isInteger) {
        var stepperInputGroup = parent.add("group");
        stepperInputGroup.orientation = "row";
        stepperInputGroup.alignChildren = ["left", "center"];
        stepperInputGroup.spacing = 0;
        stepperInputGroup.margins = 0;

        var editText;
        var stepOptions = { step: 1, min: 0, integer: !!isInteger };
        /* 増減の前の欄の文字を控える（∧∨・↑↓の増減は最初にこの関数を呼ぶ。空欄からの増減を適用しないため）/
           Note the field text before a step (the stepper calls this first), so a step from a blank field is not applied */
        var stepperGroup = addStepper(stepperInputGroup, function () { editText.textBeforeStep = editText.text; return editText; }, stepOptions);
        editText = stepperInputGroup.add("edittext", undefined, initialText);
        editText.stepperGroup = stepperGroup;
        editText.stepOptions = stepOptions;
        bindSteppedArrowKeys(editText, stepperGroup);
        return editText;
    }

    /**
     * 小数第1位の欄に、∧∨・↑↓での増減後の処理をつなぐ（表示は常に小数第1位にそろえる）
     * @param {EditText} editText - addStepperEditText() で作った入力欄
     * @param {number} minValue - 下限
     * @param {Function} onUpdate - 増減後に呼ぶ関数
     * @returns {void}
     */
    function bindOneDecimalStepper(editText, minValue, onUpdate) {
        editText.stepOptions.min = minValue;
        editText.stepOptions.onStep = function () {
            editText.text = parseFloat(editText.text).toFixed(1);
            onUpdate();
        };
    }

    /**
     * スライダー値を丸める（Shift 併用で 10 刻み）
     * @param {number} sliderValue - スライダーの値
     * @returns {number} 丸めた値
     */
    function snapSliderValue(sliderValue) {
        var isShiftPressed = ScriptUI.environment.keyboardState.shiftKey;
        return isShiftPressed ? Math.round(sliderValue / 10) * 10 : Math.round(sliderValue);
    }

    /**
     * スライダーを入力欄と連動させ、確定時に onCommit を呼ぶ
     * @param {Slider} slider - 対象のスライダー
     * @param {EditText} valueInput - 連動する入力欄
     * @param {Function} onCommit - 確定した値を受け取る関数
     * @returns {void}
     */
    function bindSliderToInput(slider, valueInput, onCommit) {
        /**
         * スライダーの値を丸めて入力欄へ写す
         * @returns {number} 丸めた値
         */
        function syncFromSlider() {
            var snappedValue = snapSliderValue(slider.value);
            slider.value = snappedValue;
            valueInput.text = String(snappedValue);
            return snappedValue;
        }
        slider.onChanging = syncFromSlider;
        slider.onChange = function () { onCommit(syncFromSlider()); };
    }

    /**
     * 入力欄を範囲内に丸めてスライダーへ反映し、onCommit を呼ぶハンドラを作る
     * @param {EditText} valueInput - 対象の入力欄
     * @param {Slider} slider - 連動するスライダー
     * @param {number} minValue - 最小値
     * @param {number} maxValue - 最大値
     * @param {Function} onCommit - 確定した値を受け取る関数
     * @returns {Function} 入力欄の onChange に設定するハンドラ
     */
    function makeClampedInputHandler(valueInput, slider, minValue, maxValue, onCommit) {
        return function () {
            var clampedValue = Math.round(parseFloat(valueInput.text));
            if (isNaN(clampedValue)) return;
            if (clampedValue < minValue) clampedValue = minValue;
            else if (clampedValue > maxValue) clampedValue = maxValue;
            valueInput.text = String(clampedValue);
            slider.value = clampedValue;
            onCommit(clampedValue);
        };
    }

    /**
     * スライダーと入力欄へ値を反映する
     * @param {Slider} slider - 対象のスライダー
     * @param {EditText} valueInput - 連動する入力欄
     * @param {number} value - 反映する値
     * @returns {void}
     */
    function reflectSliderValue(slider, valueInput, value) {
        slider.value = value;
        valueInput.text = String(value);
    }

    /**
     * ラジオを1つだけ選択する（別コンテナのラジオも手動で排他にする）
     * @param {RadioButton[]} radios - 対象のラジオ
     * @param {number} selectedIndex - 選択する位置
     * @returns {void}
     */
    function selectExclusiveRadio(radios, selectedIndex) {
        for (var i = 0; i < radios.length; i++) radios[i].value = (i === selectedIndex);
    }

    // =========================================
    // UI構築 / Build UI
    // =========================================

    /**
     * 自動カーニングの選択肢を返す
     * @returns {Array<{id: string, label: Object, tooltip: Object}>} 選択肢
     */
    function createAutoKernOptions() {
        return [
            { id: "mono", label: LABELS.radio.kernMono, tooltip: LABELS.tooltip.kernMono },
            { id: "zero", label: LABELS.radio.kernZero, tooltip: LABELS.tooltip.kernZero },
            { id: "metrics", label: LABELS.radio.kernMetrics, tooltip: LABELS.tooltip.kernMetrics },
            { id: "optical", label: LABELS.radio.kernOptical, tooltip: LABELS.tooltip.kernOptical }
        ];
    }

    /**
     * 「項目名＋入力欄＋単位」の行を追加する
     * @param {Panel} parentPanel - 追加先のパネル
     * @param {Object} labelEntry - 項目名のラベル定義
     * @param {string} unitText - 単位の表示
     * @param {Object} tooltipEntry - 項目名と入力欄の tooltip
     * @returns {{fieldRow: Group, rowLabel: StaticText, fieldInput: EditText}} 作成した行
     */
    function addLeadingFieldRow(parentPanel, labelEntry, unitText, tooltipEntry) {
        var fieldRow = parentPanel.add("group");
        fieldRow.orientation = "row";
        fieldRow.alignChildren = ["left", "center"];
        var rowLabel = fieldRow.add("statictext", undefined, labelText(labelEntry));
        var fieldInput = addStepperEditText(fieldRow, "", false);
        fieldInput.characters = LEADING_FIELD_CHARS;
        fieldRow.add("statictext", undefined, unitText);
        rowLabel.helpTip = getLabel(tooltipEntry);
        fieldInput.helpTip = rowLabel.helpTip;
        return { fieldRow: fieldRow, rowLabel: rowLabel, fieldInput: fieldInput };
    }

    /**
     * 「フォントサイズと行送り」パネルを作る
     * @param {Group} parentGroup - 追加先のグループ
     * @param {{code: number, label: string}} textUnit - 文字サイズの単位
     * @returns {{fontSizeInput: EditText, leadingEffectiveInput: EditText, leadingPercentInput: EditText, leadingAutoButton: Group}} 作成したコントロール
     */
    function buildLeadingPanel(parentGroup, textUnit) {
        var leadingPanel = parentGroup.add("panel", undefined, getLabel(LABELS.panel.sizeAndLeading));
        setupPanel(leadingPanel, INNER_PANEL_SPACING);
        leadingPanel.alignChildren = "left";
        leadingPanel.helpTip = getLabel(LABELS.tooltip.leading);

        /* フォントサイズ / Font size */
        var fontSizeRow = addLeadingFieldRow(leadingPanel, LABELS.fieldLabel.fontSize, textUnit.label, LABELS.tooltip.fontSize);

        /* 実質（フォントサイズ×行送り% の結果。ここに入力すると % を逆算）/ Effective leading (size × %) */
        var effectiveRow = addLeadingFieldRow(leadingPanel, LABELS.fieldLabel.leading, getLeadingUnitLabel(textUnit), LABELS.tooltip.leadingEffective);

        /* 行送り（自動行送り量 %）/ Leading (auto-leading amount %) */
        var percentRow = addLeadingFieldRow(leadingPanel, LABELS.fieldLabel.leadingPercent, "%", LABELS.tooltip.leading);
        var leadingAutoButton = addIconButton(percentRow.fieldRow, ICON_BUTTON_SIZE, drawAutoIcon);
        leadingAutoButton.helpTip = getLabel(LABELS.tooltip.leadingAuto);

        /* ラベル幅を揃える / Unify label widths */
        fontSizeRow.rowLabel.preferredSize.width = LEADING_LABEL_WIDTH;
        effectiveRow.rowLabel.preferredSize.width = LEADING_LABEL_WIDTH;
        percentRow.rowLabel.preferredSize.width = LEADING_LABEL_WIDTH;

        return {
            fontSizeInput: fontSizeRow.fieldInput,
            leadingEffectiveInput: effectiveRow.fieldInput,
            leadingPercentInput: percentRow.fieldInput,
            leadingAutoButton: leadingAutoButton
        };
    }

    /**
     * 「自動カーニング」パネルを作る
     * @param {Group} parentGroup - 追加先のグループ
     * @param {Array<{id: string, label: Object, tooltip: Object}>} autoKernOptions - 選択肢
     * @returns {{kernRadios: RadioButton[]}} 作成したラジオ
     */
    function buildAutoKernPanel(parentGroup, autoKernOptions) {
        var autoKernPanel = parentGroup.add("panel", undefined, getLabel(LABELS.panel.autoKern));
        setupPanel(autoKernPanel, INNER_PANEL_SPACING);
        autoKernPanel.alignChildren = ["left", "top"];
        autoKernPanel.helpTip = getLabel(LABELS.tooltip.autoKern);

        var kernRadios = [];
        for (var i = 0; i < autoKernOptions.length; i++) {
            var kernRadio = autoKernPanel.add("radiobutton", undefined, getLabel(autoKernOptions[i].label));
            kernRadio.helpTip = getLabel(autoKernOptions[i].tooltip);
            kernRadio.value = false;
            kernRadio.index = i;
            kernRadios.push(kernRadio);
        }
        return { kernRadios: kernRadios };
    }

    /**
     * 「項目名＋入力欄（＋単位）」の行と、その下のスライダーを追加する
     * @param {Panel} parentPanel - 追加先のパネル
     * @param {Object} labelEntry - 項目名のラベル定義
     * @param {Object} tooltipEntry - 入力欄の tooltip
     * @param {Object} sliderTooltipEntry - スライダーの tooltip
     * @param {string|null} unitText - 単位の表示（無ければ null）
     * @param {number} minValue - 最小値
     * @param {number} maxValue - 最大値
     * @returns {{valueInput: EditText, slider: Slider}} 作成した入力欄とスライダー
     */
    function addSliderField(parentPanel, labelEntry, tooltipEntry, sliderTooltipEntry, unitText, minValue, maxValue) {
        var fieldRow = parentPanel.add("group");
        setupGroup(fieldRow, "row");
        fieldRow.add("statictext", undefined, labelText(labelEntry));
        var valueInput = addStepperEditText(fieldRow, "0", true);
        valueInput.characters = SPACING_FIELD_CHARS;
        valueInput.helpTip = getLabel(tooltipEntry);
        if (unitText) fieldRow.add("statictext", undefined, unitText);
        var slider = parentPanel.add("slider", undefined, 0, minValue, maxValue);
        slider.helpTip = getLabel(sliderTooltipEntry);
        return { valueInput: valueInput, slider: slider };
    }

    /**
     * 「字間調整」（プロポーショナルメトリクス・文字ツメ・トラッキング）パネルを作る
     * @param {Group} parentGroup - 追加先のグループ
     * @returns {{tsumeInput: EditText, tsumeSlider: Slider, trackingInput: EditText, trackingSlider: Slider, propMetricsCheckbox: Checkbox}} 作成したコントロール
     */
    function buildSpacingPanel(parentGroup) {
        var spacingPanel = parentGroup.add("panel", undefined, getLabel(LABELS.panel.spacingAdjust));
        setupPanel(spacingPanel, INNER_PANEL_SPACING);

        /* プロポーショナルメトリクス（自動カーニングの「メトリクス」に連動する現在ロジックを可視化）
           Proportional metrics (surfaces the current logic tied to the "Metrics" kerning option) */
        var propMetricsRow = spacingPanel.add("group");
        setupGroup(propMetricsRow, "row");
        propMetricsRow.margins = PROP_METRICS_MARGINS;
        var propMetricsCheckbox = propMetricsRow.add("checkbox", undefined, getLabel(LABELS.checkbox.propMetrics));
        propMetricsCheckbox.helpTip = getLabel(LABELS.tooltip.proportionalMetrics);

        var tsumeField = addSliderField(spacingPanel, LABELS.fieldLabel.tsume, LABELS.tooltip.tsume, LABELS.tooltip.tsumeSlider, "%", TSUME_MIN, TSUME_MAX);

        /* 文字ツメとトラッキングの間に少し余白 / A little gap between Tsume and Tracking */
        var spacingGap = spacingPanel.add("group");
        spacingGap.preferredSize.height = 1;

        var trackingField = addSliderField(spacingPanel, LABELS.fieldLabel.tracking, LABELS.tooltip.tracking, LABELS.tooltip.trackingSlider, null, TRACKING_MIN, TRACKING_MAX);

        return {
            tsumeInput: tsumeField.valueInput,
            tsumeSlider: tsumeField.slider,
            trackingInput: trackingField.valueInput,
            trackingSlider: trackingField.slider,
            propMetricsCheckbox: propMetricsCheckbox
        };
    }

    /**
     * パレットを組み立てて参照を返す（イベントは未接続）
     * @param {Array<{id: string, label: Object, tooltip: Object}>} autoKernOptions - 自動カーニングの選択肢
     * @returns {Object} パレットとコントロールの参照
     */
    function createPaletteUI(autoKernOptions) {
        var palette = new Window("palette", getLabel(LABELS.dialog.title));
        setupWindow(palette);

        var textUnit = getUnitInfo("text/units");

        /* 1カラム：フォントサイズと行送り／自動カーニング／字間調整を縦に並べる
           Single column: font size & leading / auto-kerning / letter spacing, stacked vertically */
        var mainColumn = palette.add("group");
        mainColumn.orientation = "column";
        mainColumn.alignChildren = ["fill", "top"];
        mainColumn.spacing = MAIN_COLUMN_SPACING;

        var leadingControls = buildLeadingPanel(mainColumn, textUnit);
        var autoKernControls = buildAutoKernPanel(mainColumn, autoKernOptions);
        var spacingControls = buildSpacingPanel(mainColumn);

        /* フッター（左＝お知らせ、右＝再読み込み）/ Footer: notice on the left, reload on the right */
        var footerGroup = palette.add("group");
        footerGroup.orientation = "row";
        footerGroup.alignment = "fill";
        var footerStatusText = footerGroup.add("statictext", undefined, "");
        footerStatusText.alignment = ["fill", "center"];
        var reloadButton = footerGroup.add("button", undefined, getLabel(LABELS.button.reload));
        reloadButton.alignment = ["right", "center"];
        reloadButton.helpTip = getLabel(LABELS.tooltip.reload);

        return {
            palette: palette,
            textUnit: textUnit,
            fontSizeInput: leadingControls.fontSizeInput,
            leadingEffectiveInput: leadingControls.leadingEffectiveInput,
            leadingPercentInput: leadingControls.leadingPercentInput,
            leadingAutoButton: leadingControls.leadingAutoButton,
            kernRadios: autoKernControls.kernRadios,
            tsumeInput: spacingControls.tsumeInput,
            tsumeSlider: spacingControls.tsumeSlider,
            trackingInput: spacingControls.trackingInput,
            trackingSlider: spacingControls.trackingSlider,
            propMetricsCheckbox: spacingControls.propMetricsCheckbox,
            footerStatusText: footerStatusText,
            reloadButton: reloadButton
        };
    }

    // =========================================
    // 状態の反映 / Reflecting the selection state
    // =========================================

    /**
     * "count|fontSizePt|autoAmount|kernId|tsume|tracking|propMetrics|leadingPt|stepToken" を分解する
     * @param {string} encodedState - getState の戻り値（readState() の値と、値を読んだ選択の番号）
     * @returns {{count: number, fontSizePt: number, autoAmount: number, kernId: string, tsume: number, tracking: number, propMetrics: boolean, leadingPt: number, stepToken: number}} 分解した値（stepToken が読めなければ -1）
     */
    function parseState(encodedState) {
        var stateFields = String(encodedState || "").split("|");

        /**
         * 数値に変換する（変換できなければ NaN）
         * @param {string} fieldText - 変換する文字列
         * @returns {number} 数値
         */
        function toNumber(fieldText) { var parsed = parseFloat(fieldText); return isNaN(parsed) ? NaN : parsed; }
        return {
            count: parseInt(stateFields[0], 10) || 0,
            fontSizePt: toNumber(stateFields[1]),
            autoAmount: toNumber(stateFields[2]),
            kernId: stateFields[3] || "",
            tsume: toNumber(stateFields[4]),
            tracking: toNumber(stateFields[5]),
            propMetrics: parseInt(stateFields[6], 10) === 1,
            leadingPt: toNumber(stateFields[7]),
            stepToken: isNaN(parseInt(stateFields[8], 10)) ? -1 : parseInt(stateFields[8], 10)
        };
    }

    /**
     * 方式 ID が一致するラジオを選択する
     * @param {RadioButton[]} kernRadios - 自動カーニングのラジオ
     * @param {Array<{id: string}>} autoKernOptions - 選択肢
     * @param {string} targetId - 選択する方式 ID
     * @returns {void}
     */
    function selectKernById(kernRadios, autoKernOptions, targetId) {
        for (var i = 0; i < autoKernOptions.length; i++) {
            if (autoKernOptions[i].id === targetId) { selectExclusiveRadio(kernRadios, i); return; }
        }
    }

    // =========================================
    // イベント接続 / Wire palette events
    // =========================================

    /**
     * 適用要求をメインエンジンへ順に送るキューを作る
     * BridgeTalk は非同期なので、実行中に来た要求はアクションごとに最新の1件を保持し、完了後に来た順に投げ直す。
     * ∧∨・↑↓の増減の中で呼ばれた要求には、欄の値を読んだ選択の番号（stepGuard.token）を添える
     * @param {{token: number, isStepping: boolean, onStale: Function, onApplied: Function}} stepGuard - 増減の照合の状態
     * @returns {Function} runApply(actionId, params, onDone)
     */
    function createApplyQueue(stepGuard) {
        var workerBusy = false;
        /* 保留中の要求（アクションごとに最新の1件。古い順）/ Pending requests: the latest per action, oldest first */
        var pendingApplies = [];

        /**
         * 適用の失敗を alert で知らせる
         * @param {string} actionId - 失敗したアクション名
         * @param {string} payload - エラーの内容
         * @returns {void}
         */
        function showWorkerError(actionId, payload) {
            /* 一部だけ失敗したときは "PART:<失敗>/<全体>" / "PART:<failed>/<total>" when only some failed */
            var partMatch = /^PART:(\d+)\/(\d+)$/.exec(String(payload));
            if (partMatch) {
                alert("⚠ " + getLabel(LABELS.alert.partialApply, { failed: partMatch[1], total: partMatch[2] }) + " [" + actionId + "]");
                return;
            }
            var detail = payload ? (": " + String(payload)) : "";
            alert("⚠ " + getLabel(LABELS.alert.applyError) + " [" + actionId + "]" + detail);
        }

        /**
         * メインエンジンへ委譲し、完了後に保留中の要求があれば続けて送る
         * @param {string} actionId - dispatchAction() に渡すアクション名
         * @param {Object|null} params - パラメータ
         * @param {Function} [onDone] - 完了時に呼ぶ関数
         * @returns {void}
         */
        function sendApply(actionId, params, onDone) {
            workerBusy = true;
            runWorker(actionId, params, function (status, payload) {
                workerBusy = false;
                if (status === "error") showWorkerError(actionId, payload);
                if (status === "ok") stepGuard.onApplied();
                if (onDone) onDone(status, payload);
                if (status === "stale") {
                    /* 同じ古い値からの増減は送らない / drop pending steps computed from the same stale values */
                    var keptApplies = [];
                    for (var i = 0; i < pendingApplies.length; i++) {
                        var pendingParams = pendingApplies[i].params;
                        if (pendingParams && params && pendingParams.stepToken !== undefined && pendingParams.stepToken === params.stepToken) continue;
                        keptApplies.push(pendingApplies[i]);
                    }
                    pendingApplies = keptApplies;
                    stepGuard.onStale();
                }
                /* onDone が次の要求を送ったときは、保留分はその完了後に送る / When onDone already sent a request, pending ones follow it */
                if (workerBusy) return;
                var nextApply = pendingApplies.shift();
                if (nextApply) sendApply(nextApply.actionId, nextApply.params, nextApply.onDone);
            });
        }

        return function runApply(actionId, params, onDone) {
            /* 増減は、欄の値を読んだ選択の番号を要求の時点で添える / a step carries the token of the selection its field values came from */
            if (stepGuard.isStepping) {
                params = params || {};
                params.stepToken = stepGuard.token;
            }
            if (workerBusy) {
                /* 同じアクションの古い要求は外し、最新を末尾に置く / Replace an older request for the same action and queue the latest last */
                for (var i = pendingApplies.length - 1; i >= 0; i--) {
                    if (pendingApplies[i].actionId === actionId) pendingApplies.splice(i, 1);
                }
                pendingApplies.push({ actionId: actionId, params: params, onDone: onDone });
                return;
            }
            sendApply(actionId, params, onDone);
        };
    }

    /**
     * 自動カーニングとプロポーショナルメトリクスのイベントを接続する
     * @param {Object} paletteControls - createPaletteUI() の結果
     * @param {Array<{id: string}>} autoKernOptions - 選択肢
     * @param {Function} runApply - 適用キュー
     * @returns {void}
     */
    function bindKerningEvents(paletteControls, autoKernOptions, runApply) {
        for (var i = 0; i < paletteControls.kernRadios.length; i++) {
            paletteControls.kernRadios[i].onClick = function () {
                var methodId = autoKernOptions[this.index].id;
                runApply("apply", { method: methodId });
                /* 現在ロジック：メトリクスのときだけプロポーショナルメトリクスON / Current logic: only "metrics" turns it on */
                paletteControls.propMetricsCheckbox.value = (methodId === "metrics");
            };
        }

        /* プロポーショナルメトリクス：チェックで独立して適用（段落単位）/ Proportional metrics: apply independently on toggle */
        paletteControls.propMetricsCheckbox.onClick = function () {
            runApply("applyPropMetrics", { propMetrics: this.value });
        };
    }

    /**
     * スライダー＋入力欄の組を、範囲内に丸めて適用するよう接続する（Shift 併用で 10 刻み）
     * @param {Slider} slider - スライダー
     * @param {EditText} valueInput - 入力欄
     * @param {number} minValue - 最小値
     * @param {number} maxValue - 最大値
     * @param {Function} applyValue - 確定した値を適用する関数
     * @returns {void}
     */
    function bindSliderField(slider, valueInput, minValue, maxValue, applyValue) {
        bindSliderToInput(slider, valueInput, applyValue);
        var applyFromInput = makeClampedInputHandler(valueInput, slider, minValue, maxValue, applyValue);
        valueInput.onChange = applyFromInput;
        /* ∧∨・↑↓はスライダーと同じ範囲で止め、スライダーも追従させて適用する / steppers follow the slider range and move it too */
        valueInput.stepOptions.min = minValue;
        valueInput.stepOptions.max = maxValue;
        valueInput.stepOptions.onStep = applyFromInput;
    }

    /**
     * 文字ツメとトラッキングのイベントを接続する
     * @param {Object} paletteControls - createPaletteUI() の結果
     * @param {Function} runApply - 適用キュー
     * @returns {void}
     */
    function bindSpacingEvents(paletteControls, runApply) {
        bindSliderField(paletteControls.tsumeSlider, paletteControls.tsumeInput, TSUME_MIN, TSUME_MAX, function (tsumeValue) {
            runApply("applyTsume", { value: tsumeValue });
        });
        bindSliderField(paletteControls.trackingSlider, paletteControls.trackingInput, TRACKING_MIN, TRACKING_MAX, function (trackingValue) {
            runApply("applyTracking", { tracking: trackingValue });
        });
    }

    /**
     * フォントサイズと行送りのイベントを接続する
     * @param {Object} paletteControls - createPaletteUI() の結果
     * @param {Function} runApply - 適用キュー
     * @returns {void}
     */
    function bindLeadingEvents(paletteControls, runApply) {
        var textUnit = paletteControls.textUnit;

        /**
         * 行送り（%）欄の値を返す（自動行送り量）
         * @returns {number} 百分率（数値でなければ NaN）
         */
        function currentLeadingPercent() {
            return parseFloat(paletteControls.leadingPercentInput.text);
        }
        /**
         * 実質の行送り（フォントサイズ×%）の表示を更新する
         * @returns {void}
         */
        function updateLeadingEffective() {
            var fontSize = parseFloat(paletteControls.fontSizeInput.text);
            var percent = currentLeadingPercent();
            if (isNaN(fontSize) || isNaN(percent)) { paletteControls.leadingEffectiveInput.text = ""; return; }
            paletteControls.leadingEffectiveInput.text = String(Math.round(fontSize * percent / 100 * 10) / 10);
        }
        /**
         * 行送り（自動行送り量 %）を適用する。行送りの基準は変更しない
         * @returns {void}
         */
        function applyLeading() {
            var percent = currentLeadingPercent();
            if (isNaN(percent)) return;
            runApply("applyLeading", { percent: percent });
        }

        /**
         * フォントサイズ欄の値を適用し、実質の行送りの表示も更新する。
         * 行送りは自動行送りなのでサイズに追従する（再適用は不要）
         * @returns {void}
         */
        function applyFontSizeFromInput() {
            var inputValue = parseFloat(paletteControls.fontSizeInput.text);
            if (!isNaN(inputValue)) runApply("applyFontSize", { sizePt: unitToPt(inputValue, textUnit) });
            updateLeadingEffective();
        }
        paletteControls.fontSizeInput.onChange = applyFontSizeFromInput;
        paletteControls.fontSizeInput.onChanging = function () { updateLeadingEffective(); };
        bindOneDecimalStepper(paletteControls.fontSizeInput, FONT_SIZE_STEP_MIN, applyFontSizeFromInput);

        /**
         * 行送り（%）欄の値で実質の表示を更新して適用する
         * @returns {void}
         */
        function applyLeadingFromPercent() {
            updateLeadingEffective();
            applyLeading();
        }
        paletteControls.leadingPercentInput.onChange = applyLeadingFromPercent;
        paletteControls.leadingPercentInput.onChanging = function () { updateLeadingEffective(); };
        bindOneDecimalStepper(paletteControls.leadingPercentInput, 0, applyLeadingFromPercent);

        /**
         * 実質の行送り欄の値から % を逆算して適用する
         * @returns {void}
         */
        function applyLeadingFromEffective() {
            var effectiveLeading = parseFloat(paletteControls.leadingEffectiveInput.text);
            var fontSize = parseFloat(paletteControls.fontSizeInput.text);
            if (isNaN(effectiveLeading) || isNaN(fontSize) || fontSize <= 0) return;
            var percent = Math.round((effectiveLeading / fontSize) * 100 * 10) / 10;
            paletteControls.leadingPercentInput.text = String(percent);
            applyLeading();
        }
        paletteControls.leadingEffectiveInput.onChange = applyLeadingFromEffective;
        bindOneDecimalStepper(paletteControls.leadingEffectiveInput, 0, applyLeadingFromEffective);

        /* 自動計算のアイコン：現在の行送り（絶対値）から % を逆算して行送り（%）へ反映し適用
           Auto-calc button: back-calculate the % from the current (absolute) leading, set Leading (%), and apply */
        paletteControls.leadingAutoButton.onClick = function () {
            /* 適用キューを通し、保留中の適用のあとで読む（失敗はキューが知らせる）/ Go through the apply queue so it reads after pending applies; the queue reports failures */
            runApply("getLeadingAbs", null, function (status, payload) {
                if (status !== "ok") return;
                var leadingParts = String(payload).split("|");
                var leadingPt = parseFloat(leadingParts[0]);
                var sizePt = parseFloat(leadingParts[1]);
                if (isNaN(leadingPt) || isNaN(sizePt) || sizePt <= 0) return;
                var percent = Math.round((leadingPt / sizePt) * 100 * 10) / 10;
                paletteControls.leadingPercentInput.text = String(percent);
                updateLeadingEffective();
                applyLeading();
            });
        };
    }

    /**
     * 選択状態を読み取って UI に反映する関数を作る（反映したら、値を読んだ選択の番号を stepGuard に控える）
     * @param {Object} paletteControls - createPaletteUI() の結果
     * @param {Array<{id: string}>} autoKernOptions - 選択肢
     * @param {{token: number}} stepGuard - 増減の照合の状態
     * @returns {Function} refreshState()
     */
    function makeStateRefresher(paletteControls, autoKernOptions, stepGuard) {
        var textUnit = paletteControls.textUnit;
        return function refreshState() {
            runWorker("getState", null, function (status, payload) {
                if (status !== "ok") return;
                var selectionState = parseState(payload);
                if (selectionState.count <= 0) return;
                /* フォントサイズ / Font size */
                paletteControls.fontSizeInput.text = isNaN(selectionState.fontSizePt) ? "" : String(Math.round(ptToUnit(selectionState.fontSizePt, textUnit) * 10) / 10);
                /* 行送り%：自動行送り量% を % 欄に反映（実質欄は下で現在値に上書きするので計算表示は使わない）
                   Leading %: reflect the auto-leading amount % (the effective field is overwritten by the actual value below) */
                paletteControls.leadingPercentInput.text = isNaN(selectionState.autoAmount) ? "" : String(Math.round(selectionState.autoAmount * 10) / 10);
                /* 行送り：選択の現在値（絶対値 pt）をそのまま表示（サイズ×% の計算値ではない）
                   Leading: show the selection's actual current value (absolute pt), not the size × % computation */
                paletteControls.leadingEffectiveInput.text = isNaN(selectionState.leadingPt) ? "" : String(Math.round(ptToUnit(selectionState.leadingPt, textUnit) * 10) / 10);
                /* 自動カーニング / Auto kerning */
                if (selectionState.kernId) selectKernById(paletteControls.kernRadios, autoKernOptions, selectionState.kernId);
                /* 文字ツメ / Tsume */
                if (!isNaN(selectionState.tsume)) reflectSliderValue(paletteControls.tsumeSlider, paletteControls.tsumeInput, Math.round(selectionState.tsume));
                /* トラッキング / Tracking */
                if (!isNaN(selectionState.tracking)) reflectSliderValue(paletteControls.trackingSlider, paletteControls.trackingInput, Math.round(selectionState.tracking));
                /* プロポーショナルメトリクス / Proportional metrics */
                paletteControls.propMetricsCheckbox.value = !!selectionState.propMetrics;
                /* 欄の値を読んだ選択の番号。∧∨・↑↓の増減に添える / token of the selection the fields now show; steps send it back */
                stepGuard.token = selectionState.stepToken;
            });
        };
    }

    /**
     * 増減の前の欄が空か、数値として読めなかったか（ステップボタンの増減は、そのとき0から数える）
     * @param {EditText} numberInput - addStepperEditText() で作った入力欄
     * @returns {boolean} 空・読めなかったなら true
     */
    function wasBlankBeforeStep(numberInput) {
        var beforeText = numberInput.textBeforeStep;
        if (typeof beforeText !== "string") return false;
        var stepUnit = numberInput.stepOptions ? numberInput.stepOptions.unit : undefined;
        return isNaN(evaluateArithmetic(beforeText, stepUnit)) && isNaN(parseFloat(beforeText));
    }

    /**
     * ∧∨・↑↓で増減したときの適用に、欄の値を読んだ選択の番号を添えるよう印を付ける（各欄の onStep を包む）。
     * 空欄からの増減は適用しない
     * イベント接続で onStep を入れたあとに呼ぶ
     * @param {EditText[]} numberInputs - 対象の入力欄
     * @param {{isStepping: boolean}} stepGuard - 増減の照合の状態
     * @returns {void}
     */
    function markStepApplies(numberInputs, stepGuard) {
        for (var i = 0; i < numberInputs.length; i++) {
            (function (numberInput) {
                var innerOnStep = numberInput.stepOptions.onStep;
                if (!innerOnStep) return;
                numberInput.stepOptions.onStep = function (steppedInput) {
                    /* 空欄（値がそろっていない・未読み込み）からの増減は0から数えた値になるので、欄を戻して適用しない /
                       A step from a blank field counts from 0, so restore the field and apply nothing */
                    if (wasBlankBeforeStep(steppedInput)) {
                        steppedInput.text = steppedInput.textBeforeStep;
                        return;
                    }
                    stepGuard.isStepping = true;
                    try { innerOnStep(steppedInput); } finally { stepGuard.isStepping = false; }
                };
            })(numberInputs[i]);
        }
    }

    /**
     * パレットのイベントをすべて接続する
     * @param {Object} paletteControls - createPaletteUI() の結果
     * @param {Array<{id: string}>} autoKernOptions - 選択肢
     * @returns {{refreshState: Function}} 選択状態を反映する関数
     */
    function bindPaletteEvents(paletteControls, autoKernOptions) {
        /* 増減の照合：token は欄の値を読んだ選択の番号（-1 はまだ読んでいない）/ Step guard: token of the selection the field values came from (-1 = none yet) */
        var stepGuard = { token: -1, isStepping: false, onStale: function () { }, onApplied: function () { } };
        var runApply = createApplyQueue(stepGuard);
        bindKerningEvents(paletteControls, autoKernOptions, runApply);
        bindSpacingEvents(paletteControls, runApply);
        bindLeadingEvents(paletteControls, runApply);
        markStepApplies([
            paletteControls.fontSizeInput, paletteControls.leadingPercentInput, paletteControls.leadingEffectiveInput,
            paletteControls.tsumeInput, paletteControls.trackingInput
        ], stepGuard);

        var refreshState = makeStateRefresher(paletteControls, autoKernOptions, stepGuard);

        /* 値を読んだあとに選択が変わっていた増減は適用されないので、値を読み直して知らせる
           A step whose selection changed after its values were read is not applied: reload the values and say so */
        stepGuard.onStale = function () {
            paletteControls.footerStatusText.text = getLabel(LABELS.status.stepReloaded);
            refreshState();
        };
        stepGuard.onApplied = function () { paletteControls.footerStatusText.text = ""; };

        /* パレット表示・フォーカス復帰のたびに選択状況を反映 / Reflect the selection on show and on regaining focus */
        paletteControls.palette.onShow = function () { refreshState(); };
        paletteControls.palette.onActivate = function () { refreshState(); };

        /* 再読み込み：選択中のテキストの現在値を読み直して UI に反映 / Reload: re-read the selection's current values into the UI */
        paletteControls.reloadButton.onClick = function () { paletteControls.footerStatusText.text = ""; refreshState(); };

        /* Esc でパレットを閉じる / Close the palette on Esc */
        paletteControls.palette.addEventListener("keydown", function (event) {
            if (event.keyName === "Escape") paletteControls.palette.close();
        });

        return { refreshState: refreshState };
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /* 常駐エンジンに保持するパレット参照のキー / Global key holding the persistent palette instance */
    var PALETTE_GLOBAL_KEY = "__typeBasicsPanelInstance";

    /**
     * パレットを開く（開いていれば前面に出す）
     * @returns {void}
     */
    function main() {
        /* 二重起動防止：既に開いているパレットがあれば新規作成せず前面に出して終了
           Prevent double launch: if a palette is already open, bring it to the front and exit */
        var existingPalette = $.global[PALETTE_GLOBAL_KEY];
        if (existingPalette) {
            try {
                existingPalette.show();
                existingPalette.active = true;
                return;
            } catch (e) {
                /* 参照が無効（既に破棄済み）なら作り直す / Stale reference: fall through and rebuild */
                $.global[PALETTE_GLOBAL_KEY] = null;
            }
        }

        var autoKernOptions = createAutoKernOptions();
        var paletteControls = createPaletteUI(autoKernOptions);
        bindPaletteEvents(paletteControls, autoKernOptions);

        /* パレット参照を常駐エンジンに保持し、閉じたら解放 / Keep the instance on the resident engine; clear it on close */
        $.global[PALETTE_GLOBAL_KEY] = paletteControls.palette;
        paletteControls.palette.onClose = function () {
            $.global[PALETTE_GLOBAL_KEY] = null;
        };

        addVersionFooter(paletteControls.palette);
        paletteControls.palette.show();
    }

    main();

})();
