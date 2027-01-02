#target illustrator
#targetengine "SwwwitchPalettes"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.SelectionInspectorPalette
Meta-Default-language=ja
Name=テキスト数・アンカー数・リンク切れを点検
Name[en]=Inspect text, anchor and missing-link counts
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.8.1
Release-Date=2025-08-06
Tags=misc,その他
X-com.swwwitch-Script-Name=SelectionInspectorPalette
X-com.swwwitch-Updated=2027-01-02
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SelectionInspectorPalette.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SelectionInspectorPalette.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/nefcb1ce828ce
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/SelectionInspectorPalette.jsx
Description-BEGIN
[ja]
選択中またはドキュメント全体のオブジェクトを集計し、2カラムの常駐パレットで表示します。
テキスト・配置画像・透明・グループ・パス・ガイドの内訳を確認でき、選択オブジェクトのメモの閲覧・編集にも対応します。
[en]
Tallies the objects in the selection, or in the whole document, and shows them in a two-column persistent palette.
It breaks down text, placed images, transparency, groups, paths and guides, and can view and edit the note on the selected object.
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
    "Version": "1.8.1",
    "Name": "テキスト数・アンカー数・リンク切れを点検",
    "X-com.swwwitch-Script-Name": "SelectionInspectorPalette",
    "X-com.swwwitch-Updated": "2027-01-02",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SelectionInspectorPalette.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SelectionInspectorPalette.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/nefcb1ce828ce",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/SelectionInspectorPalette.jsx"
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

    var LABEL_WIDTH_LEFT = { ja: 88, en: 125 };    /* 左カラムの項目名の幅（言語別）/ Label width, left column */
    var LABEL_WIDTH_RIGHT = { ja: 126, en: 150 };  /* 右カラムの項目名の幅（言語別）/ Label width, right column */
    var VALUE_WIDTH_LEFT = 103;               /* 左カラムの値の幅（「12345 / 12345」が入る）/ Value width, left column */
    var VALUE_WIDTH_RIGHT = 120;              /* 右カラムの値の幅（「123456 / 123456」が入る）/ Value width, right column */
    var VIEW_MARGINS = [0, 15, 0, 10];        /* 表示切り替え（情報／メモ）の各ビューの余白 / Margins of the Info / Notes views */
    var MEMO_PREVIEW_SIZE = [160, 50];        /* 情報タブのメモ表示の寸法 / Note preview size on the Info tab */
    var MEMO_FIELD_SIZE = [340, 44];          /* メモタブの入力欄の寸法 / Note field size on the Notes tab */
    var MEMO_VISIBLE_ROWS = 10;               /* メモタブに一度に見せる入力欄の数（超えた分はスクロール。情報タブより高くしない）/ Note fields shown at once; the rest scroll. Keep it no taller than the Info tab */
    var MEMO_ROW_SPACING = 10;                /* メモタブの入力欄の間隔 / Gap between note fields */
    var MEMO_SCROLLBAR_WIDTH = 16;            /* メモタブのスクロールバーの幅 / Scroll bar width on the Notes tab */
    var PALETTE_OPACITY = 0.97;               /* パレットの不透明度 / Palette opacity */
    var BRIDGE_TIMEOUT_SECONDS = 300;         /* 集計の応答を待つ秒数（大きなドキュメント向け）/ Seconds to wait for the count, for large documents */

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

    // キーボードショートカット（再利用パーツ） / Keyboard shortcuts (reusable)

    /* 入力中はショートカットを止めるコントロールの種類 / Control types that swallow keys while focused */
    var KEY_SHORTCUT_TYPING_TYPES = { edittext: true, dropdownlist: true, listbox: true };

    /* 修飾キーの並び順（キーの表記をそろえる）/ Canonical order of modifiers in a key spec */
    var KEY_SHORTCUT_MODIFIERS = ["SHIFT", "ALT", "CMD"];

    /* 修飾キーの別名 / Aliases accepted for the modifiers */
    var KEY_SHORTCUT_MODIFIER_ALIASES = {
        SHIFT: "SHIFT",
        ALT: "ALT", OPTION: "ALT", OPT: "ALT",
        CMD: "CMD", COMMAND: "CMD", META: "CMD", CTRL: "CMD", CONTROL: "CMD"
    };

    /**
     * キーの指定（"Shift+R" など）を、照合用の表記（"SHIFT+R"）にそろえる
     * @param {string} keySpec - キーの指定。修飾キーは "Shift+" / "Alt+" / "Cmd+" を前に付ける
     * @returns {string} 照合用の表記（大文字、修飾キーは SHIFT → ALT → CMD の順）
     */
    function normalizeKeyShortcutSpec(keySpec) {
        var specParts = String(keySpec).split("+");
        var baseKey = specParts.pop().toUpperCase();
        var modifierFlags = {};
        for (var i = 0; i < specParts.length; i++) {
            var modifierName = KEY_SHORTCUT_MODIFIER_ALIASES[specParts[i].toUpperCase()];
            if (modifierName) modifierFlags[modifierName] = true;
        }
        return buildKeyShortcutSpec(modifierFlags, baseKey);
    }

    /**
     * 修飾キーの状態とキー名から照合用の表記を組み立てる
     * @param {Object} modifierFlags - { SHIFT: true, ALT: true, CMD: true } のうち押されているもの
     * @param {string} baseKey - 大文字のキー名
     * @returns {string} 照合用の表記
     */
    function buildKeyShortcutSpec(modifierFlags, baseKey) {
        var specText = "";
        for (var i = 0; i < KEY_SHORTCUT_MODIFIERS.length; i++) {
            if (modifierFlags[KEY_SHORTCUT_MODIFIERS[i]]) specText += KEY_SHORTCUT_MODIFIERS[i] + "+";
        }
        return specText + baseKey;
    }

    /**
     * keydown イベントから照合用の表記を作る。修飾キーはイベントと keyboardState の両方を見る
     * @param {Object} keyEvent - keydown イベント
     * @returns {string} 照合用の表記。キー名が無いときは空文字
     */
    function readKeyShortcutSpec(keyEvent) {
        if (!keyEvent || !keyEvent.keyName) return "";
        var keyboardState = {};
        try { keyboardState = ScriptUI.environment.keyboardState; } catch (e) { }
        var modifierFlags = {
            SHIFT: !!(keyEvent.shiftKey || keyboardState.shiftKey),
            ALT: !!(keyEvent.altKey || keyboardState.altKey),
            CMD: !!(keyEvent.metaKey || keyEvent.ctrlKey || keyboardState.metaKey || keyboardState.ctrlKey)
        };
        return buildKeyShortcutSpec(modifierFlags, String(keyEvent.keyName).toUpperCase());
    }

    /**
     * コントロールが押せる状態か（自分と親がすべて有効で表示中か）を返す
     * @param {Object} control - コントロール
     * @returns {boolean} 押せるなら true
     */
    function isKeyShortcutControlUsable(control) {
        for (var node = control; node; node = node.parent) {
            if (node.enabled === false) return false;
            /* モーダルのダイアログは表示中も visible が false なので、ウィンドウ自体の visible は見ない
               A modal dialog reports visible=false even while shown, so ignore it on the window itself */
            var isWindow = node.type === "dialog" || node.type === "palette" || node.type === "window";
            if (!isWindow && node.visible === false) return false;
        }
        return true;
    }

    /**
     * キーを受けたコントロールが、文字を入力する欄か
     * @param {Object} focusedControl - イベントの発生元
     * @param {Object[]} numericFields - 数値だけの欄（ショートカットを効かせる）
     * @returns {boolean} 入力中としてショートカットを止めるなら true
     */
    function isKeyShortcutTypingTarget(focusedControl, numericFields) {
        if (!focusedControl || !KEY_SHORTCUT_TYPING_TYPES[focusedControl.type]) return false;
        for (var i = 0; i < numericFields.length; i++) {
            if (numericFields[i] === focusedControl) return false;
        }
        return true;
    }

    /**
     * コントロールをクリックしたときと同じ動作をする
     * ラジオは同じ親のラジオを外して選び、チェックボックスは反転してから onClick を呼ぶ
     * @param {Object} control - ラジオボタン・チェックボックス・ボタンなど
     * @returns {void}
     */
    function pressKeyShortcutControl(control) {
        if (control.type === "radiobutton") {
            /* 同じ親の直下だけが排他になるので、クリックと同じく兄弟を外す / Clear siblings like a click would */
            var siblings = control.parent ? control.parent.children : [];
            for (var i = 0; i < siblings.length; i++) {
                if (siblings[i] !== control && siblings[i].type === "radiobutton") siblings[i].value = false;
            }
            control.value = true;
        } else if (control.type === "checkbox") {
            control.value = !control.value;
        }
        if (typeof control.onClick === "function") {
            control.onClick.call(control);
        } else if (control.type === "button" && typeof control.notify === "function") {
            /* onClick の無い OK・キャンセルは notify で既定の動作（閉じる）を起こす / Let default buttons close the dialog */
            control.notify("onClick");
        }
    }

    /**
     * 1つのショートカットを実行する
     * @param {Object|Function} shortcutTarget - コントロール、または関数
     * @param {Object} keyEvent - keydown イベント
     * @returns {boolean} キーを使ったなら true（false なら文字をそのまま通す）
     */
    function runKeyShortcutTarget(shortcutTarget, keyEvent) {
        var targetControl = shortcutTarget;
        if (typeof shortcutTarget === "function") {
            var runResult = shortcutTarget(keyEvent);
            if (runResult === false || runResult === null) return false;
            if (!runResult || typeof runResult !== "object" || !runResult.type) return true;
            targetControl = runResult;
        }
        /* 無効なコントロールのキーも使ったことにして、数値欄へ文字を入れない / Consume the key even when disabled */
        if (isKeyShortcutControlUsable(targetControl)) pressKeyShortcutControl(targetControl);
        return true;
    }

    /**
     * キーの指定に修飾キーの表示名を当てて、ツールチップ用の表記にする
     * @param {string} normalizedSpec - 照合用の表記（"SHIFT+R" など）
     * @returns {string} 表示用の表記（"Shift+R" など）
     */
    function formatKeyShortcutLabel(normalizedSpec) {
        var isMac = ($.os.indexOf("Mac") === 0);
        var displayNames = { SHIFT: "Shift", ALT: isMac ? "Option" : "Alt", CMD: isMac ? "Cmd" : "Ctrl" };
        var specParts = normalizedSpec.split("+");
        var baseKey = specParts.pop();
        var labelText = "";
        for (var i = 0; i < specParts.length; i++) labelText += displayNames[specParts[i]] + "+";
        if (baseKey.length > 1) baseKey = baseKey.charAt(0) + baseKey.substring(1).toLowerCase();
        return labelText + baseKey;
    }

    /**
     * コントロールのツールチップの末尾にキーを足す（すでに書いてあれば足さない）
     * @param {Object} control - コントロール
     * @param {string} normalizedSpec - 照合用の表記
     * @returns {void}
     */
    function appendKeyShortcutToTip(control, normalizedSpec) {
        var keyLabel = formatKeyShortcutLabel(normalizedSpec);
        var currentTip = control.helpTip ? String(control.helpTip) : "";
        if (currentTip.indexOf("（" + keyLabel) >= 0 || currentTip.indexOf("(" + keyLabel) >= 0) return;
        var keySuffix = (uiLang === "ja") ? "（" + keyLabel + "）" : " (" + keyLabel + ")";
        control.helpTip = currentTip ? currentTip + keySuffix : keyLabel;
    }

    /**
     * ダイアログ・パレットに文字キーのショートカットを付ける
     * @param {Window} targetWindow - キーを受けるダイアログ・パレット
     * @param {Object} shortcutMap - { "L": ラジオ, "Shift+R": ボタン, "G": 関数, "Escape": { target: 関数, inFields: true } }
     * @param {Object} [shortcutOptions] - numericFields（数値だけの欄の配列）/ afterKey（キーを使ったあとに呼ぶ関数）/ showInTip（ツールチップにキーを足す）
     * @returns {Object} 照合用の表記 → { target, inFields } の表（テスト・デバッグ用）
     */
    function addKeyShortcuts(targetWindow, shortcutMap, shortcutOptions) {
        var shortcutSettings = shortcutOptions || {};
        var numericFields = shortcutSettings.numericFields || [];
        var bindingTable = {};

        for (var keySpec in shortcutMap) {
            if (!shortcutMap.hasOwnProperty(keySpec)) continue;
            var mapEntry = shortcutMap[keySpec];
            if (!mapEntry) continue;
            var isWrapped = (typeof mapEntry === "object" && !mapEntry.type && mapEntry.target);
            var normalizedSpec = normalizeKeyShortcutSpec(keySpec);
            bindingTable[normalizedSpec] = {
                target: isWrapped ? mapEntry.target : mapEntry,
                inFields: !!(isWrapped && mapEntry.inFields)
            };
            var tipControl = bindingTable[normalizedSpec].target;
            if (shortcutSettings.showInTip && typeof tipControl === "object" && tipControl.type) {
                appendKeyShortcutToTip(tipControl, normalizedSpec);
            }
        }

        /* キャプチャで受けて、数値欄に文字が入る前に止める / Capture phase keeps the letter out of numeric fields */
        targetWindow.addEventListener("keydown", function (keyEvent) {
            var binding = bindingTable[readKeyShortcutSpec(keyEvent)];
            if (!binding) return;
            if (!binding.inFields && isKeyShortcutTypingTarget(keyEvent.target, numericFields)) return;
            if (!runKeyShortcutTarget(binding.target, keyEvent)) return;
            if (keyEvent.preventDefault) keyEvent.preventDefault();
            if (typeof shortcutSettings.afterKey === "function") shortcutSettings.afterKey(keyEvent);
        }, true);

        return bindingTable;
    }

    // キーボードショートカット（再利用パーツ）ここまで / End of the reusable keyboard shortcuts

    /* 日英ラベル定義（カテゴリ構造） / Japanese-English labels (categorized) */
    var LABELS = {
        dialog: {
            title: { ja: "選択／全体オブジェクトのカウント", en: "Selection / All Objects Count" }
        },
        report: {
            title: { ja: "Selection Inspector Report", en: "Selection Inspector Report" },
            document: { ja: "ドキュメント", en: "Document" },
            date: { ja: "日付", en: "Date" },
            valueNote: {
                ja: "※ 値は『選択 / 全体』の形式です（アートボードのみ全体）",
                en: "Note: values are formatted as 'Selection / All' (Artboards is All only)"
            }
        },
        panel: {
            basics: { ja: "基本", en: "Basics" },
            texts: { ja: "テキスト", en: "Text Frames" },
            charPara: { ja: "文字・段落", en: "Characters & Paragraphs" },
            images: { ja: "配置画像", en: "Images" },
            memo: { ja: "メモ", en: "Notes" },
            group: { ja: "グループ", en: "Groups" },
            transparency: { ja: "透明", en: "Transparency" },
            path: { ja: "パス", en: "Paths" },
            guide: { ja: "ガイド", en: "Guides" }
        },
        radio: {
            info: { ja: "情報", en: "Info" },
            memo: { ja: "メモ", en: "Notes" }
        },
        fieldLabel: {
            artboards: { ja: "アートボード", en: "Artboards" },
            objects: { ja: "オブジェクト", en: "Objects" },
            texts: { ja: "テキスト", en: "Text Frames" },
            pointText: { ja: "ポイント文字", en: "Point Type" },
            areaText: { ja: "エリア内文字", en: "Area Type" },
            pathText: { ja: "パス上文字", en: "Path Text" },
            chars: { ja: "文字数", en: "Characters" },
            paras: { ja: "段落数", en: "Paragraphs" },
            forcedBreaks: { ja: "強制改行", en: "Line Breaks" },
            linked: { ja: "リンク", en: "Linked Images" },
            embed: { ja: "埋め込み", en: "Embedded Images" },
            broken: { ja: "リンク切れ", en: "Broken Links" },
            group: { ja: "グループ", en: "Groups" },
            topGroup: { ja: "最上位のグループ", en: "Top-Level Groups" },
            clipGroup: { ja: "クリップグループ", en: "Clipping Groups" },
            opacityLt100: { ja: "不透明度<100", en: "Opacity < 100" },
            blendNotNormal: { ja: "描画モード≠通常", en: "Blend Mode != Normal" },
            pathCount: { ja: "パス", en: "Paths" },
            openPath: { ja: "オープンパス", en: "Open Paths" },
            closedPath: { ja: "クローズパス", en: "Closed Paths" },
            anchors: { ja: "アンカーポイント", en: "Anchor Points" },
            handles: { ja: "ハンドル", en: "Handles" },
            compoundPath: { ja: "複合パス", en: "Compound Paths" },
            compoundShape: { ja: "複合シェイプ", en: "Compound Shapes" },
            rulerGuides: { ja: "ルーラーガイド", en: "Ruler Guides" },
            artboardGuides: { ja: "アートボードガイド", en: "Artboard Guides" },
            otherGuides: { ja: "その他のガイド", en: "Other Guides" }
        },
        button: {
            refresh: { ja: "更新", en: "Refresh" },
            exportReport: { ja: "書き出し", en: "Export" },
            applyMemo: { ja: "適用", en: "Apply" }
        },
        memo: {
            multiple: {
                ja: "複数のメモがあります。\n「メモ」タブで確認",
                en: "Multiple notes found.\nSee the \"Notes\" tab."
            },
            none: { ja: "選択オブジェクトがありません", en: "No objects selected" }
        },
        status: {
            ready: { ja: "準備完了", en: "Ready" },
            noDoc: { ja: "ドキュメントが開かれていません", en: "No document open" },
            wholeDoc: { ja: "選択なし（全体を集計）", en: "No selection (counting all)" },
            selectedPrefix: { ja: "選択 ", en: "Selected " },
            selectedSuffix: { ja: " 件を集計", en: " object(s)" },
            timeout: { ja: "Illustrator から応答がありません", en: "No response from Illustrator" },
            busy: { ja: "処理中です", en: "Busy" },
            counting: { ja: "集計しています...", en: "Counting..." },
            error: { ja: "エラー", en: "Error" },
            memoApplied: { ja: "メモを適用しました", en: "Note applied" },
            memoStale: {
                ja: "選択が変わったので、メモを読み直しました（適用していません）",
                en: "The selection changed, so the notes were reloaded. Nothing was applied."
            },
            exportedPrefix: { ja: "書き出しました: ", en: "Exported: " },
            exportFailOpen: { ja: "ファイルを開けませんでした", en: "Failed to open the file" }
        },
        tooltip: {
            shortcut: { ja: "⌥I: 情報  ⌥M: メモ  ⌘R: 更新", en: "⌥I: Info  ⌥M: Notes  ⌘R: Refresh" },
            refresh: { ja: "選択内容を再集計（⌘R）", en: "Recount selection (Cmd+R)" },
            esc: { ja: "Esc で閉じる", en: "Press Esc to close" },
            exportReport: {
                ja: "集計結果をデスクトップにテキストファイル（count-ドキュメント名-日付.txt）で書き出します",
                en: "Writes the tallies to a text file on the desktop (count-<document>-<date>.txt)"
            },
            applyMemo: {
                ja: "この欄の内容を、対応するオブジェクトのメモに設定します（上から、同じ高さなら左から順）",
                en: "Sets this text as the note of the matching object (ordered top to bottom, then left to right)"
            },
            statValue: {
                ja: "選択 / 全体 の数です（アートボードは全体のみ）",
                en: "Selection / All (Artboards shows All only)"
            },
            handles: {
                ja: "アンカーポイントから伸びている方向線の数です",
                en: "Number of direction handles that stick out of their anchor points"
            },
            topGroup: {
                ja: "ほかのグループに入っていないグループの数です（グループ内のグループは数えません）",
                en: "Number of groups that are not inside another group (nested groups are not counted)"
            },
            rulerGuides: {
                ja: "どのアートボードの幅・高さよりも長い水平／垂直のガイドです",
                en: "Horizontal or vertical guides longer than every artboard's width and height"
            },
            artboardGuides: {
                ja: "長さがいずれかのアートボードの幅または高さと同じ（±0.5pt）水平／垂直のガイドです",
                en: "Horizontal or vertical guides as long as an artboard's width or height (±0.5 pt)"
            },
            otherGuides: {
                ja: "ルーラーガイドにもアートボードガイドにも当たらないガイドです（斜め・閉じたパスなど）",
                en: "Guides that are neither ruler guides nor artboard guides (diagonal, closed, and so on)"
            }
        }
    };

    /**
     * 書き出し用の項目名を返す（言語にかかわらず半角コロン）
     * @param {string} labelPath - ラベルのパス
     * @returns {string} 半角コロン付きの項目名
     */
    function reportLabelText(labelPath) {
        return getLabel(labelPath) + ":";
    }

    // =========================================
    // 集計項目の構成 / Tally layout
    // =========================================

    /* パネルごとの行。label は項目名（LABELS.fieldLabel）、key は集計結果のキー（<key>Sel / <key>All）、
       tip は項目名の helpTip（LABELS.tooltip）。アートボードは全体の値だけ、オブジェクト数はキー名が別形式
       Rows per panel: label = row label, key = result key (<key>Sel / <key>All), tip = helpTip on the label */
    var STAT_ROWS = {
        basics: [
            { label: "artboards", allKey: "artboards" },
            { label: "objects", selKey: "selCount", allKey: "allCount" }
        ],
        texts: [
            { label: "texts", key: "text" },
            { label: "pointText", key: "point" },
            { label: "areaText", key: "area" },
            { label: "pathText", key: "path" }
        ],
        charPara: [
            { label: "chars", key: "char" },
            { label: "paras", key: "para" },
            { label: "forcedBreaks", key: "fb" }
        ],
        images: [
            { label: "linked", key: "linked" },
            { label: "embed", key: "embed" },
            { label: "broken", key: "broken" }
        ],
        group: [
            { label: "group", key: "group" },
            { label: "topGroup", key: "topGroup", tip: "topGroup" },
            { label: "clipGroup", key: "clip" }
        ],
        transparency: [
            { label: "opacityLt100", key: "opacity" },
            { label: "blendNotNormal", key: "blend" }
        ],
        path: [
            { label: "pathCount", key: "pathCount" },
            { label: "openPath", key: "open" },
            { label: "closedPath", key: "closed" },
            { label: "anchors", key: "anchor" },
            { label: "handles", key: "handle", tip: "handles" },
            { label: "compoundPath", key: "cpath" },
            { label: "compoundShape", key: "cshape" }
        ],
        guide: [
            { label: "rulerGuides", key: "ruler", tip: "rulerGuides" },
            { label: "artboardGuides", key: "abguide", tip: "artboardGuides" },
            { label: "otherGuides", key: "otherguide", tip: "otherGuides" }
        ]
    };

    /* パレットの2カラムに並べるパネル（memo はメモの表示欄）/ Panels in the palette's two columns */
    var PALETTE_COLUMNS = [
        ["basics", "texts", "charPara", "images", "memo"],
        ["group", "transparency", "path", "guide"]
    ];

    /* 書き出すセクションの順番 / Section order in the exported report */
    var REPORT_SECTIONS = ["basics", "texts", "charPara", "images", "memo", "transparency", "group", "path", "guide"];

    /**
     * 集計結果から1行ぶんの表示値を作る（「選択 / 全体」、全体のみの行は全体の値）
     * @param {Object} statRow - STAT_ROWS の1行
     * @param {Object} statMap - parseCollect() の map
     * @returns {string} 表示値
     */
    function formatStatValue(statRow, statMap) {
        if (!statRow.key && !statRow.selKey) return statMap[statRow.allKey];
        var selKey = statRow.selKey || (statRow.key + "Sel");
        var allKey = statRow.allKey || (statRow.key + "All");
        return statMap[selKey] + " / " + statMap[allKey];
    }

    /**
     * 空でないメモだけを取り出す
     * @param {string[]} memoList - メモの一覧
     * @returns {string[]} 空でないメモ
     */
    function collectNonEmptyNotes(memoList) {
        var nonEmptyNotes = [];
        for (var i = 0; i < memoList.length; i++) {
            if (memoList[i] && memoList[i] !== "") { nonEmptyNotes.push(memoList[i]); }
        }
        return nonEmptyNotes;
    }

    // =========================================
    // worker 関数（メインエンジンで実行）/ Worker functions (run in main engine)
    // -----------------------------------------
    // toString() で文字列にして BridgeTalk で送るため、JSDoc は付けない（構文エラーになる）
    // toString() は改行を全削除するため、関数内は // 行コメント禁止・/* */ のみ・各文は必ずセミコロンで終える
    // 関数を足したら WORKER_FUNCS にも登録する
    // Serialized with toString() and sent through BridgeTalk: no JSDoc, no // comments inside,
    // and every statement ends with a semicolon. Register new functions in WORKER_FUNCS.
    // =========================================

    /* アートボードの辺の長さと最大値を1度だけ控える / Read artboard side lengths and the largest one once */
    function wkReadArtboardSides(doc) {
        var artboardSides = { lengths: [], maxSpan: 0 };
        try {
            var artboards = doc.artboards;
            var artboardCount = artboards.length;
            for (var i = 0; i < artboardCount; i++) {
                var artboardRect = artboards[i].artboardRect;
                var artboardWidth = Math.abs(artboardRect[2] - artboardRect[0]);
                var artboardHeight = Math.abs(artboardRect[1] - artboardRect[3]);
                artboardSides.lengths.push(artboardWidth, artboardHeight);
                if (artboardWidth > artboardSides.maxSpan) { artboardSides.maxSpan = artboardWidth; }
                if (artboardHeight > artboardSides.maxSpan) { artboardSides.maxSpan = artboardHeight; }
            }
        } catch (e) {}
        return artboardSides;
    }

    /* 水平・垂直の2点のガイドなら長さを、それ以外は -1 を返す / Length of a straight 2-point guide, otherwise -1 */
    function wkStraightGuideLength(pathItem) {
        if (pathItem.closed) { return -1; }
        var pathPoints = pathItem.pathPoints;
        if (pathPoints.length !== 2) { return -1; }
        var anchor0 = pathPoints[0].anchor;
        var anchor1 = pathPoints[1].anchor;
        var straightTolerance = 0.01;
        var isVertical = Math.abs(anchor0[0] - anchor1[0]) <= straightTolerance;
        var isHorizontal = Math.abs(anchor0[1] - anchor1[1]) <= straightTolerance;
        if (!(isVertical || isHorizontal)) { return -1; }
        var dx = anchor0[0] - anchor1[0];
        var dy = anchor0[1] - anchor1[1];
        return Math.sqrt(dx * dx + dy * dy);
    }

    /* 長さがいずれかのアートボードの幅または高さと同じか / Whether a length matches an artboard side */
    function wkMatchesArtboardSide(guideLength, artboardSides) {
        var lengthTolerance = 0.5;
        for (var i = 0; i < artboardSides.lengths.length; i++) {
            if (Math.abs(guideLength - artboardSides.lengths[i]) <= lengthTolerance) { return true; }
        }
        return false;
    }

    /* ガイド1本を種類別に集計に足す（ルーラー・アートボード・その他）/ Classify one guide into the tally */
    function wkAddGuideCount(pathItem, tally, artboardSides) {
        var guideLength = -1;
        try { guideLength = wkStraightGuideLength(pathItem); } catch (e) {}
        if (guideLength >= 0 && (!(artboardSides.maxSpan > 0) || guideLength > artboardSides.maxSpan)) { tally.ruler++; }
        else if (guideLength >= 0 && wkMatchesArtboardSide(guideLength, artboardSides)) { tally.abguide++; }
        else { tally.otherguide++; }
    }

    /* 不透明度が100未満・描画モードが通常以外なら集計に足す / Count opacity below 100 and non-normal blend mode */
    function wkAddTransparency(pageItem, tally) {
        try { if (typeof pageItem.opacity === "number" && pageItem.opacity < 100) { tally.opacity++; } } catch (e) {}
        try { if (pageItem.blendingMode !== undefined && pageItem.blendingMode !== BlendModes.NORMAL) { tally.blend++; } } catch (e2) {}
    }

    /* アンカーから伸びている方向線の数を数える / Count direction handles that stick out of their anchors */
    function wkCountHandles(pathPoints, pointCount) {
        var handleCount = 0;
        try {
            for (var i = 0; i < pointCount; i++) {
                var pathPoint = pathPoints[i];
                var anchor = pathPoint.anchor;
                var leftDirection = pathPoint.leftDirection;
                var rightDirection = pathPoint.rightDirection;
                if (leftDirection[0] !== anchor[0] || leftDirection[1] !== anchor[1]) { handleCount++; }
                if (rightDirection[0] !== anchor[0] || rightDirection[1] !== anchor[1]) { handleCount++; }
            }
        } catch (e) {}
        return handleCount;
    }

    /* パス1本を集計に足す（ガイドはガイドとして数える）/ Add one path into the tally, guides counted separately */
    function wkAddPath(pathItem, tally, artboardSides) {
        var isGuide = false;
        try { isGuide = (pathItem.guides === true); } catch (e) {}
        if (isGuide) {
            if (artboardSides) { wkAddGuideCount(pathItem, tally, artboardSides); }
            return;
        }
        var pathStats = tally.path;
        var pathPoints = pathItem.pathPoints;
        var pointCount = pathPoints.length;
        pathStats.pathCount++;
        pathStats.anchorCount += pointCount;
        pathStats.handleCount += wkCountHandles(pathPoints, pointCount);
        if (pathItem.closed) { pathStats.closedPath++; } else { pathStats.openPath++; }
    }

    /* 文字列に含まれる強制改行（Illustrator では \x03）を数える / Count forced line breaks (\x03 in Illustrator) */
    function wkCountForcedBreaks(contentsText) {
        if (!contentsText || !contentsText.length) { return 0; }
        var breakMatches = contentsText.match(/[\n\x03]/g);
        return breakMatches ? breakMatches.length : 0;
    }

    /* テキスト1つの文字数・段落数・種類を集計に足す / Add one text frame into the text stats */
    function wkAddText(textFrame, textStats) {
        textStats.textCount++;
        try { textStats.charCount += textFrame.characters.length; } catch (e) {}
        try { textStats.paraCount += textFrame.paragraphs.length; } catch (e2) {}
        try { textStats.forcedBreakCount += wkCountForcedBreaks(textFrame.contents); } catch (e3) {}
        var textKind = textFrame.kind;
        if (textKind === TextType.POINTTEXT) { textStats.pointText++; }
        else if (textKind === TextType.AREATEXT) { textStats.areaText++; }
        else if (textKind === TextType.PATHTEXT) { textStats.pathText++; }
    }

    /* 進捗の状態を作る（ウィンドウは時間がかかったときだけ開く）/ Create the progress state; the window opens only when counting runs long */
    function wkCreateProgress(totalCount, encodedTitle) {
        var progressTitle = "";
        try { progressTitle = decodeURIComponent(encodedTitle); } catch (e) {}
        return { totalCount: totalCount, doneCount: 0, startTime: new Date().getTime(), title: progressTitle, progressWindow: null, progressBar: null, progressText: null, failed: false };
    }

    /* 1件進め、0.5秒を過ぎていたら進捗ウィンドウを開いて更新する / Advance by one; open and update the window once 0.5 s have passed */
    function wkStepProgress(progress) {
        progress.doneCount++;
        if (progress.failed || progress.doneCount % 50 !== 0) { return; }
        if (!progress.progressWindow) {
            if (new Date().getTime() - progress.startTime < 500) { return; }
            try {
                var progressWindow = new Window("palette", progress.title);
                progressWindow.orientation = "column";
                progressWindow.alignChildren = ["fill", "center"];
                progressWindow.margins = [15, 15, 15, 15];
                progressWindow.spacing = 8;
                var progressText = progressWindow.add("statictext", undefined, progress.title);
                progressText.preferredSize.width = 300;
                var progressBar = progressWindow.add("progressbar", undefined, 0, progress.totalCount);
                progressBar.minvalue = 0;
                progressBar.maxvalue = progress.totalCount;
                progressBar.preferredSize = [300, 8];
                progressWindow.center();
                progressWindow.show();
                progress.progressWindow = progressWindow;
                progress.progressBar = progressBar;
                progress.progressText = progressText;
            } catch (e) { progress.failed = true; return; }
        }
        try {
            progress.progressBar.value = Math.min(progress.doneCount, progress.totalCount);
            progress.progressText.text = progress.title + " (" + Math.min(progress.doneCount, progress.totalCount) + " / " + progress.totalCount + ")";
            progress.progressWindow.update();
        } catch (e2) {}
    }

    /* 進捗ウィンドウを閉じる / Close the progress window */
    function wkCloseProgress(progress) {
        if (!progress || !progress.progressWindow) { return; }
        try { progress.progressWindow.close(); } catch (e) {}
        progress.progressWindow = null;
    }

    /* オブジェクト1つを種類別に集計に足す。isFlat でなければグループの中も同じ分類で数える / Classify one item into the tally; when not isFlat, count group contents with the same classification */
    function wkTallyOneItem(pageItem, tally, artboardSides, isFlat, progress) {
        var itemType = pageItem.typename;
        wkStepProgress(progress);
        wkAddTransparency(pageItem, tally);
        if (itemType === "PathItem") {
            wkAddPath(pageItem, tally, artboardSides);
        } else if (itemType === "CompoundPathItem") {
            tally.cpath++;
            if (!isFlat) {
                var memberPaths = pageItem.pathItems;
                var memberCount = memberPaths.length;
                for (var j = 0; j < memberCount; j++) { wkAddPath(memberPaths[j], tally, artboardSides); }
            }
        } else if (itemType === "TextFrame") {
            wkAddText(pageItem, tally.text);
        } else if (itemType === "GroupItem") {
            tally.group++;
            /* 親がグループでなければ最上位 / Top level unless the parent is a group */
            if (pageItem.parent.typename !== "GroupItem") { tally.topGroup++; }
            if (pageItem.clipped) { tally.clip++; }
            if (!isFlat) {
                var childItems = pageItem.pageItems;
                var childCount = childItems.length;
                for (var k = 0; k < childCount; k++) { wkTallyOneItem(childItems[k], tally, artboardSides, false, progress); }
            }
        } else if (itemType === "PlacedItem" || itemType === "RasterItem") {
            /* 埋め込んだ画像は RasterItem になる / Embedded images are RasterItems */
            if (pageItem.embedded) { tally.embed++; }
            else {
                tally.linked++;
                try { var linkedFile = pageItem.file; if (!linkedFile || !linkedFile.exists) { tally.broken++; } } catch (e) { tally.broken++; }
            }
        } else if (itemType === "PluginItem") {
            try { if (pageItem.name && pageItem.name.indexOf("Compound Shape") !== -1) { tally.cshape++; } } catch (e2) {}
        }
    }

    /* オブジェクトの一覧を種類別に集計する。isFlat は入れ子が一覧に含まれる doc.pageItems 用 / Tally a list of items; isFlat for doc.pageItems, which already lists nested items */
    function wkTallyItems(pageItems, artboardSides, isFlat, progress) {
        var tally = {
            cpath: 0, cshape: 0, opacity: 0, blend: 0, ruler: 0, abguide: 0, otherguide: 0,
            linked: 0, embed: 0, broken: 0, group: 0, topGroup: 0, clip: 0,
            path: { pathCount: 0, anchorCount: 0, handleCount: 0, openPath: 0, closedPath: 0 },
            text: { textCount: 0, charCount: 0, paraCount: 0, forcedBreakCount: 0, pointText: 0, areaText: 0, pathText: 0 }
        };
        var itemCount = pageItems.length;
        for (var i = 0; i < itemCount; i++) { wkTallyOneItem(pageItems[i], tally, artboardSides, isFlat, progress); }
        return tally;
    }

    /* 0以上の整数を12桁の0埋め文字列にする / Zero-pad a non-negative integer to 12 digits */
    function wkPadSortKey(intValue) {
        var keyText = String(intValue);
        while (keyText.length < 12) { keyText = "0" + keyText; }
        return keyText;
    }

    /* 選択を上から、同じ高さなら左から並べ替える（比較関数なしの sort で）/ Sort the selection top to bottom, then left to right, without a comparator */
    function wkSortSelection(selectedItems) {
        var itemCount = selectedItems.length;
        var coordOffset = 100000000;
        var sortKeys = [];
        for (var i = 0; i < itemCount; i++) {
            var itemTop = 0;
            var itemLeft = 0;
            try { var itemBounds = selectedItems[i].geometricBounds; itemTop = itemBounds[1]; itemLeft = itemBounds[0]; } catch (e) {}
            sortKeys.push(wkPadSortKey(Math.round((coordOffset - itemTop) * 1000)) + wkPadSortKey(Math.round((coordOffset + itemLeft) * 1000)) + wkPadSortKey(i));
        }
        sortKeys.sort();
        var sortedItems = [];
        for (var k = 0; k < itemCount; k++) { sortedItems.push(selectedItems[parseInt(sortKeys[k].substring(24), 10)]); }
        return sortedItems;
    }

    /* 「key+Sel=値」「key+All=値」の組を足す / Push a Sel/All pair */
    function wkPushPair(resultPairs, statKey, selValue, allValue) {
        resultPairs.push(statKey + "Sel=" + selValue);
        resultPairs.push(statKey + "All=" + allValue);
    }

    /* ドキュメントの識別子（パス。保存していなければ名前）/ Document key: the full path, or the name when unsaved */
    function wkDocKey(doc) {
        var docPath = "";
        try { docPath = doc.fullName.fsName; } catch (e) { docPath = ""; }
        if (!docPath) { try { docPath = doc.name; } catch (e2) { docPath = ""; } }
        return docPath;
    }

    /* メモを読んだ選択（ドキュメント・選択の並び・並べ替えた対象）を控え、照合用の番号を返す / Record the selection the notes were read from and return its token */
    function wkRecordMemoTargets(doc, selectedItems, sortedItems) {
        var lastStore = $.global.__SelectionInspectorMemoTargets;
        var memoToken = (lastStore && lastStore.token) ? lastStore.token + 1 : 1;
        var selectedCopy = [];
        for (var i = 0; i < selectedItems.length; i++) { selectedCopy.push(selectedItems[i]); }
        $.global.__SelectionInspectorMemoTargets = { token: memoToken, docKey: wkDocKey(doc), selected: selectedCopy, items: sortedItems };
        return memoToken;
    }

    /* 今の選択が、控えた選択と同じオブジェクトの同じ並びか / Whether the current selection holds the same objects in the same order as the record */
    function wkIsSameSelection(selectedItems, recordedItems) {
        if (!selectedItems || selectedItems.typename === "TextRange") { selectedItems = []; }
        if (selectedItems.length !== recordedItems.length) { return false; }
        try {
            for (var i = 0; i < recordedItems.length; i++) {
                if (selectedItems[i] !== recordedItems[i]) { return false; }
            }
        } catch (e) {
            return false;
        }
        return true;
    }

    /* 集計して「OK|key=value|...|MEMO|件数|メモ...」の文字列で返す。recordMemoTargets が true ならメモの対象を控える
       Collect and return OK|key=value|...|MEMO|count|notes; record the note targets when recordMemoTargets is true */
    function wkCollect(encodedProgressTitle, recordMemoTargets) {
        if (app.documents.length === 0) { return "NODOC"; }
        var doc = app.activeDocument;
        var selectedItems = doc.selection;
        /* while editing text the selection is a TextRange, not an array: treat it as no selection */
        if (!selectedItems || selectedItems.typename === "TextRange") { selectedItems = []; }
        var selCount = selectedItems.length;
        var docItems = doc.pageItems;
        var allCount = docItems.length;
        var artboardSides = wkReadArtboardSides(doc);

        /* 選択にグループがあると中まで数えるので、進捗の分母は全体の件数を上限として見込む / Selected groups are counted inside, so budget up to the document count for them */
        var selWeight = selCount;
        for (var si = 0; si < selCount; si++) {
            if (selectedItems[si].typename === "GroupItem") { selWeight = allCount; break; }
        }
        var progress = wkCreateProgress(allCount + selWeight, encodedProgressTitle);
        var selTally, allTally;
        try {
            allTally = wkTallyItems(docItems, artboardSides, true, progress);
            selTally = wkTallyItems(selectedItems, artboardSides, false, progress);
        } finally {
            wkCloseProgress(progress);
        }

        var sortedItems = wkSortSelection(selectedItems);
        var memoParts = [];
        for (var i = 0; i < sortedItems.length; i++) {
            var noteText = "";
            try { noteText = sortedItems[i].note || ""; } catch (e) { noteText = ""; }
            memoParts.push(encodeURIComponent(noteText));
        }

        var docName = "";
        try { docName = doc.name; } catch (e2) { docName = ""; }

        /* the token tells the palette which record its note fields belong to; 0 = not recorded */
        var memoToken = recordMemoTargets ? wkRecordMemoTargets(doc, selectedItems, sortedItems) : 0;

        var resultPairs = [];
        resultPairs.push("memoToken=" + memoToken);
        resultPairs.push("selCount=" + selCount);
        resultPairs.push("allCount=" + allCount);
        resultPairs.push("artboards=" + doc.artboards.length);
        resultPairs.push("docName=" + encodeURIComponent(docName));
        wkPushPair(resultPairs, "text", selTally.text.textCount, allTally.text.textCount);
        wkPushPair(resultPairs, "point", selTally.text.pointText, allTally.text.pointText);
        wkPushPair(resultPairs, "area", selTally.text.areaText, allTally.text.areaText);
        wkPushPair(resultPairs, "path", selTally.text.pathText, allTally.text.pathText);
        wkPushPair(resultPairs, "char", selTally.text.charCount, allTally.text.charCount);
        wkPushPair(resultPairs, "para", selTally.text.paraCount, allTally.text.paraCount);
        wkPushPair(resultPairs, "fb", selTally.text.forcedBreakCount, allTally.text.forcedBreakCount);
        wkPushPair(resultPairs, "linked", selTally.linked, allTally.linked);
        wkPushPair(resultPairs, "embed", selTally.embed, allTally.embed);
        wkPushPair(resultPairs, "broken", selTally.broken, allTally.broken);
        wkPushPair(resultPairs, "group", selTally.group, allTally.group);
        wkPushPair(resultPairs, "topGroup", selTally.topGroup, allTally.topGroup);
        wkPushPair(resultPairs, "clip", selTally.clip, allTally.clip);
        wkPushPair(resultPairs, "opacity", selTally.opacity, allTally.opacity);
        wkPushPair(resultPairs, "blend", selTally.blend, allTally.blend);
        wkPushPair(resultPairs, "pathCount", selTally.path.pathCount, allTally.path.pathCount);
        wkPushPair(resultPairs, "open", selTally.path.openPath, allTally.path.openPath);
        wkPushPair(resultPairs, "closed", selTally.path.closedPath, allTally.path.closedPath);
        wkPushPair(resultPairs, "anchor", selTally.path.anchorCount, allTally.path.anchorCount);
        wkPushPair(resultPairs, "handle", selTally.path.handleCount, allTally.path.handleCount);
        wkPushPair(resultPairs, "cpath", selTally.cpath, allTally.cpath);
        wkPushPair(resultPairs, "cshape", selTally.cshape, allTally.cshape);
        wkPushPair(resultPairs, "ruler", selTally.ruler, allTally.ruler);
        wkPushPair(resultPairs, "abguide", selTally.abguide, allTally.abguide);
        wkPushPair(resultPairs, "otherguide", selTally.otherguide, allTally.otherguide);

        return "OK|" + resultPairs.join("|") + "|MEMO|" + selCount + "|" + memoParts.join("|");
    }

    /* メモを読んだときの itemIndex 番目のオブジェクトにメモを設定する。ドキュメントか選択が変わっていれば何もせず STALE を返す
       Set the note on the itemIndex-th object recorded when the notes were read; return STALE without writing if the document or selection changed */
    function wkApplyMemo(memoToken, itemIndex, encodedNote) {
        if (app.documents.length === 0) { return "NODOC"; }
        var doc = app.activeDocument;
        var memoStore = $.global.__SelectionInspectorMemoTargets;
        if (!memoStore || memoStore.token !== memoToken) { return "STALE"; }
        if (wkDocKey(doc) !== memoStore.docKey) { return "STALE"; }
        if (itemIndex < 0 || itemIndex >= memoStore.items.length) { return "STALE"; }
        if (!wkIsSameSelection(doc.selection, memoStore.selected)) { return "STALE"; }
        try { memoStore.items[itemIndex].note = decodeURIComponent(encodedNote); } catch (e) { return "ERR:" + e; }
        app.redraw();
        return "OK";
    }

    /* worker 関数は全登録（追加漏れ防止） / Register every worker function */
    var WORKER_FUNCS = [
        wkReadArtboardSides,
        wkStraightGuideLength,
        wkMatchesArtboardSide,
        wkAddGuideCount,
        wkAddTransparency,
        wkCountHandles,
        wkAddPath,
        wkCountForcedBreaks,
        wkAddText,
        wkCreateProgress,
        wkStepProgress,
        wkCloseProgress,
        wkTallyOneItem,
        wkTallyItems,
        wkPadSortKey,
        wkSortSelection,
        wkPushPair,
        wkDocKey,
        wkRecordMemoTargets,
        wkIsSameSelection,
        wkCollect,
        wkApplyMemo
    ];

    // =========================================
    // BridgeTalk 委譲 / Delegation to the main engine
    // =========================================

    var isBusy = false;

    /**
     * worker 関数一式をメインエンジンへ送り、指定の呼び出しを実行して結果を受け取る
     * @param {string} callExpression - メインエンジンで評価する呼び出し式（"wkCollect()" など）
     * @returns {string} 戻り値。失敗時は "ERR:" で始まる文字列
     */
    function callMainEngine(callExpression) {
        if (isBusy) { return "ERR:BUSY"; }
        isBusy = true;

        var resultHolder = { value: null };
        try {
            var workerSource = "";
            for (var i = 0; i < WORKER_FUNCS.length; i++) { workerSource += WORKER_FUNCS[i].toString(); }
            workerSource += callExpression + ";";

            var bridgeMessage = new BridgeTalk();
            bridgeMessage.target = BridgeTalk.appSpecifier;
            bridgeMessage.body = "eval(decodeURIComponent(\"" + encodeURIComponent(workerSource) + "\"));";
            bridgeMessage.onResult = function (bridgeResult) {
                resultHolder.value = (bridgeResult && bridgeResult.body != null) ? String(bridgeResult.body) : "";
            };
            bridgeMessage.onError = function (bridgeError) {
                resultHolder.value = "ERR:" + ((bridgeError && bridgeError.body) ? bridgeError.body : "bridge");
            };
            bridgeMessage.send(BRIDGE_TIMEOUT_SECONDS);
        } catch (e) {
            resultHolder.value = "ERR:" + e;
        } finally {
            isBusy = false;
        }

        if (resultHolder.value === null) { return "ERR:TIMEOUT"; }
        return resultHolder.value;
    }

    /**
     * wkCollect() の戻り値（OK|key=value|...|MEMO|count|note...）を解析する
     * @param {string} response - 戻り値
     * @returns {{map: Object, memoList: string[]}|null} 集計値とメモ。形式が違えば null
     */
    function parseCollect(response) {
        if (!response || response.indexOf("OK|") !== 0) return null;
        var responseBody = response.substring(3);
        var memoMarkerIndex = responseBody.indexOf("|MEMO|");
        if (memoMarkerIndex < 0) return null;
        var statPart = responseBody.substring(0, memoMarkerIndex);
        var memoPart = responseBody.substring(memoMarkerIndex + 6);

        var statMap = {};
        var statPairs = statPart.split("|");
        for (var i = 0; i < statPairs.length; i++) {
            var separatorIndex = statPairs[i].indexOf("=");
            if (separatorIndex > 0) { statMap[statPairs[i].substring(0, separatorIndex)] = statPairs[i].substring(separatorIndex + 1); }
        }
        if (statMap.docName != null) { try { statMap.docName = decodeURIComponent(statMap.docName); } catch (e) {} }

        var memoFieldsText = memoPart.split("|");
        var memoCount = parseInt(memoFieldsText[0], 10) || 0;
        var memoList = [];
        for (var k = 1; k <= memoCount && k < memoFieldsText.length; k++) {
            var noteText = memoFieldsText[k];
            try { noteText = decodeURIComponent(noteText); } catch (e2) {}
            memoList.push(noteText);
        }
        return { map: statMap, memoList: memoList };
    }

    // =========================================
    // 状態保持（常駐エンジン） / Session state (resident engine)
    // =========================================

    if (!$.global.__selectionInspectorState) {
        $.global.__selectionInspectorState = { location: null };
    }

    // =========================================
    // レポート書き出し / Report export
    // =========================================

    /**
     * 集計結果をデスクトップのテキストファイルに書き出す
     * @param {{map: Object, memoList: string[]}} collected - parseCollect() の結果
     * @returns {string|null} 書き出したファイルのパス。ファイルを開けなければ null
     */
    function writeReportFile(collected) {
        var statMap = collected.map;
        var fullName = statMap.docName || "";
        var baseName = fullName.replace(/\.[^\.]+$/, "");
        var today = new Date();
        var yyyy = today.getFullYear();
        var mm = ("0" + (today.getMonth() + 1)).slice(-2);
        var dd = ("0" + today.getDate()).slice(-2);

        /* 同じ名前のファイルがあれば連番を付け、ほかのレポートを上書きしない / Add a serial number when the name is taken, so another report is not overwritten */
        var reportStem = Folder.desktop + "/count-" + baseName + "-" + yyyy + mm + dd;
        var reportPath = reportStem + ".txt";
        var reportFile = new File(reportPath);
        for (var serialNumber = 2; reportFile.exists; serialNumber++) {
            reportPath = reportStem + "-" + serialNumber + ".txt";
            reportFile = new File(reportPath);
        }
        reportFile.encoding = "UTF-8"; /* メモや「≠」が文字化けしないように / keeps notes and symbols intact */
        if (!reportFile.open("w")) return null;

        reportFile.writeln(getLabel('report.title'));
        reportFile.writeln(labelText('report.document') + " " + fullName);
        reportFile.writeln(labelText('report.date') + " " + yyyy + "-" + mm + "-" + dd);
        reportFile.writeln("");
        reportFile.writeln(getLabel('report.valueNote'));

        for (var sectionIndex = 0; sectionIndex < REPORT_SECTIONS.length; sectionIndex++) {
            var sectionKey = REPORT_SECTIONS[sectionIndex];
            reportFile.writeln("");
            reportFile.writeln(getLabel('panel.' + sectionKey));
            if (sectionKey === "memo") {
                var nonEmptyNotes = collectNonEmptyNotes(collected.memoList);
                if (nonEmptyNotes.length > 0) { reportFile.writeln(nonEmptyNotes.join("\n")); }
                continue;
            }
            var statRows = STAT_ROWS[sectionKey];
            for (var i = 0; i < statRows.length; i++) {
                reportFile.writeln(reportLabelText('fieldLabel.' + statRows[i].label) + " " + formatStatValue(statRows[i], statMap));
            }
        }

        reportFile.close();
        return reportPath;
    }

    // =========================================
    // パレット構築 / Build palette
    // =========================================

    /**
     * 項目名と値を1行追加する
     * @param {Panel} statPanel - 追加先のパネル
     * @param {Object} statRow - STAT_ROWS の1行
     * @param {number} labelWidth - 項目名の幅
     * @param {number} valueWidth - 値の幅
     * @returns {StaticText} 値を表示する statictext
     */
    function addStatRow(statPanel, statRow, labelWidth, valueWidth) {
        var rowGroup = statPanel.add("group");
        rowGroup.orientation = "row";
        var rowLabel = rowGroup.add("statictext", undefined, labelText('fieldLabel.' + statRow.label));
        rowLabel.justify = "right";
        rowLabel.preferredSize.width = labelWidth;
        if (statRow.tip) rowLabel.helpTip = getLabel('tooltip.' + statRow.tip);
        var valueText = rowGroup.add("statictext", undefined, "-");
        valueText.preferredSize.width = valueWidth;
        valueText.helpTip = getLabel('tooltip.statValue');
        return valueText;
    }

    /**
     * 見出し付きのパネルを追加する
     * @param {Group} parentColumn - 追加先のカラム
     * @param {string} titlePath - 見出しのラベルのパス
     * @returns {Panel} 追加したパネル
     */
    function addPanel(parentColumn, titlePath) {
        var statPanel = parentColumn.add("panel", undefined, getLabel(titlePath));
        setupPanel(statPanel);
        return statPanel;
    }

    /**
     * 情報タブ（2カラムの集計パネルとメモの表示欄）を組み立てる
     * @param {Group} infoTab - 情報タブのグループ
     * @returns {{valueTexts: Object, memoPreview: StaticText}} 行ラベル名 → 値の statictext と、メモの表示欄
     */
    function buildInfoTab(infoTab) {
        var twoColGroup = infoTab.add("group");
        twoColGroup.orientation = "row";
        twoColGroup.alignChildren = ["fill", "top"];
        twoColGroup.spacing = COLUMN_SPACING;

        var valueTexts = {};
        var memoPreview = null;
        for (var columnIndex = 0; columnIndex < PALETTE_COLUMNS.length; columnIndex++) {
            var columnGroup = twoColGroup.add("group");
            columnGroup.orientation = "column";
            columnGroup.alignChildren = ["fill", "top"];
            var labelWidth = ((columnIndex === 0) ? LABEL_WIDTH_LEFT : LABEL_WIDTH_RIGHT)[uiLang];
            var valueWidth = (columnIndex === 0) ? VALUE_WIDTH_LEFT : VALUE_WIDTH_RIGHT;

            for (var panelIndex = 0; panelIndex < PALETTE_COLUMNS[columnIndex].length; panelIndex++) {
                var panelKey = PALETTE_COLUMNS[columnIndex][panelIndex];
                var statPanel = addPanel(columnGroup, 'panel.' + panelKey);
                if (panelKey === "memo") {
                    memoPreview = statPanel.add("statictext", undefined, "", { multiline: true });
                    memoPreview.preferredSize = MEMO_PREVIEW_SIZE;
                    continue;
                }
                var statRows = STAT_ROWS[panelKey];
                for (var i = 0; i < statRows.length; i++) {
                    valueTexts[statRows[i].label] = addStatRow(statPanel, statRows[i], labelWidth, valueWidth);
                }
            }
        }
        return { valueTexts: valueTexts, memoPreview: memoPreview };
    }

    /**
     * メモタブ（選択オブジェクトごとの入力欄と［適用］ボタン）を組み立てる。
     * 行は MEMO_VISIBLE_ROWS 個だけ作って使い回し、スクロールで中身を入れ替える（行を増やすとウィンドウが縦に伸びるため）
     * @param {Group} memoTab - メモタブのグループ（stack）
     * @param {Function} onApply - ［適用］を押したときに呼ぶ関数（番号, メモ）
     * @returns {{setNotes: Function, focusFirst: Function, updateVisibility: Function}} メモの差し替え、先頭の入力欄へのフォーカス、表示の切り替え
     */
    function buildMemoList(memoTab, onApply) {
        var noteTexts = [];     /* 全件のメモ（編集中の内容も含む）/ every note, including unapplied edits */
        var scrollOffset = 0;   /* 先頭の行に出している番号 / index shown in the first row */
        var memoRows = [];

        var emptyText = memoTab.add("statictext", undefined, getLabel('memo.none'));

        var listRow = memoTab.add("group");
        listRow.orientation = "row";
        listRow.alignChildren = ["fill", "top"];
        var rowsColumn = listRow.add("group");
        rowsColumn.orientation = "column";
        rowsColumn.alignChildren = ["fill", "top"];
        rowsColumn.spacing = MEMO_ROW_SPACING;

        for (var i = 0; i < MEMO_VISIBLE_ROWS; i++) { memoRows.push(addMemoRow(i)); }

        var memoScrollbar = listRow.add("scrollbar", undefined, 0, 0, 0);
        memoScrollbar.preferredSize.width = MEMO_SCROLLBAR_WIDTH;
        memoScrollbar.alignment = ["right", "fill"];
        memoScrollbar.stepdelta = 1;
        memoScrollbar.jumpdelta = MEMO_VISIBLE_ROWS;
        memoScrollbar.onChanging = memoScrollbar.onChange = function () {
            var newOffset = Math.round(memoScrollbar.value);
            if (newOffset === scrollOffset) return;
            keepEditedNotes();
            scrollOffset = newOffset;
            showRows();
        };

        /**
         * 入力欄と［適用］ボタンの行を1つ足す
         * @param {number} rowIndex - 上からの行番号
         * @returns {{rowGroup: Group, memoField: EditText}} 追加した行
         */
        function addMemoRow(rowIndex) {
            var rowGroup = rowsColumn.add("group");
            rowGroup.orientation = "row";
            rowGroup.alignChildren = ["fill", "center"];
            var memoField = rowGroup.add("edittext", undefined, "", { multiline: true });
            memoField.preferredSize = MEMO_FIELD_SIZE;
            var btnApply = rowGroup.add("button", undefined, getLabel('button.applyMemo'));
            btnApply.helpTip = getLabel('tooltip.applyMemo');
            btnApply.onClick = function () { onApply(scrollOffset + rowIndex, memoField.text); };
            return { rowGroup: rowGroup, memoField: memoField };
        }

        /**
         * 見えている行の入力内容を控える（スクロールで消えないように）
         * @returns {void}
         */
        function keepEditedNotes() {
            for (var i = 0; i < memoRows.length && scrollOffset + i < noteTexts.length; i++) {
                noteTexts[scrollOffset + i] = memoRows[i].memoField.text;
            }
        }

        /**
         * 今のスクロール位置のメモを各行に表示する
         * @returns {void}
         */
        function showRows() {
            for (var i = 0; i < memoRows.length; i++) {
                var hasNote = (scrollOffset + i < noteTexts.length);
                memoRows[i].memoField.text = hasNote ? noteTexts[scrollOffset + i] : "";
            }
            /* タブを開いていないあいだは触らない（開いたときに switchView() が呼ぶ）/ Left alone while the tab is hidden; switchView() calls it on opening */
            if (memoTab.visible) updateVisibility();
        }

        /**
         * 使わない行・スクロールバー・「選択オブジェクトがありません」の表示を切り替える
         * @returns {void}
         */
        function updateVisibility() {
            for (var i = 0; i < memoRows.length; i++) {
                memoRows[i].rowGroup.visible = (scrollOffset + i < noteTexts.length);
            }
            memoScrollbar.visible = (noteTexts.length > MEMO_VISIBLE_ROWS);
            emptyText.visible = (noteTexts.length === 0);
        }

        /**
         * メモを差し替える
         * @param {string[]} newNotes - 選択オブジェクトのメモ（並べ替え済み）
         * @param {boolean} keepScroll - スクロール位置を保つなら true
         * @returns {void}
         */
        function setNotes(newNotes, keepScroll) {
            noteTexts = newNotes.slice(0);
            var maxOffset = Math.max(0, noteTexts.length - MEMO_VISIBLE_ROWS);
            scrollOffset = keepScroll ? Math.min(scrollOffset, maxOffset) : 0;
            memoScrollbar.maxvalue = maxOffset;
            memoScrollbar.value = scrollOffset;
            showRows();
        }

        /**
         * 先頭の入力欄にフォーカスする（メモが無ければ何もしない）
         * @returns {void}
         */
        function focusFirst() {
            if (noteTexts.length === 0) return;
            /* 表示前はフォーカスできない / cannot take focus before the palette is shown */
            try { memoRows[0].memoField.active = true; } catch (e) {}
        }

        setNotes([], false);
        return { setNotes: setNotes, focusFirst: focusFirst, updateVisibility: updateVisibility };
    }

    /**
     * 集計値をすべての行に反映する
     * @param {Object} valueTexts - 行ラベル名 → 値の statictext
     * @param {Object} statMap - parseCollect() の map
     * @returns {void}
     */
    function applyStatValues(valueTexts, statMap) {
        for (var panelKey in STAT_ROWS) {
            if (!STAT_ROWS.hasOwnProperty(panelKey)) continue;
            var statRows = STAT_ROWS[panelKey];
            for (var i = 0; i < statRows.length; i++) {
                valueTexts[statRows[i].label].text = formatStatValue(statRows[i], statMap);
            }
        }
    }

    /**
     * すべての行の値を「-」に戻す
     * @param {Object} valueTexts - 行ラベル名 → 値の statictext
     * @returns {void}
     */
    function clearStatValues(valueTexts) {
        for (var rowLabel in valueTexts) {
            if (valueTexts.hasOwnProperty(rowLabel)) { valueTexts[rowLabel].text = "-"; }
        }
    }

    /**
     * パレットのキー操作を組み込む
     * Esc: 閉じる / ⌥I・⌥M: タブ切替 / ⌘R: 更新（Enter はメモ編集と衝突するため使わない）
     * @param {Window} inspectorPalette - パレット
     * @param {{showInfo: Function, showMemo: Function, refresh: Function}} keyActions - キーに割り当てる処理
     * @returns {void}
     */
    function bindPaletteKeys(inspectorPalette, keyActions) {
        /* メモ欄の編集中も効かせる（どれも修飾キー付きか Esc なので入力とぶつからない）
           / Active while editing a memo too: every key is Esc or carries a modifier */
        addKeyShortcuts(inspectorPalette, {
            "Escape": { target: function () { try { inspectorPalette.close(); } catch (e) {} }, inFields: true },
            "Alt+I": { target: function () { keyActions.showInfo(); }, inFields: true },
            "Alt+M": { target: function () { keyActions.showMemo(); }, inFields: true },
            "Cmd+R": { target: function () { keyActions.refresh(); }, inFields: true }
        });
    }

    /**
     * パレットを組み立てる
     * @returns {Window} 組み立てたパレット（未表示）
     */
    function buildPalette() {
        var inspectorPalette = new Window("palette", getLabel('dialog.title'), undefined, { resizeable: false });
        setupWindow(inspectorPalette);

        /* メモ欄を読んだときにメインエンジンが控えた番号（0 は控えなし）/ Token of the record made when the note fields were read (0 = none) */
        var loadedMemoToken = 0;

        /* 表示切り替え（ラジオボタン＋stack）/ View switcher (radio buttons + stack) */
        var switchRow = inspectorPalette.add("group");
        switchRow.orientation = "row";
        switchRow.alignChildren = ["center", "center"];
        switchRow.alignment = ["center", "center"];
        switchRow.helpTip = getLabel('tooltip.shortcut');

        var infoRadio = switchRow.add("radiobutton", undefined, getLabel('radio.info'));
        var memoRadio = switchRow.add("radiobutton", undefined, getLabel('radio.memo'));
        infoRadio.helpTip = getLabel('tooltip.shortcut');
        memoRadio.helpTip = getLabel('tooltip.shortcut');
        infoRadio.value = true;

        var stackWrap = inspectorPalette.add("group");
        stackWrap.orientation = "stack";
        stackWrap.alignChildren = ["fill", "fill"];

        var infoTab = stackWrap.add("group");
        infoTab.orientation = "column";
        infoTab.alignChildren = ["fill", "top"];
        infoTab.margins = VIEW_MARGINS;

        var memoTab = stackWrap.add("group");
        memoTab.orientation = "stack";
        memoTab.alignChildren = ["fill", "top"];
        memoTab.margins = VIEW_MARGINS;
        memoTab.visible = false;

        /* 情報タブ（2カラム） / Info tab (two columns) */
        var infoParts = buildInfoTab(infoTab);
        var valueTexts = infoParts.valueTexts;
        var memoPreview = infoParts.memoPreview;

        /* メモタブ / Notes tab */
        var memoList = buildMemoList(memoTab, function (itemIndex, noteText) { applyMemo(itemIndex, noteText); });

        /* ステータス / Status line */
        var statusText = inspectorPalette.add("statictext", undefined, getLabel('status.ready'));
        statusText.alignment = ["fill", "bottom"];

        /**
         * ステータス行に表示する
         * @param {string} statusMessage - 表示する文言
         * @returns {void}
         */
        function setStatus(statusMessage) { statusText.text = statusMessage; }

        /**
         * callMainEngine() が失敗していたら、その内容をステータス行に表示する
         * @param {string} response - callMainEngine() の戻り値
         * @returns {boolean} 失敗を表示したら true
         */
        function showCallError(response) {
            if (response.indexOf("ERR:") !== 0) return false;
            if (response === "ERR:BUSY") setStatus(getLabel('status.busy'));
            else if (response === "ERR:TIMEOUT") setStatus(getLabel('status.timeout'));
            else setStatus(labelValueText('status.error', response.substring(4)));
            return true;
        }

        /**
         * タブの中身が変わったあとにレイアウトを組み直す
         * @returns {void}
         */
        function relayout() {
            /* 表示前など、layout を呼べない状態がある / layout may be unavailable, e.g. before the palette is shown */
            try { if (stackWrap.layout) { stackWrap.layout.layout(true); } } catch (e) {}
            try { if (inspectorPalette.layout) { inspectorPalette.layout.layout(true); } } catch (e) {}
        }

        /**
         * 情報タブとメモタブを切り替える
         * @param {string} viewMode - "info" または "memo"
         * @returns {void}
         */
        function switchView(viewMode) {
            var showInfo = (viewMode === "info");
            infoRadio.value = showInfo;
            memoRadio.value = !showInfo;
            infoTab.visible = showInfo;
            memoTab.visible = !showInfo;
            relayout();
            /* 親を表示すると中の部品もすべて表示に変わるので、隠す行を隠し直す / Showing the parent shows every child, so hide the unused rows again */
            if (!showInfo) memoList.updateVisibility();
        }

        /**
         * メモタブを開き、先頭の入力欄にフォーカスする
         * @returns {void}
         */
        function showMemoView() {
            switchView("memo");
            memoList.focusFirst();
        }

        /**
         * 情報タブのメモ欄を更新する（1件ならその内容、複数なら案内）
         * @param {string[]} noteTexts - 選択オブジェクトのメモ
         * @returns {void}
         */
        function updateMemoPreview(noteTexts) {
            var nonEmptyNotes = collectNonEmptyNotes(noteTexts);
            memoPreview.text = (nonEmptyNotes.length === 1) ? nonEmptyNotes[0] : (nonEmptyNotes.length > 1 ? getLabel('memo.multiple') : "");
        }

        /**
         * メインエンジンで集計し直し、パレットに反映する（メモ欄の対象もメインエンジンに控え直す）
         * @param {boolean} [keepMemoScroll] - true ならメモタブのスクロール位置を保つ
         * @returns {boolean} 集計を反映できたら true
         */
        function refresh(keepMemoScroll) {
            setStatus(getLabel('status.busy'));
            var response = callMainEngine("wkCollect(\"" + encodeURIComponent(getLabel('status.counting')) + "\",true)");

            if (response === "NODOC") { setStatus(getLabel('status.noDoc')); clearStatValues(valueTexts); updateMemoPreview([]); loadedMemoToken = 0; memoList.setNotes([], false); return false; }
            if (showCallError(response)) return false;

            var collected = parseCollect(response);
            if (!collected) { setStatus(getLabel('status.error')); return false; }

            applyStatValues(valueTexts, collected.map);
            updateMemoPreview(collected.memoList);
            loadedMemoToken = parseInt(collected.map.memoToken, 10) || 0;
            memoList.setNotes(collected.memoList, keepMemoScroll === true);

            var selectedCount = parseInt(collected.map.selCount, 10) || 0;
            if (selectedCount > 0) {
                setStatus(getLabel('status.selectedPrefix') + selectedCount + getLabel('status.selectedSuffix'));
            } else {
                setStatus(getLabel('status.wholeDoc'));
            }
            return true;
        }

        /**
         * メモを、メモ欄を読んだときのオブジェクトに設定し、集計し直す。
         * そのあとドキュメントか選択が変わっていたら書き込まず、今の選択のメモを読み直して知らせる
         * @param {number} itemIndex - 並べ替えた選択での番号
         * @param {string} noteText - 設定するメモ
         * @returns {void}
         */
        function applyMemo(itemIndex, noteText) {
            setStatus(getLabel('status.busy'));
            var response = callMainEngine("wkApplyMemo(" + loadedMemoToken + "," + itemIndex + ",\"" + encodeURIComponent(noteText) + "\")");
            if (response === "OK") { setStatus(getLabel('status.memoApplied')); refresh(true); }
            else if (response === "NODOC") { setStatus(getLabel('status.noDoc')); }
            else if (response === "STALE") { if (refresh()) { setStatus(getLabel('status.memoStale')); } }
            else if (!showCallError(response)) { setStatus(getLabel('status.error')); }
        }

        /**
         * 集計し直してレポートをデスクトップに書き出す（ファイルはパレット側で作る。メモ欄の対象は控え直さない）
         * @returns {void}
         */
        function exportReport() {
            setStatus(getLabel('status.busy'));
            var response = callMainEngine("wkCollect(\"" + encodeURIComponent(getLabel('status.counting')) + "\",false)");
            if (response === "NODOC") { setStatus(getLabel('status.noDoc')); return; }
            if (showCallError(response)) return;

            var collected = parseCollect(response);
            if (!collected) { setStatus(getLabel('status.error')); return; }

            try {
                var reportPath = writeReportFile(collected);
                if (reportPath !== null) {
                    setStatus(getLabel('status.exportedPrefix') + reportPath);
                } else {
                    setStatus(getLabel('status.exportFailOpen'));
                }
            } catch (err) {
                setStatus(labelValueText('status.error', err));
            }
        }

        /* ボタン行 / Button row */
        var btnRowGroup = inspectorPalette.add("group");
        btnRowGroup.orientation = "row";
        btnRowGroup.alignChildren = ["fill", "center"];
        btnRowGroup.alignment = ["fill", "bottom"];

        var btnLeftGroup = btnRowGroup.add("group");
        btnLeftGroup.alignChildren = ["left", "center"];
        var btnExport = btnLeftGroup.add("button", undefined, getLabel('button.exportReport'));
        btnExport.helpTip = getLabel('tooltip.exportReport') + "\n" + getLabel('tooltip.esc');

        var spacer = btnRowGroup.add("statictext", undefined, "");
        spacer.alignment = ["fill", "fill"];
        spacer.minimumSize.width = 0;

        var btnRightGroup = btnRowGroup.add("group");
        btnRightGroup.alignChildren = ["right", "center"];
        var btnRefresh = btnRightGroup.add("button", undefined, getLabel('button.refresh'));
        btnRefresh.helpTip = getLabel('tooltip.refresh') + "\n" + getLabel('tooltip.esc');

        btnExport.onClick = exportReport;
        btnRefresh.onClick = function () { refresh(); };

        infoRadio.onClick = function () { switchView("info"); };
        memoRadio.onClick = showMemoView;

        bindPaletteKeys(inspectorPalette, {
            showInfo: function () { switchView("info"); },
            showMemo: showMemoView,
            refresh: refresh
        });

        try { inspectorPalette.opacity = PALETTE_OPACITY; } catch (e) {}

        /* フッターは、ウィンドウの大きさを決めるレイアウトより前に足す（後だと表示されない） / Add the footer before the layout that fixes the window size, or it will not show */
        addVersionFooter(inspectorPalette);
        switchView("info");

        /* 表示直後に一度集計 / Count once right after showing */
        inspectorPalette.onShow = function () {
            refresh();
        };

        return inspectorPalette;
    }

    // =========================================
    // 位置の記憶・復元 / Remember & restore location
    // =========================================

    /**
     * 前回の位置にパレットを置く（記録が無ければ中央）
     * @param {Window} inspectorPalette - パレット
     * @returns {void}
     */
    function restoreLocation(inspectorPalette) {
        try {
            var savedLocation = $.global.__selectionInspectorState.location;
            if (savedLocation && savedLocation.length === 2) {
                inspectorPalette.location = [savedLocation[0], savedLocation[1]];
            } else {
                inspectorPalette.center();
            }
        } catch (e) {
            inspectorPalette.center();
        }
    }

    /**
     * パレットの位置を常駐エンジンに控える
     * @param {Window} inspectorPalette - パレット
     * @returns {void}
     */
    function rememberLocation(inspectorPalette) {
        try {
            if (inspectorPalette.location && inspectorPalette.location.length === 2) {
                $.global.__selectionInspectorState.location = [inspectorPalette.location[0], inspectorPalette.location[1]];
            }
        } catch (e) {}
    }

    // =========================================
    // 起動 / Entry point
    // =========================================

    /**
     * パレットを表示する（開いているものがあれば閉じてから）
     * @returns {void}
     */
    function showPalette() {
        /* 多重起動防止：既存パレットがあれば閉じる / Prevent duplicates */
        if ($.global.__SelectionInspectorPalette) {
            try { $.global.__SelectionInspectorPalette.close(); } catch (e) {}
            $.global.__SelectionInspectorPalette = null;
        }

        var inspectorPalette = buildPalette();

        /* 常駐エンジンの変数に保持して GC 回避 / Keep in resident engine to avoid GC */
        $.global.__SelectionInspectorPalette = inspectorPalette;
        inspectorPalette.onClose = function () {
            rememberLocation(inspectorPalette);
            /* onClose で DOM（app.redraw など）に触れると Illustrator が落ちることがあるので触れない / Never touch the DOM in onClose; it can crash Illustrator */
            $.global.__SelectionInspectorPalette = null;
        };

        restoreLocation(inspectorPalette);
        inspectorPalette.show();
    }

    showPalette();

})();
