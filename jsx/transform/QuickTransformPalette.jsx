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
Script-ID=com.swwwitch.illustrator.QuickTransformPalette
Meta-Default-language=ja
Name=移動・複製・反転・回転を即時実行するパレット
Name[en]=Move, duplicate, flip and rotate from a palette
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.4.15
Release-Date=2026-07-03
Tags=transform,変形
X-com.swwwitch-Script-Name=QuickTransformPalette
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/QuickTransformPalette.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/QuickTransformPalette.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n277bd0865986
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/transform/QuickTransformPalette.jsx
Description-BEGIN
[ja]
選択したオブジェクトの移動・複製と反転・回転を、アイコンのクリックで即時実行する常駐パレットです。
9軸の基準点・マージン・プレビュー境界の設定はすべての操作に共通で、Option＋クリックすると複製してから変形します。
[en]
A persistent palette that moves, duplicates, flips and rotates the selection immediately on an icon click.
The nine-point reference, margin and preview-bounds settings are shared by every operation, and Option-clicking duplicates before transforming.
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
    "Version": "1.4.15",
    "Name": "移動・複製・反転・回転を即時実行するパレット",
    "X-com.swwwitch-Script-Name": "QuickTransformPalette",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/QuickTransformPalette.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/QuickTransformPalette.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n277bd0865986",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/transform/QuickTransformPalette.jsx"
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

    (function () {

    	/* すでにパレットが開いていれば前面に出して終了。$.global を触る前に判定する / If a palette is already open, bring it forward and return; checked before touching $.global */
    	try {
    		if ($.global.__quickTransformPalette) {
    			$.global.__quickTransformPalette.show();
    			$.global.__quickTransformPalette.active = true;
    			return;
    		}
    	} catch (staleReferenceError) {
    		$.global.__quickTransformPalette = null; /* 参照が無効なら作り直す / stale reference: rebuild */
    	}

    	// =========================================
    	// ユーザー設定 / User settings
    	// =========================================
    	var DEFAULT_MARGIN         = 0;     /* マージン欄の初期値（定規の単位）/ Initial margin value (in ruler units) */
    	var DEFAULT_PREVIEW_BOUNDS = true;  /* プレビュー境界チェックの初期状態 / Initial state of the preview-bounds checkbox */
    	var ROTATE_ANGLE           = 90;    /* 回転アイコンのクリックで回す角度（度）。正＝反時計回り / Angle per rotate-icon click (deg); positive = CCW */
    	var SLIDER_ANCHOR_KEY      = "__QuickTransformSliderAnchor"; /* スライダーのドラッグ中の基準点を控えるメインエンジンの $.global のキー / Main-engine $.global key that keeps the anchor during a slider drag */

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

    	var ICON_SIZE             = 30;               /* 方向・反転・回転アイコン1個の大きさ（px、両パネル共通）/ size of each direction / flip / rotate icon (px, shared) */
    	var ICON_LINE_WIDTH       = 1;                /* アイコン内の線画の線幅（ボタン枠・9軸グリッドと同じ1）/ stroke width of the line art inside each icon */
    	var ICON_GAP              = 7;                /* 反転・回転アイコンどうしの間隔 / gap between flip/rotate icons */
    	var ICON_COLUMNS_PER_ROW  = 2;                /* 反転・回転アイコンを何個ごとに改行するか / flip/rotate icons per row before wrapping */
    	var CROSS_GAP             = 2;                /* 方向ボタン（十字）どうしの間隔 / gap between direction buttons */
    	var GROUP_SPACING         = 12;               /* アイコン群と9軸ウィジェットの間隔 / gap between the icon grid and the anchor widget */
    	var LABEL_FIELD_SPACING   = 4;                /* ラベルと入力欄の間隔（既定は広すぎる）/ gap between a label and its field (the default looks too wide) */
    	var SLIDER_ROW_SPACING    = 6;                /* 角度表示とスライダーの間隔 / gap between the angle readout and the slider */
    	var ANGLE_LABEL_WIDTH     = 40;               /* 角度表示の幅 / width of the angle readout */
    	var SLIDER_WIDTH          = 120;              /* 回転スライダーの幅 / rotate slider width */
    	var SLIDER_ROW_HEIGHT     = 18;               /* 角度表示とスライダーの高さ / height of the angle readout and the slider */
    	var FIELD_CHARS           = 3;                /* 数値入力欄の文字数 / width of numeric fields */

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

    	var LABELS = {
    		dialog: {
    			title: { ja: "クイック変形", en: "Quick Transform" }
    		},
    		panel: {
    			direction: { ja: "移動・複製", en: "Move / Duplicate" },
    			flip: { ja: "反転・回転", en: "Flip / Rotate" },
    			options: { ja: "オプション", en: "Options" }
    		},
    		direction: {
    			up:    { ja: "上", en: "Up" },
    			left:  { ja: "左", en: "Left" },
    			right: { ja: "右", en: "Right" },
    			down:  { ja: "下", en: "Down" }
    		},
    		fieldLabel: {
    			margin: { ja: "マージン", en: "Margin" }
    		},
    		checkbox: {
    			previewBounds: { ja: "プレビュー境界", en: "Preview bounds" }
    		},
    		tooltip: {
    			flipHorizontal: { ja: "選択を水平方向に反転（基準点が基点）／ Option＋クリックで複製", en: "Flip the selection horizontally (about the anchor point) / Option-click to duplicate" },
    			flipVertical: { ja: "選択を垂直方向に反転（基準点が基点）／ Option＋クリックで複製", en: "Flip the selection vertically (about the anchor point) / Option-click to duplicate" },
    			rotateCCW: { ja: "選択を反時計回りに90°回転（基準点が基点）／ Option＋クリックで複製", en: "Rotate the selection 90° counterclockwise (about the anchor point) / Option-click to duplicate" },
    			rotateCW: { ja: "選択を時計回りに90°回転（基準点が基点）／ Option＋クリックで複製", en: "Rotate the selection 90° clockwise (about the anchor point) / Option-click to duplicate" },
    			anchor: { ja: "基準点（反転・回転の基点）", en: "Anchor point (pivot for flip / rotate)" },
    			moveDuplicate: { ja: "クリックで移動／ Option＋クリックで複製", en: "Click to move / Option-click to duplicate" },
    			duplicateInPlace: { ja: "複製", en: "Duplicate" },
    			rotateSlider: { ja: "スライダーで回転（-180〜180°・15°刻み／Shift＝90°刻み、正＝反時計回り、基準点が基点）", en: "Rotate with the slider (-180 to 180°, 15° steps / Shift = 90° steps, positive = CCW, about the anchor point)" },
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
    			selectObjects: { ja: "オブジェクトを選択してください。", en: "Select one or more objects." },
    			partial: { ja: "%1 個のオブジェクトを変更できませんでした。", en: "%1 object(s) could not be changed." },
    			failed: { ja: "変更できませんでした。", en: "Could not change the selection." }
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

    	var FALLBACK_RULER_UNIT_INDEX = 2; /* 判別できないときは pt 扱い / Fall back to pt */

    	// =========================================
    	// 状態 / State
    	// =========================================
    	/* パレット本体は $.global.__quickTransformPalette に持たせる（IIFE 内の var では GC される）/ The palette itself lives on $.global.__quickTransformPalette (an IIFE-local var would be garbage-collected) */
    	var isBusy = false;              /* 委譲の再入防止 / Re-entrancy guard for delegation */
    	var pivotAnchorWidget = null;    /* 基準点（9軸）のウィジェット。値は getAnchorWidgetIndex() で 0..8 を行優先（0=左上, 4=中央, 8=右下）/ 9-axis anchor widget; getAnchorWidgetIndex() gives 0..8 row-major (0=top-left, 4=center, 8=bottom-right) */
    	var readTransformOptions = null; /* buildOptionsPanel() が公開する設定読取り関数（未生成の間は null）/ Settings reader published by buildOptionsPanel() (null until built) */

    	// =========================================
    	// worker（メインエンジンで実行する DOM 処理）/ Worker (DOM work run on the main engine)
    	// 注意: JSDoc・行コメント（//）禁止・/* */ のみ・各文はセミコロンで終える（toString が改行を消すため）
    	// Note: no JSDoc, no // comments, /* */ only, end every statement with ';' (toString strips newlines)
    	// =========================================
    	/* 選択に対して移動・複製を1回実行する（アイコンのクリックで即時適用）/ Apply the move/duplicate once to the selection (immediate on icon click) */
    	function workerApply(options) {
    		if (app.documents.length === 0) { return "NODOC"; };
    		var docSelection = app.activeDocument.selection;
    		if (!docSelection || docSelection.length === 0) { return "NOSEL"; };
    		try {
    			var selectionSize = workerSelectionSize(docSelection, options.usePreviewBounds);
    			/* 選択はあるが1つも境界を測れなかった場合は何もせず抜ける / Bail out when there is a selection but nothing could be measured */
    			if (!selectionSize) { return "NOBOUNDS"; };
    			var offset = workerOffset(options.direction, selectionSize.width, selectionSize.height, options.marginPt);
    			var buildResult = workerBuild(docSelection, offset, options.duplicate);
    			var createdItems = buildResult.items;
    			/* 複製時は元の選択を外し、生成した複製だけを選択状態にする / On duplicate, deselect the originals and select only the created copies */
    			if (options.duplicate && createdItems.length > 0) {
    				try { app.activeDocument.selection = createdItems; } catch (selectionError) {};
    			};
    			app.redraw();
    			/* Report how many items could not be duplicated or moved */
    			return (buildResult.failedCount > 0) ? ("PARTIAL:" + buildResult.failedCount) : "OK";
    		} catch (e) {
    			return "ERR:" + e;
    		};
    	};

    	/* 選択範囲全体のサイズを求める。境界を取れない項目（ロック・非表示・ガイド等）は読み飛ばし、1つも測れなければ null を返す */
    	/* Get the overall size of the selection; skip items whose bounds fail (locked, hidden, guides, ...) and return null if nothing could be measured */
    	function workerSelectionSize(items, usePreviewBounds) {
    		var minLeft = null, maxRight = null, minBottom = null, maxTop = null;
    		for (var i = 0; i < items.length; i++) {
    			try {
    				var bounds = usePreviewBounds ? items[i].visibleBounds : items[i].geometricBounds;
    				if (minLeft === null || bounds[0] < minLeft) { minLeft = bounds[0]; };
    				if (maxTop === null || bounds[1] > maxTop) { maxTop = bounds[1]; };
    				if (maxRight === null || bounds[2] > maxRight) { maxRight = bounds[2]; };
    				if (minBottom === null || bounds[3] < minBottom) { minBottom = bounds[3]; };
    			} catch (boundsError) {};
    		};
    		if (minLeft === null) { return null; };
    		return { width: maxRight - minLeft, height: maxTop - minBottom };
    	};

    	/* 方向キーを1ステップの移動量（dx, dy）へ変換。幅／高さにマージンを加算 / Convert a direction key to a one-step offset, adding margin */
    	function workerOffset(direction, width, height, margin) {
    		if (direction === "up") { return [0, height + margin]; };
    		if (direction === "down") { return [0, -(height + margin)]; };
    		if (direction === "left") { return [-(width + margin), 0]; };
    		if (direction === "right") { return [width + margin, 0]; };
    		return [0, 0];
    	};

    	/* 複製（またはそのまま）を1つ分だけ移動し、対象になった項目の配列と失敗した数を返す。複製・移動できない項目は読み飛ばす */
    	/* Move by one step (duplicating or not) and return the affected items and the failure count; skip items that cannot be duplicated or moved */
    	/* 複製できた項目は移動に失敗しても配列へ入れる（選択から漏れて置き去りにならないように）*/
    	/* A copy that was created is kept in the array even if the move fails, so it is not left behind outside the selection */
    	function workerBuild(items, offset, shouldDuplicate) {
    		var createdItems = [];
    		var failedCount = 0;
    		for (var i = 0; i < items.length; i++) {
    			try {
    				var target = shouldDuplicate ? items[i].duplicate() : items[i];
    				createdItems.push(target);
    				target.translate(offset[0], offset[1]);
    			} catch (buildError) { failedCount++; };
    		};
    		return { items: createdItems, failedCount: failedCount };
    	};

    	/* 委譲する worker 関数の全登録（追加漏れ防止）/ All worker functions to delegate (avoid missing registrations) */
    	var WORKER_FUNCTIONS = [workerApply, workerSelectionSize, workerOffset, workerBuild];

    	// =========================================
    	// BridgeTalk 委譲 / BridgeTalk delegation
    	// =========================================
    	/**
    	 * 関数のソースから宣言行〜閉じ括弧行だけを切り出す
    	 * ExtendScript の toString() は改行を CR で返し、周辺のコメント断片まで巻き込むことがあるため、
    	 * 行区切りを LF に正規化したうえで関数本体だけを取り出す
    	 * @param {function} targetFunction - 文字列化する関数
    	 * @returns {string} 関数宣言だけのソース文字列
    	 */
    	function sliceFunctionSource(targetFunction) {
    		var lines = String(targetFunction).replace(/\r\n?/g, "\n").split("\n");
    		var firstIndex = -1;
    		var lastIndex = -1;
    		for (var i = 0; i < lines.length; i++) {
    			if (firstIndex < 0 && /^\s*function\s/.test(lines[i])) { firstIndex = i; }
    			if (firstIndex >= 0 && /^\s*\}[;\s]*$/.test(lines[i])) { lastIndex = i; }
    		}
    		if (firstIndex < 0) { return String(targetFunction); }
    		if (lastIndex < firstIndex) {
    			/* 1行で書かれた関数は、その行だけを取り出す / A function written on one line: keep just that line */
    			return /\}[;\s]*$/.test(lines[firstIndex]) ? lines[firstIndex] : lines.slice(firstIndex).join("\n");
    		}
    		return lines.slice(firstIndex, lastIndex + 1).join("\n");
    	}

    	/**
    	 * worker 関数群をソース文字列に連結する
    	 * @returns {string} 連結したソース文字列
    	 */
    	function buildWorkerSource() {
    		var source = "";
    		for (var i = 0; i < WORKER_FUNCTIONS.length; i++) {
    			source += sliceFunctionSource(WORKER_FUNCTIONS[i]) + "\n";
    		}
    		return source;
    	}

    	/* タイムアウトのあと、遅れて届く結果を待つ上限（ミリ秒）。待つあいだは次の処理を送らない（押し直しで二重に複製・移動しないため）
    	   How long to wait for a late result after a timeout (ms); nothing more is sent meanwhile, so pressing again never duplicates or moves twice */
    	var LATE_RESULT_WAIT_MS = 120000;
    	/* 遅れて届く結果を待っている期限（0 なら待っていない）/ Deadline while waiting for a late result (0 = not waiting) */
    	var lateResultDeadline = 0;

    	/**
    	 * メインエンジン（#targetengine 指定なし）へコードを送って同期実行する
    	 * 同期 send なので isBusy による再入防止が有効に働く。タイムアウトしたあとは、遅れて結果が届くまで（上限 LATE_RESULT_WAIT_MS）送らずに "BUSY" を返す
    	 * @param {string} bodyCode - メインエンジンで評価するコード
    	 * @returns {string} 結果マーカー（"OK" / "NODOC" / "NOSEL" / "NOBOUNDS" / "BUSY" / "ERR:..."）
    	 */
    	function sendToMainEngine(bodyCode) {
    		if (lateResultDeadline > (new Date()).getTime()) { return "BUSY"; }
    		lateResultDeadline = 0;
    		var resultHolder = { result: null };
    		try {
    			var bridge = new BridgeTalk();
    			bridge.target = BridgeTalk.appSpecifier;
    			bridge.body = bodyCode;
    			/* 遅れて届いた結果でも待ちを解く / a late result also ends the wait */
    			bridge.onResult = function (message) { resultHolder.result = String(message.body); lateResultDeadline = 0; };
    			bridge.onError = function (message) {
    				resultHolder.result = "ERR:" + String(message.body);
    				lateResultDeadline = 0;
    				try { $.writeln(SCRIPT_NAME + " BridgeTalk error: " + message.body); } catch (e) {}
    			};
    			bridge.send(10); /* 完了まで待つ / wait for completion */
    			if (resultHolder.result === null) {
    				/* メインエンジンはまだ処理を続けている / the main engine is still working */
    				lateResultDeadline = (new Date()).getTime() + LATE_RESULT_WAIT_MS;
    				resultHolder.result = "ERR:timeout";
    			}
    		} catch (bridgeError) {
    			/* BridgeTalk が使えない環境ではこのエンジンで直接実行。worker の戻り値をそのまま結果にする（値を返さない body は "OK" 扱い）*/
    			/* Fallback: run directly in this engine, keeping the worker's own return value (a body that returns nothing counts as "OK") */
    			try {
    				var evalResult = eval(bodyCode);
    				resultHolder.result = (evalResult === undefined) ? "OK" : String(evalResult);
    			} catch (evalError) {
    				resultHolder.result = "ERR:" + evalError;
    			}
    		}
    		return resultHolder.result;
    	}

    	/**
    	 * オプションを JS オブジェクトリテラル文字列へ変換する
    	 * @param {{direction: string, marginPt: number, duplicate: boolean, usePreviewBounds: boolean}} options - 変換するオプション
    	 * @returns {string} オブジェクトリテラル文字列
    	 */
    	function optionsLiteral(options) {
    		return "{" +
    			"direction:'" + options.direction + "'," +
    			"marginPt:" + options.marginPt + "," +
    			"duplicate:" + (options.duplicate ? "true" : "false") + "," +
    			"usePreviewBounds:" + (options.usePreviewBounds ? "true" : "false") +
    		"}";
    	}

    	/**
    	 * 移動・複製の即時実行をメインエンジンへ委譲する
    	 * @param {{direction: string, marginPt: number, duplicate: boolean, usePreviewBounds: boolean}} options - 実行オプション
    	 * @returns {string} 結果マーカー（"OK" / "NODOC" / "NOSEL" / "NOBOUNDS" / "PARTIAL:数" / "BUSY" / "ERR:..."）
    	 */
    	function delegateApply(options) {
    		var payload = buildWorkerSource() + "workerApply(" + optionsLiteral(options) + ");";
    		return sendToMainEngine('eval(decodeURIComponent("' + encodeURIComponent(payload) + '"));');
    	}

    	// =========================================
    	// 反転・回転の委譲（メインエンジンで DOM を変形）/ Flip & rotate delegation (transform the DOM on the main engine)
    	// =========================================
    	/**
    	 * 選択を、9軸の基準点を基点に1回の合成行列で変形する（可視／幾何境界の測定→基準点→変形→マージン→再描画）
    	 * matrixCode が matrix を組み立てる。境界が取れない／変形できない項目（ロック・非表示・ガイド等）は読み飛ばす
    	 * duplicate=true のときは変形前に選択を複製し、複製側だけを変形して新しい選択にする（Option＋クリック）
    	 * マージンは変形後に基準点から中心の反対方向へ平行移動して足す（中心基点＝index 4 では 0 になり無視される）
    	 * @param {string} matrixCode - matrix を組み立てるコード片（anchorX / anchorY を参照できる）
    	 * @param {boolean} duplicate - true で複製してから変形する
    	 * @param {number} marginPt - 変形後に足す余白（pt）
    	 * @param {boolean} usePreviewBounds - true で可視境界、false で幾何境界から基準点を測る
    	 * @param {string} [anchorMode] - "store"＝測った基準点をメインエンジンに控える／"reuse"＝控えた基準点を使う（スライダーのドラッグ用）。省略で毎回測る
    	 * @returns {string} sendToMainEngine の結果マーカー（"BUSY" なら送っていない）
    	 */
    	function btTransformSelection(matrixCode, duplicate, marginPt, usePreviewBounds, anchorMode) {
    		var dupFlag = duplicate ? 'true' : 'false';
    		var boundsProp = usePreviewBounds ? 'visibleBounds' : 'geometricBounds';
    		var anchorIndex = pivotAnchorWidget ? getAnchorWidgetIndex(pivotAnchorWidget) : 4;
    		var col = anchorIndex % 3;
    		var row = Math.floor(anchorIndex / 3);
    		var marginOffset = getAnchorMarginOffset(marginPt);
    		var marginX = marginOffset.x;
    		var marginY = marginOffset.y;
    		/* スライダーのドラッグ中は最初の基準点を使い続ける（回すたびに測り直すと、回った境界から基点がずれていく）
    		   While dragging the slider, keep the anchor measured at drag start (re-measuring the rotated bounds would drift the pivot) */
    		var anchorKeepCode = '';
    		var anchorResetCode = '';
    		if (anchorMode === 'store') {
    			anchorResetCode = '$.global["' + SLIDER_ANCHOR_KEY + '"]=null;'; /* 測れなかったときに前のドラッグの基準点を使わない / never reuse a previous drag's anchor when measuring fails */
    			anchorKeepCode = '$.global["' + SLIDER_ANCHOR_KEY + '"]=[anchorX,anchorY];';
    		} else if (anchorMode === 'reuse') {
    			anchorKeepCode = 'var keptAnchor=$.global["' + SLIDER_ANCHOR_KEY + '"];if(keptAnchor){anchorX=keptAnchor[0];anchorY=keptAnchor[1];}';
    		}
    		/* 入れ子三項は ExtendScript が左結合で誤評価するため右結合を括弧で明示（無いと左＝中央・上＝中央になる）/ Parenthesize nested ternaries; ExtendScript misparses them left-associatively (else left==center, top==center) */
    		var anchorXExpr = (col === 0) ? "left" : ((col === 1) ? "((left+right)/2)" : "right");
    		var anchorYExpr = (row === 0) ? "top" : ((row === 1) ? "((top+bottom)/2)" : "bottom");
    		/* 最後の式 transformResult が結果マーカーになる（OK / NODOC / NOSEL / NOBOUNDS / PARTIAL:失敗数）
    		   The trailing expression transformResult is the result marker (OK / NODOC / NOSEL / NOBOUNDS / PARTIAL:count) */
    		var body = anchorResetCode +
    			'var transformResult="NODOC",transformFailed=0;' +
    			'if(app.documents.length>0){' +
    			'var doc=app.activeDocument,selection=doc.selection;transformResult="NOSEL";' +
    			'if(selection&&selection.length>0){' +
    			'var left=Infinity,top=-Infinity,right=-Infinity,bottom=Infinity,measured=false;transformResult="NOBOUNDS";' +
    			'for(var i=0;i<selection.length;i++){try{var b=selection[i].' + boundsProp + ';if(b[0]<left)left=b[0];if(b[1]>top)top=b[1];if(b[2]>right)right=b[2];if(b[3]<bottom)bottom=b[3];measured=true;}catch(e){}}' +
    			'if(measured){' +
    			'var anchorX=' + anchorXExpr + ',anchorY=' + anchorYExpr + ';' + anchorKeepCode +
    			'var matrix=app.getIdentityMatrix();' + matrixCode +
    			'var targets=[];' +
    			'if(' + dupFlag + '){for(var i=0;i<selection.length;i++){try{targets.push(selection[i].duplicate());}catch(e){transformFailed++;}}}else{for(var i=0;i<selection.length;i++){targets.push(selection[i]);}}' +
    			'for(var i=0;i<targets.length;i++){try{targets[i].transform(matrix,true,true,true,true,1,Transformation.DOCUMENTORIGIN);}catch(e){transformFailed++;}}' +
    			'var marginX=' + marginX + ',marginY=' + marginY + ';' +
    			'if(marginX!==0||marginY!==0){for(var i=0;i<targets.length;i++){try{targets[i].translate(marginX,marginY);}catch(e){}}}' +
    			'if(' + dupFlag + '){try{doc.selection=targets;}catch(e){}}' +
    			'app.redraw();' +
    			'transformResult=(transformFailed>0)?("PARTIAL:"+transformFailed):"OK";' +
    			'}}}' +
    			'transformResult;';
    		return sendToMainEngine(body);
    	}

    	/**
    	 * 9軸の基準点から、余白を足す向きの移動量を返す（基準点から中心の反対方向。中心では 0）
    	 * @param {number} marginPt - 余白（pt）
    	 * @returns {{x: number, y: number}} 移動量（pt）
    	 */
    	function getAnchorMarginOffset(marginPt) {
    		var anchorIndex = pivotAnchorWidget ? getAnchorWidgetIndex(pivotAnchorWidget) : 4;
    		var col = anchorIndex % 3;
    		var row = Math.floor(anchorIndex / 3);
    		var margin = Number(marginPt) || 0;
    		return {
    			x: ((col === 0) ? -1 : ((col === 2) ? 1 : 0)) * margin,
    			y: ((row === 0) ? 1 : ((row === 2) ? -1 : 0)) * margin
    		};
    	}

    	/**
    	 * 選択を、基準点に応じた向きに余白の分だけ平行移動する（スライダーを離したときに1回だけ足す）
    	 * @param {number} marginPt - 余白（pt）
    	 * @returns {void}
    	 */
    	function btTranslateSelectionByMargin(marginPt) {
    		var marginOffset = getAnchorMarginOffset(marginPt);
    		if (marginOffset.x === 0 && marginOffset.y === 0) { return; }
    		var body = '' +
    			'if(app.documents.length>0){' +
    			'var selection=app.activeDocument.selection;' +
    			'if(selection&&selection.length>0){' +
    			'for(var i=0;i<selection.length;i++){try{selection[i].translate(' + marginOffset.x + ',' + marginOffset.y + ');}catch(e){}}' +
    			'app.redraw();' +
    			'}}';
    		sendToMainEngine(body);
    	}

    	/**
    	 * 選択を、9軸の基準点を基点に反転する（水平＝-100,100／垂直＝100,-100）
    	 * 係数は数値化して埋め込む（'1-' + (-1) だと "1--1" になりデクリメント解釈で構文エラーになるため）
    	 * @param {number} scaleX - X 方向の倍率（%）
    	 * @param {number} scaleY - Y 方向の倍率（%）
    	 * @param {boolean} duplicate - true で複製してから反転する
    	 * @param {number} marginPt - 反転後に足す余白（pt）
    	 * @param {boolean} usePreviewBounds - true で可視境界から基準点を測る
    	 * @returns {string} sendToMainEngine の結果マーカー
    	 */
    	function btFlipSelection(scaleX, scaleY, duplicate, marginPt, usePreviewBounds) {
    		var scaleFractionX = Number(scaleX) / 100; /* -1 or 1 */
    		var scaleFractionY = Number(scaleY) / 100;
    		return btTransformSelection(
    			'matrix.mValueA=' + scaleFractionX + ';matrix.mValueD=' + scaleFractionY + ';' +
    			'matrix.mValueTX=anchorX*' + (1 - scaleFractionX) + ';matrix.mValueTY=anchorY*' + (1 - scaleFractionY) + ';',
    			duplicate, marginPt, usePreviewBounds
    		);
    	}

    	/**
    	 * 選択を、9軸の基準点を基点に回転する
    	 * @param {number} angleDegrees - 回転角（度）。正＝反時計回り／負＝時計回り
    	 * @param {boolean} duplicate - true で複製してから回転する
    	 * @param {number} marginPt - 回転後に足す余白（pt）
    	 * @param {boolean} usePreviewBounds - true で可視境界から基準点を測る
    	 * @param {string} [anchorMode] - "store"／"reuse"（btTransformSelection を参照）。省略で毎回測る
    	 * @returns {string} sendToMainEngine の結果マーカー（"BUSY" なら送っていない）
    	 */
    	function btRotateSelection(angleDegrees, duplicate, marginPt, usePreviewBounds, anchorMode) {
    		var radians = Number(angleDegrees) * Math.PI / 180;
    		var cosAngle = Math.cos(radians);
    		var sinAngle = Math.sin(radians);
    		var oneMinusCos = 1 - cosAngle;   /* 係数は数値化（"1--0.7" のような構文エラーを避ける）/ Precompute to avoid "1--0.7"-style syntax errors */
    		return btTransformSelection(
    			'matrix.mValueA=' + cosAngle + ';matrix.mValueB=' + sinAngle + ';matrix.mValueC=' + (-sinAngle) + ';matrix.mValueD=' + cosAngle + ';' +
    			'matrix.mValueTX=anchorX*' + oneMinusCos + '+anchorY*' + sinAngle + ';' +
    			'matrix.mValueTY=anchorY*' + oneMinusCos + '-anchorX*' + sinAngle + ';',
    			duplicate, marginPt, usePreviewBounds, anchorMode
    		);
    	}

    	// =========================================
    	// 配色 / Colors
    	// =========================================
    	/* アイコンの配色（initIconColors() で UI 明暗から設定）/ Icon colors (set from the light/dark UI in initIconColors()) */
    	var iconColor, iconBorderColor, iconBaseBg, iconHoverBg;

    	/**
    	 * UI 明度（0..1）を取得する
    	 * @returns {number} 0〜1 にクランプした明度（取得失敗時は 0＝暗い側）
    	 */
    	function getUIBrightness() {
    		try {
    			var brightness = app.preferences.getRealPreference("uiBrightness");
    			if (brightness < 0) { brightness = 0; }
    			if (brightness > 1) { brightness = 1; }
    			return brightness;
    		} catch (e) {
    			return 0;
    		}
    	}

    	/**
    	 * UI が明るいテーマかを判定する
    	 * @returns {boolean} 明るいテーマなら true（取得失敗時は false＝暗い側）
    	 */
    	function isLightUI() {
    		return !isDarkUI();
    	}

    	/**
    	 * グレーの RGBA を作る
    	 * @param {number} value - 明度（0..1 にクランプ）
    	 * @returns {number[]} [r, g, b, a] の配列
    	 */
    	function grayColor(value) {
    		if (value < 0) { value = 0; }
    		if (value > 1) { value = 1; }
    		return [value, value, value, 1];
    	}

    	/**
    	 * UI の明暗に合わせてアイコン色・背景色・枠線を決める（showPalette() から呼ぶ）
    	 * @returns {void}
    	 */
    	function initIconColors() {
    		var lightUI = isLightUI();
    		var uiBrightness = getUIBrightness();
    		iconColor       = lightUI ? [0.25, 0.25, 0.25, 1] : [0.85, 0.85, 0.85, 1];
    		/* ライトは薄いグレーの枠、ダークは背景より少し明るいグレーの枠でボタンの輪郭を出す / Light: light gray border; dark: gray slightly brighter than the background so the edge shows */
    		iconBorderColor = lightUI ? [0.65, 0.65, 0.65, 1] : [0.45, 0.45, 0.45, 1];
    		iconBaseBg      = lightUI ? grayColor(uiBrightness)        : [0.28, 0.28, 0.28, 1];
    		/* マウスオーバー時の背景（ライトは少し暗く、ダークは少し明るく）/ Hover background (slightly darker in light, lighter in dark) */
    		iconHoverBg     = lightUI ? grayColor(uiBrightness - 0.10) : [0.38, 0.38, 0.38, 1];
    	}

    	// =========================================
    	// 描画ヘルパー / Drawing helpers
    	// =========================================
    	/**
    	 * 正方形のパスを作る（塗り／線は呼び出し側で行う）
    	 * @param {ScriptUIGraphics} graphics - 描画対象のグラフィックス
    	 * @param {number} x - 左端
    	 * @param {number} y - 上端
    	 * @param {number} size - 一辺の長さ
    	 * @returns {void}
    	 */
    	function squarePath(graphics, x, y, size) {
    		graphics.newPath();
    		graphics.moveTo(x, y);
    		graphics.lineTo(x + size, y);
    		graphics.lineTo(x + size, y + size);
    		graphics.lineTo(x, y + size);
    		graphics.closePath();
    	}

    	/**
    	 * 3点の三角形を塗り or 線で描く
    	 * @param {ScriptUIGraphics} graphics - 描画対象のグラフィックス
    	 * @param {Array<number[]>} points - 頂点3つの [x, y] 配列
    	 * @param {number[]} color - RGBA の配列
    	 * @param {boolean} fill - true で塗り、false で輪郭線
    	 * @returns {void}
    	 */
    	function drawTriangle(graphics, points, color, fill) {
    		graphics.newPath();
    		graphics.moveTo(points[0][0], points[0][1]);
    		graphics.lineTo(points[1][0], points[1][1]);
    		graphics.lineTo(points[2][0], points[2][1]);
    		graphics.closePath();
    		if (fill) {
    			graphics.fillPath(graphics.newBrush(graphics.BrushType.SOLID_COLOR, color));
    		} else {
    			graphics.strokePath(graphics.newPen(graphics.PenType.SOLID_COLOR, color, ICON_LINE_WIDTH));
    		}
    	}

    	/**
    	 * 水平または垂直の点線を描く
    	 * @param {ScriptUIGraphics} graphics - 描画対象のグラフィックス
    	 * @param {number} x1 - 始点 X
    	 * @param {number} y1 - 始点 Y
    	 * @param {number} x2 - 終点 X
    	 * @param {number} y2 - 終点 Y
    	 * @param {number[]} color - RGBA の配列
    	 * @returns {void}
    	 */
    	function drawDottedLine(graphics, x1, y1, x2, y2, color) {
    		var pen = graphics.newPen(graphics.PenType.SOLID_COLOR, color, ICON_LINE_WIDTH);
    		var isHorizontal = (y1 === y2);
    		var totalLength = isHorizontal ? (x2 - x1) : (y2 - y1);
    		var dashStep = 3;

    		for (var pos = 0; pos < totalLength; pos += dashStep) {
    			graphics.newPath();
    			if (isHorizontal) {
    				graphics.moveTo(x1 + pos, y1);
    				graphics.lineTo(Math.min(x1 + pos + 1.5, x2), y1);
    			} else {
    				graphics.moveTo(x1, y1 + pos);
    				graphics.lineTo(x1, Math.min(y1 + pos + 1.5, y2));
    			}
    			graphics.strokePath(pen);
    		}
    	}

    	/**
    	 * 円弧を線分で近似して1本の連続パスで描く（継ぎ目が出ないよう単一パスにする）
    	 * @param {ScriptUIGraphics} graphics - 描画対象のグラフィックス
    	 * @param {number[]} color - RGBA の配列
    	 * @param {number} centerX - 中心 X
    	 * @param {number} centerY - 中心 Y
    	 * @param {number} radius - 半径
    	 * @param {number} startDeg - 開始角（度）
    	 * @param {number} endDeg - 終了角（度）
    	 * @param {number} mirrorSign - 1 でそのまま、-1 で X をミラー
    	 * @returns {void}
    	 */
    	function strokeArc(graphics, color, centerX, centerY, radius, startDeg, endDeg, mirrorSign) {
    		var segments = Math.max(8, Math.round(Math.abs(endDeg - startDeg) / 5));
    		graphics.newPath();
    		for (var i = 0; i <= segments; i++) {
    			var rad = (startDeg + (endDeg - startDeg) * (i / segments)) * Math.PI / 180;
    			var x = centerX + mirrorSign * radius * Math.cos(rad);
    			var y = centerY + radius * Math.sin(rad);
    			if (i === 0) { graphics.moveTo(x, y); } else { graphics.lineTo(x, y); }
    		}
    		graphics.strokePath(graphics.newPen(graphics.PenType.SOLID_COLOR, color, ICON_LINE_WIDTH));
    	}

    	/**
    	 * 円弧に沿って四角い点線を描く
    	 * @param {ScriptUIGraphics} graphics - 描画対象のグラフィックス
    	 * @param {number[]} color - RGBA の配列
    	 * @param {number} centerX - 中心 X
    	 * @param {number} centerY - 中心 Y
    	 * @param {number} radius - 半径
    	 * @param {number} startDeg - 開始角（度）
    	 * @param {number} endDeg - 終了角（度）
    	 * @param {number} mirrorSign - 1 でそのまま、-1 で X をミラー
    	 * @returns {void}
    	 */
    	function drawDottedArc(graphics, color, centerX, centerY, radius, startDeg, endDeg, mirrorSign) {
    		var pen = graphics.newPen(graphics.PenType.SOLID_COLOR, color, ICON_LINE_WIDTH);
    		var stepDeg = 13;
    		var dashHalf = 0.9;

    		for (var deg = startDeg; deg <= endDeg; deg += stepDeg) {
    			var rad = deg * Math.PI / 180;
    			var x = centerX + mirrorSign * radius * Math.cos(rad);
    			var y = centerY + radius * Math.sin(rad);
    			var tangentX = mirrorSign * Math.sin(rad);
    			var tangentY = -Math.cos(rad);

    			graphics.newPath();
    			graphics.moveTo(x - tangentX * dashHalf, y - tangentY * dashHalf);
    			graphics.lineTo(x + tangentX * dashHalf, y + tangentY * dashHalf);
    			graphics.strokePath(pen);
    		}
    	}

    	/**
    	 * 右向き矢印の1点を、方向キーに合わせて回転する
    	 * @param {string} directionKey - "up" / "left" / "right" / "down"
    	 * @param {number} x - 回転前の X
    	 * @param {number} y - 回転前の Y
    	 * @returns {number[]} 回転後の [x, y]
    	 */
    	function transformArrowPoint(directionKey, x, y) {
    		if (directionKey === 'left') { return [-x, y]; }
    		if (directionKey === 'down') { return [-y, x]; }
    		if (directionKey === 'up')   { return [y, -x]; }
    		return [x, y]; /* right */
    	}

    	/**
    	 * 方向キーの矢印を白抜き（アウトライン）で描画する
    	 * @param {ScriptUIGraphics} graphics - 描画対象のグラフィックス
    	 * @param {string} directionKey - "up" / "left" / "right" / "down"
    	 * @param {number} width - ボタンの幅
    	 * @param {number} height - ボタンの高さ
    	 * @param {number[]} color - RGBA の配列
    	 * @returns {void}
    	 */
    	function drawArrow(graphics, directionKey, width, height, color) {
    		var iconSize = Math.min(width, height);
    		var tip = iconSize * 0.32;
    		var shaft = iconSize * 0.11;
    		var headHalf = iconSize * 0.27;       /* 矢じりの半分の高さ（大きめ）/ half height of the arrowhead (larger) */
    		var headBase = tip - iconSize * 0.34; /* 矢じりの付け根（長め）/ base of the arrowhead (longer) */
    		var basePoints = [
    			[-tip, -shaft], [headBase, -shaft], [headBase, -headHalf],
    			[tip, 0],
    			[headBase, headHalf], [headBase, shaft], [-tip, shaft]
    		];
    		var centerX = width / 2, centerY = height / 2;
    		graphics.newPath();
    		for (var i = 0; i < basePoints.length; i++) {
    			var point = transformArrowPoint(directionKey, basePoints[i][0], basePoints[i][1]);
    			if (i === 0) { graphics.moveTo(centerX + point[0], centerY + point[1]); }
    			else { graphics.lineTo(centerX + point[0], centerY + point[1]); }
    		}
    		graphics.closePath();
    		/* 白抜き：塗らずに輪郭線だけ描く / Knockout: stroke the outline only, no fill */
    		graphics.strokePath(graphics.newPen(graphics.PenType.SOLID_COLOR, color, ICON_LINE_WIDTH));
    	}

    	/**
    	 * 複製アイコン（重なる2つの四角。奥＝右上・手前＝左下）を白抜きで描画する
    	 * @param {ScriptUIGraphics} graphics - 描画対象のグラフィックス
    	 * @param {number} width - ボタンの幅
    	 * @param {number} height - ボタンの高さ
    	 * @param {number[]} color - 線の RGBA
    	 * @param {number[]} backgroundColor - 手前の四角の下の奥線を消す背景色の RGBA
    	 * @returns {void}
    	 */
    	function drawDuplicateGlyph(graphics, width, height, color, backgroundColor) {
    		var squareSize = Math.min(width, height) * 0.40;
    		var shift = squareSize * 0.36;              /* 2枚のずらし量 / Offset between the two squares */
    		var pairSize = squareSize + shift;
    		var left = Math.round((width - pairSize) / 2);
    		var top = Math.round((height - pairSize) / 2);
    		var backX = left + shift, backY = top;      /* 奥の四角（右上）/ Back square (upper-right) */
    		var frontX = left, frontY = top + shift;    /* 手前の四角（左下）/ Front square (lower-left) */
    		var pen = graphics.newPen(graphics.PenType.SOLID_COLOR, color, ICON_LINE_WIDTH);

    		/* 奥の四角を輪郭線で描く / Outline the back square */
    		squarePath(graphics, backX, backY, squareSize);
    		graphics.strokePath(pen);

    		/* 手前の四角の内側を背景色で塗り、奥の線を消してから輪郭を描く / Fill the front square with the background to erase the back lines, then outline it */
    		if (backgroundColor) {
    			squarePath(graphics, frontX, frontY, squareSize);
    			graphics.fillPath(graphics.newBrush(graphics.BrushType.SOLID_COLOR, backgroundColor));
    		}
    		squarePath(graphics, frontX, frontY, squareSize);
    		graphics.strokePath(pen);
    	}

    	/**
    	 * 反転アイコン（軸の点線＋向かい合う三角形）を描画する
    	 * @param {ScriptUIGraphics} graphics - 描画対象のグラフィックス
    	 * @param {string} iconType - "flipHorizontal" または "flipVertical"
    	 * @param {number} width - ボタンの幅
    	 * @param {number} height - ボタンの高さ
    	 * @returns {void}
    	 */
    	function drawFlipIcon(graphics, iconType, width, height) {
    		var color = iconColor;
    		var centerX = width / 2;
    		var centerY = height / 2;

    		if (iconType === "flipVertical") {
    			/* 横の点線を軸に、上向き／下向きの三角形を配置する / Up/down triangles about a horizontal dotted axis */
    			drawDottedLine(graphics, 5, centerY, width - 5, centerY, color);
    			drawTriangle(graphics, [[centerX - 5, 4], [centerX + 5, 4], [centerX, centerY - 2]], color, true);
    			drawTriangle(graphics, [[centerX - 5, height - 4], [centerX + 5, height - 4], [centerX, centerY + 2]], color, false);
    		} else {
    			/* 縦の点線を軸に、左向き／右向きの三角形を配置する / Left/right triangles about a vertical dotted axis */
    			drawDottedLine(graphics, centerX, 5, centerX, height - 5, color);
    			drawTriangle(graphics, [[4, centerY - 5], [4, centerY + 5], [centerX - 2, centerY]], color, true);
    			drawTriangle(graphics, [[width - 4, centerY - 5], [width - 4, centerY + 5], [centerX + 2, centerY]], color, false);
    		}
    	}

    	/**
    	 * 回転アイコン（実線弧＋点線弧＋矢じり）を描画する
    	 * @param {ScriptUIGraphics} graphics - 描画対象のグラフィックス
    	 * @param {number} width - ボタンの幅
    	 * @param {number} height - ボタンの高さ
    	 * @param {boolean} mirror - true で左右反転（時計回りの図柄）
    	 * @returns {void}
    	 */
    	function drawRotateIcon(graphics, width, height, mirror) {
    		var color = iconColor;
    		var centerX = width / 2;
    		var centerY = height / 2 + 1;
    		var radius = 7.5;
    		var mirrorSign = mirror ? -1 : 1;   /* 左右反転のときは x をミラーする / Mirror x when flipped */
    		var headDeg = 232;                  /* 矢じりの位置（左上）/ Arrowhead position (top-left) */

    		strokeArc(graphics, color, centerX, centerY, radius, headDeg, 410, mirrorSign);
    		/* 下側は四角い点線 / Square-dotted arc on the lower side */
    		drawDottedArc(graphics, color, centerX, centerY, radius, 50, 150, mirrorSign);

    		/* 左上（反転時は右上）に大きめの矢じりを付ける / Add a larger arrowhead top-left (top-right when mirrored) */
    		var headRad = headDeg * Math.PI / 180;
    		var headX = centerX + radius * Math.cos(headRad);
    		var headY = centerY + radius * Math.sin(headRad);
    		var tangentX = Math.sin(headRad);   /* 反時計回り（角度が減る向き）の接線 / Tangent for the CCW (decreasing angle) direction */
    		var tangentY = -Math.cos(headRad);
    		var perpX = -tangentY;
    		var perpY = tangentX;
    		var tipForward = 4;       /* 矢じり先端の前方への張り出し / Arrowhead tip extent (forward) */
    		var tipBack = 2;          /* 矢じり後方への張り出し / Arrowhead extent (backward) */
    		var tipHalfWidth = 4.5;   /* 矢じりの片側の幅 / Arrowhead half width */

    		var arrowPoints = [
    			[headX + tangentX * tipForward, headY + tangentY * tipForward],
    			[headX - tangentX * tipBack + perpX * tipHalfWidth, headY - tangentY * tipBack + perpY * tipHalfWidth],
    			[headX - tangentX * tipBack - perpX * tipHalfWidth, headY - tangentY * tipBack - perpY * tipHalfWidth]
    		];

    		if (mirror) {
    			for (var i = 0; i < arrowPoints.length; i++) {
    				arrowPoints[i][0] = 2 * centerX - arrowPoints[i][0];
    			}
    		}

    		drawTriangle(graphics, arrowPoints, color, true);
    	}

    	/**
    	 * ボタンの下地（背景＋枠線）を描く。描画に失敗したら OS 標準の見た目にフォールバックする
    	 * @param {ScriptUIGraphics} graphics - 描画対象のグラフィックス
    	 * @param {number} width - ボタンの幅
    	 * @param {number} height - ボタンの高さ
    	 * @param {number[]} backgroundColor - 背景色の RGBA
    	 * @returns {void}
    	 */
    	function drawButtonBase(graphics, width, height, backgroundColor) {
    		try {
    			graphics.rectPath(0, 0, width, height);
    			graphics.fillPath(graphics.newBrush(graphics.BrushType.SOLID_COLOR, backgroundColor));
    			if (iconBorderColor) {
    				graphics.rectPath(0.5, 0.5, width - 1, height - 1);
    				graphics.strokePath(graphics.newPen(graphics.PenType.SOLID_COLOR, iconBorderColor, 1));
    			}
    		} catch (e) {
    			try { graphics.drawOSControl(); } catch (osControlError) {}
    		}
    	}

    	/**
    	 * ホバー状態に応じた背景色を返す
    	 * @param {Button} control - 対象のコントロール
    	 * @returns {number[]} 背景色の RGBA
    	 */
    	function hoverBackground(control) {
    		return (control.isHover === true) ? iconHoverBg : iconBaseBg;
    	}

    	/**
    	 * 反転・回転アイコンボタンを描画する
    	 * @param {Button} button - 対象のボタン（iconType を持つ）
    	 * @returns {void}
    	 */
    	function drawIconButton(button) {
    		var graphics = button.graphics;
    		var width = button.size[0];
    		var height = button.size[1];
    		drawButtonBase(graphics, width, height, hoverBackground(button));

    		if (button.iconType === "rotate") {
    			drawRotateIcon(graphics, width, height, false);
    		} else if (button.iconType === "rotateFlip") {
    			drawRotateIcon(graphics, width, height, true);
    		} else {
    			drawFlipIcon(graphics, button.iconType, width, height);
    		}
    	}

    	/**
    	 * 方向ボタン（矢印）を描画する
    	 * @param {Button} button - 対象のボタン（directionKey を持つ）
    	 * @returns {void}
    	 */
    	function drawDirectionButton(button) {
    		var graphics = button.graphics;
    		var width = button.size[0];
    		var height = button.size[1];
    		drawButtonBase(graphics, width, height, hoverBackground(button));
    		drawArrow(graphics, button.directionKey, width, height, iconColor);
    	}

    	/**
    	 * 中央の複製ボタンを描画する
    	 * @param {Button} button - 対象のボタン
    	 * @returns {void}
    	 */
    	function drawCenterButton(button) {
    		var graphics = button.graphics;
    		var width = button.size[0];
    		var height = button.size[1];
    		var backgroundColor = hoverBackground(button);
    		drawButtonBase(graphics, width, height, backgroundColor);
    		drawDuplicateGlyph(graphics, width, height, iconColor, backgroundColor);
    	}

    	// =========================================
    	// 実行 / Actions
    	// =========================================
    	/**
    	 * 再入防止つきで処理を実行する（連打・スライダードラッグ中の多重実行を防ぐ）
    	 * @param {function} action - 実行する処理
    	 * @returns {void}
    	 */
    	function runExclusive(action) {
    		if (isBusy) { return; }
    		isBusy = true;
    		try {
    			action();
    		} finally {
    			isBusy = false;
    		}
    	}

    	/**
    	 * Option（Alt）キーが押されているかを判定する
    	 * @returns {boolean} 押されていれば true
    	 */
    	function isAltPressed() {
    		try {
    			return ScriptUI.environment.keyboardState.altKey === true;
    		} catch (e) {
    			return false;
    		}
    	}

    	/**
    	 * オプションパネルからマージン／プレビュー境界を読む（パネル未生成のときは既定値）
    	 * @returns {{marginPt: number, usePreviewBounds: boolean}} 変形に使う設定
    	 */
    	function getTransformOptions() {
    		var settings = readTransformOptions ? readTransformOptions() : null;
    		return {
    			marginPt: (settings && settings.marginPt) || 0,
    			usePreviewBounds: !!(settings && settings.usePreviewBounds)
    		};
    	}

    	/**
    	 * 反転・回転アイコンに対応する変形を実行する（回転は1クリック＝ROTATE_ANGLE）
    	 * @param {string} actionName - "FLIP_HORIZONTAL" / "FLIP_VERTICAL" / "ROTATE" / "ROTATE_FLIP"
    	 * @param {boolean} duplicate - true で複製してから変形する
    	 * @returns {void}
    	 */
    	function runIconAction(actionName, duplicate) {
    		runExclusive(function () {
    			var settings = getTransformOptions();
    			var actionResult = "OK";
    			if (actionName === "FLIP_HORIZONTAL") {
    				actionResult = btFlipSelection(-100, 100, duplicate, settings.marginPt, settings.usePreviewBounds);
    			} else if (actionName === "FLIP_VERTICAL") {
    				actionResult = btFlipSelection(100, -100, duplicate, settings.marginPt, settings.usePreviewBounds);
    			} else if (actionName === "ROTATE") {
    				actionResult = btRotateSelection(ROTATE_ANGLE, duplicate, settings.marginPt, settings.usePreviewBounds);    /* 反時計回り / counterclockwise */
    			} else if (actionName === "ROTATE_FLIP") {
    				actionResult = btRotateSelection(-ROTATE_ANGLE, duplicate, settings.marginPt, settings.usePreviewBounds);   /* 時計回り / clockwise */
    			}
    			reportActionResult(actionResult);
    		});
    	}

    	/**
    	 * ボタンで実行した処理の結果が失敗なら知らせる（OK・送っていない BUSY・処理が続いているタイムアウトは黙る）
    	 * @param {string} actionResult - 結果マーカー（"OK" / "NODOC" / "NOSEL" / "NOBOUNDS" / "PARTIAL:数" / "BUSY" / "ERR:..."）
    	 * @returns {void}
    	 */
    	function reportActionResult(actionResult) {
    		var resultText = String(actionResult);
    		if (resultText === "OK" || resultText === "BUSY" || resultText === "ERR:timeout") { return; }
    		if (resultText === "NODOC" || resultText === "NOSEL" || resultText === "NOBOUNDS") {
    			alert(getLabel("alert.selectObjects"));
    			return;
    		}
    		if (resultText.indexOf("PARTIAL:") === 0) {
    			alert(getLabel("alert.partial", [resultText.substring("PARTIAL:".length)]));
    			return;
    		}
    		alert(getLabel("alert.failed"));
    	}

    	/**
    	 * 指定方向へ移動・複製を即時実行する
    	 * @param {string} directionKey - "up" / "left" / "right" / "down"
    	 * @returns {void}
    	 */
    	function runDirectionAction(directionKey) {
    		runExclusive(function () {
    			var settings = getTransformOptions();
    			reportActionResult(delegateApply({
    				direction: directionKey,
    				marginPt: settings.marginPt,
    				usePreviewBounds: settings.usePreviewBounds,
    				duplicate: isAltPressed()
    			}));
    		});
    	}

    	/**
    	 * 選択オブジェクトを同じ座標に複製し、複製側を選択状態にする（方向 none＝オフセット0）
    	 * @returns {void}
    	 */
    	function runDuplicateInPlace() {
    		runExclusive(function () {
    			reportActionResult(delegateApply({ direction: 'none', marginPt: 0, usePreviewBounds: false, duplicate: true }));
    		});
    	}

    	// =========================================
    	// UI 部品 / UI helpers
    	// =========================================
    	/**
    	 * コントロールのサイズを固定する（最小・推奨・最大を同じ値でそろえる）
    	 * @param {Object} control - 対象のコントロール
    	 * @param {number} width - 幅
    	 * @param {number} height - 高さ
    	 * @returns {void}
    	 */
    	function fixControlSize(control, width, height) {
    		control.minimumSize = [width, height];
    		control.preferredSize = [width, height];
    		control.maximumSize = [width, height];
    	}

    	/**
    	 * コントロールを再描画する（notify は環境により例外を投げ得るので保護）
    	 * @param {Object} control - 対象のコントロール
    	 * @returns {void}
    	 */
    	function redrawControl(control) {
    		try { control.notify("onDraw"); } catch (e) {}
    	}

    	/**
    	 * マウスオーバーの状態を button.isHover に反映して再描画する（方向・反転回転アイコン共通）
    	 * @param {Button} button - 対象のボタン
    	 * @returns {void}
    	 */
    	function attachHover(button) {
    		try {
    			button.addEventListener("mouseover", function () { button.isHover = true; redrawControl(button); });
    			button.addEventListener("mouseout", function () { button.isHover = false; redrawControl(button); });
    		} catch (e) {}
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

    	// 基準点ウィジェット（再利用パーツ） / Anchor widget (reusable)

    	// -----------------------------------------
    	// 基準点ウィジェットの寸法 / Anchor widget metrics
    	// -----------------------------------------
    	var ANCHOR_WIDGET_SIZE      = 66;   /* ウィジェット全体の一辺 / overall size of the widget */
    	var ANCHOR_WIDGET_CELL_SIZE = 9;    /* □1個の一辺 / size of one square */
    	var ANCHOR_WIDGET_CELL_GAP  = 7.5;  /* □どうしの間隔 / gap between squares */
    	var ANCHOR_WIDGET_NONE      = -1;   /* 未選択のインデックス / index while nothing is selected */

    	/* セルの名前（行優先：上 → 中 → 下、列：左 → 中 → 右）。Transformation の列挙名にそろえる
    	   Cell names in row-major order, matching the Transformation enumeration */
    	var ANCHOR_WIDGET_NAMES = ["topLeft", "top", "topRight", "left", "center", "right", "bottomLeft", "bottom", "bottomRight"];

    	/* 中央(4)を除く外周の□どうしをつなぐケイ線 / Rules joining the outer squares (the center stands alone) */
    	var ANCHOR_WIDGET_CONNECTIONS = [[0, 1], [1, 2], [6, 7], [7, 8], [0, 3], [3, 6], [2, 5], [5, 8]];

    	// -----------------------------------------
    	// 基準点ウィジェットの配色 / Anchor widget colors
    	// -----------------------------------------
    	var ANCHOR_WIDGET_UI_DARK = isDarkUI();
    	/* 枠線・ケイ線はグレー、選択セルの塗りはライトで濃いグレー・ダークで明るいグレー（既存スクリプトの配色を踏襲）。
    	   無効時は同じ色を半透明にして背景へ沈める（不透明の薄いグレーだとダークUIで逆に明るく浮くため）
    	   Gray rules; the selected fill is dark gray on light UI and light gray on dark UI (as in the existing scripts).
    	   Disabled colors are translucent versions so they sink into any background */
    	var ANCHOR_WIDGET_LINE_COLOR     = ANCHOR_WIDGET_UI_DARK ? [0.7, 0.7, 0.7, 1]     : [0.42, 0.42, 0.42, 1];  /* 枠線・ケイ線 / rules */
    	var ANCHOR_WIDGET_FILL_COLOR     = ANCHOR_WIDGET_UI_DARK ? [0.9, 0.9, 0.9, 1]     : [0.27, 0.27, 0.27, 1];  /* 選択セルの塗り / selected fill */
    	var ANCHOR_WIDGET_DIM_LINE_COLOR = ANCHOR_WIDGET_UI_DARK ? [0.7, 0.7, 0.7, 0.4]   : [0.42, 0.42, 0.42, 0.4];  /* 無効時の枠線 / rules when disabled */
    	var ANCHOR_WIDGET_DIM_FILL_COLOR = ANCHOR_WIDGET_UI_DARK ? [0.9, 0.9, 0.9, 0.3]   : [0.27, 0.27, 0.27, 0.3];  /* 無効時の塗り / fill when disabled */

    	// -----------------------------------------
    	// ウィジェットを作る・読み書きする（外から呼ぶ関数） / Public API
    	// -----------------------------------------
    	/**
    	 * 基準点（3×3）を選ぶウィジェットを追加する。クリックしたセルを選び、onChange を呼ぶ
    	 * @param {Group|Panel} parent - 追加先
    	 * @param {number|string} initialValue - 最初に選ぶセル（0〜8 か "topLeft" などの名前。allowNone なら -1 も可）
    	 * @param {Function} [onChange] - クリックで選んだときに呼ぶ関数（引数はセルのインデックスとウィジェット）
    	 * @param {Object} [widgetOptions] - allowNone（true で未選択 -1 を許す）/ disabledCells（選べないセルの配列）/ size（一辺。既定 66）
    	 * @returns {Button} ウィジェット（値は getAnchorWidgetIndex() / getAnchorWidgetName() で読む）
    	 */
    	function addAnchorWidget(parent, initialValue, onChange, widgetOptions) {
    		var anchorOptions = widgetOptions || {};
    		var widgetSize = anchorOptions.size || ANCHOR_WIDGET_SIZE;
    		var anchorWidget = parent.add("button", undefined, "");
    		anchorWidget.minimumSize = [widgetSize, widgetSize];
    		anchorWidget.preferredSize = [widgetSize, widgetSize];
    		anchorWidget.maximumSize = [widgetSize, widgetSize];
    		anchorWidget.isAnchorWidget = true; /* redrawAnchorWidgetsIn() の目印 / marker for redrawAnchorWidgetsIn() */
    		anchorWidget.anchorAllowNone = !!anchorOptions.allowNone;
    		anchorWidget.anchorDisabledCells = toAnchorCellFlags(anchorOptions.disabledCells);
    		anchorWidget.anchorWidgetIndex = resolveAnchorWidgetIndex(initialValue, anchorWidget.anchorAllowNone);
    		anchorWidget.onDraw = function () { drawAnchorWidget(anchorWidget); };
    		anchorWidget.onClick = function () {}; /* セルの判定は mousedown で行う / hit-testing happens in mousedown */

    		/* クリック座標（コントロール基準）を3分割してセルを判定する / split the control-relative click into thirds */
    		anchorWidget.addEventListener("mousedown", function (event) {
    			if (!isAnchorWidgetEnabledInTree(anchorWidget)) return;
    			var cellIndex = getAnchorCellAt(event.clientX, event.clientY, anchorWidget.size[0], anchorWidget.size[1]);
    			if (anchorWidget.anchorDisabledCells[cellIndex]) return;
    			anchorWidget.anchorWidgetIndex = cellIndex;
    			redrawAnchorWidget(anchorWidget);
    			if (onChange) onChange(cellIndex, anchorWidget);
    		});
    		return anchorWidget;
    	}

    	/**
    	 * 選択中のセルのインデックスを返す
    	 * @param {Button} anchorWidget - addAnchorWidget() で作ったウィジェット
    	 * @returns {number} 0〜8（行優先）。未選択なら -1
    	 */
    	function getAnchorWidgetIndex(anchorWidget) {
    		return anchorWidget.anchorWidgetIndex;
    	}

    	/**
    	 * 選択中のセルの名前を返す
    	 * @param {Button} anchorWidget - addAnchorWidget() で作ったウィジェット
    	 * @returns {string} "topLeft" など。未選択なら ""
    	 */
    	function getAnchorWidgetName(anchorWidget) {
    		return ANCHOR_WIDGET_NAMES[anchorWidget.anchorWidgetIndex] || "";
    	}

    	/**
    	 * 選択するセルを変えて描き直す（onChange は呼ばない）
    	 * @param {Button} anchorWidget - addAnchorWidget() で作ったウィジェット
    	 * @param {number|string} anchorValue - 0〜8 か名前（allowNone なら -1 も可）
    	 * @returns {void}
    	 */
    	function setAnchorWidgetValue(anchorWidget, anchorValue) {
    		anchorWidget.anchorWidgetIndex = resolveAnchorWidgetIndex(anchorValue, anchorWidget.anchorAllowNone);
    		redrawAnchorWidget(anchorWidget);
    	}

    	/**
    	 * ウィジェットの有効／無効を切り替えて描き直す（無効の間は薄く描き、クリックも無視する）
    	 * @param {Button} anchorWidget - addAnchorWidget() で作ったウィジェット
    	 * @param {boolean} isEnabled - 有効にするなら true
    	 * @returns {void}
    	 */
    	function setAnchorWidgetEnabled(anchorWidget, isEnabled) {
    		anchorWidget.enabled = isEnabled;
    		redrawAnchorWidget(anchorWidget);
    	}

    	/**
    	 * 選べないセルを指定し直して描き直す（選択中のセルは変えない）
    	 * @param {Button} anchorWidget - addAnchorWidget() で作ったウィジェット
    	 * @param {number[]} disabledCells - 選べないセルのインデックス（空配列ですべて選べる）
    	 * @returns {void}
    	 */
    	function setAnchorWidgetCellsDisabled(anchorWidget, disabledCells) {
    		anchorWidget.anchorDisabledCells = toAnchorCellFlags(disabledCells);
    		redrawAnchorWidget(anchorWidget);
    	}

    	/**
    	 * コンテナ以下にある基準点ウィジェットをすべて描き直す。パネルや行の enabled を切り替えたあとに呼ぶ
    	 * @param {Object} container - パネル・グループ・ウィンドウなど
    	 * @returns {void}
    	 */
    	function redrawAnchorWidgetsIn(container) {
    		if (container.isAnchorWidget) {
    			redrawAnchorWidget(container);
    			return;
    		}
    		if (!container.children) return;
    		for (var i = 0; i < container.children.length; i++) {
    			redrawAnchorWidgetsIn(container.children[i]);
    		}
    	}

    	// -----------------------------------------
    	// 値の変換 / Value helpers
    	// -----------------------------------------
    	/**
    	 * セルのインデックスか名前を 0〜8 のインデックスにする。解釈できない値は中央（4）
    	 * @param {number|string} anchorValue - 0〜8 / -1 / "topLeft" などの名前
    	 * @param {boolean} [allowNone] - true なら -1（未選択）をそのまま返す
    	 * @returns {number} 0〜8。allowNone で -1 を渡したときだけ -1
    	 */
    	function resolveAnchorWidgetIndex(anchorValue, allowNone) {
    		if (typeof anchorValue === "string") {
    			for (var i = 0; i < ANCHOR_WIDGET_NAMES.length; i++) {
    				if (ANCHOR_WIDGET_NAMES[i] === anchorValue) return i;
    			}
    			return 4;
    		}
    		if (anchorValue === ANCHOR_WIDGET_NONE && allowNone) return ANCHOR_WIDGET_NONE;
    		if (typeof anchorValue === "number" && anchorValue >= 0 && anchorValue <= 8 && anchorValue === Math.floor(anchorValue)) {
    			return anchorValue;
    		}
    		return 4;
    	}

    	/**
    	 * セルの位置を割合で返す（左・上が 0、中央が 0.5、右・下が 1）
    	 * @param {number|string} anchorValue - 0〜8 か名前
    	 * @returns {number[]} [横の割合, 縦の割合]
    	 */
    	function getAnchorRatio(anchorValue) {
    		var anchorIndex = resolveAnchorWidgetIndex(anchorValue);
    		return [(anchorIndex % 3) / 2, Math.floor(anchorIndex / 3) / 2];
    	}

    	/**
    	 * 境界ボックス上の基準点の座標を返す（Illustrator の [左, 上, 右, 下] でも、y 下向きの座標でもそのまま使える）
    	 * @param {number[]} bounds - [左, 上, 右, 下]（geometricBounds・visibleBounds・artboardRect など）
    	 * @param {number|string} anchorValue - 0〜8 か名前
    	 * @returns {number[]} [x, y]
    	 */
    	function getAnchorPointOnBounds(bounds, anchorValue) {
    		var anchorRatio = getAnchorRatio(anchorValue);
    		return [
    			bounds[0] + (bounds[2] - bounds[0]) * anchorRatio[0],
    			bounds[1] + (bounds[3] - bounds[1]) * anchorRatio[1]
    		];
    	}

    	/**
    	 * resize()・rotate()・transform() に渡す基準点を返す（Illustrator 専用）。
    	 * 基準は効果を含まない境界（geometricBounds）
    	 * @param {number|string} anchorValue - 0〜8 か名前
    	 * @returns {Transformation} Transformation.TOPLEFT など
    	 */
    	function getAnchorTransformation(anchorValue) {
    		var transformations = [
    			Transformation.TOPLEFT, Transformation.TOP, Transformation.TOPRIGHT,
    			Transformation.LEFT, Transformation.CENTER, Transformation.RIGHT,
    			Transformation.BOTTOMLEFT, Transformation.BOTTOM, Transformation.BOTTOMRIGHT
    		];
    		return transformations[resolveAnchorWidgetIndex(anchorValue)];
    	}

    	/**
    	 * symbols.add() に渡す登録点を返す（Illustrator 専用）
    	 * @param {number|string} anchorValue - 0〜8 か名前
    	 * @returns {SymbolRegistrationPoint} SymbolRegistrationPoint.SYMBOLTOPLEFTPOINT など
    	 */
    	function getAnchorSymbolRegistrationPoint(anchorValue) {
    		var registrationPoints = [
    			SymbolRegistrationPoint.SYMBOLTOPLEFTPOINT, SymbolRegistrationPoint.SYMBOLTOPMIDDLEPOINT, SymbolRegistrationPoint.SYMBOLTOPRIGHTPOINT,
    			SymbolRegistrationPoint.SYMBOLMIDDLELEFTPOINT, SymbolRegistrationPoint.SYMBOLCENTERPOINT, SymbolRegistrationPoint.SYMBOLMIDDLERIGHTPOINT,
    			SymbolRegistrationPoint.SYMBOLBOTTOMLEFTPOINT, SymbolRegistrationPoint.SYMBOLBOTTOMMIDDLEPOINT, SymbolRegistrationPoint.SYMBOLBOTTOMRIGHTPOINT
    		];
    		return registrationPoints[resolveAnchorWidgetIndex(anchorValue)];
    	}

    	/**
    	 * クリック位置からセルのインデックスを求める（ウィジェットを縦横3等分し、外にはみ出した座標は端のセルに寄せる）
    	 * @param {number} clickX - コントロール基準の x
    	 * @param {number} clickY - コントロール基準の y
    	 * @param {number} widgetWidth - ウィジェットの幅
    	 * @param {number} widgetHeight - ウィジェットの高さ
    	 * @returns {number} 0〜8
    	 */
    	function getAnchorCellAt(clickX, clickY, widgetWidth, widgetHeight) {
    		var column = Math.min(2, Math.max(0, Math.floor(clickX / (widgetWidth / 3))));
    		var row = Math.min(2, Math.max(0, Math.floor(clickY / (widgetHeight / 3))));
    		return row * 3 + column;
    	}

    	/**
    	 * セルのインデックスの配列を、9個の真偽値に直す
    	 * @param {number[]} [cellIndexes] - セルのインデックスの配列
    	 * @returns {boolean[]} 含まれるセルだけ true
    	 */
    	function toAnchorCellFlags(cellIndexes) {
    		var cellFlags = [false, false, false, false, false, false, false, false, false];
    		if (!cellIndexes) return cellFlags;
    		for (var i = 0; i < cellIndexes.length; i++) {
    			if (cellIndexes[i] >= 0 && cellIndexes[i] <= 8) cellFlags[cellIndexes[i]] = true;
    		}
    		return cellFlags;
    	}

    	// -----------------------------------------
    	// 描画 / Drawing
    	// -----------------------------------------
    	/**
    	 * ウィジェットを描く（外周の□をケイ線でつなぎ、中央は独立。選択セルだけ塗る）
    	 * @param {Button} anchorWidget - 描くウィジェット
    	 * @returns {void}
    	 */
    	function drawAnchorWidget(anchorWidget) {
    		var graphics = anchorWidget.graphics;
    		var widgetWidth = anchorWidget.size[0];
    		var widgetHeight = anchorWidget.size[1];
    		var cellSize = ANCHOR_WIDGET_CELL_SIZE;
    		var halfCell = cellSize / 2;
    		/* 自作描画は自動でディムにならないので、親までたどって判定する / custom drawing is not dimmed automatically */
    		var isEnabled = isAnchorWidgetEnabledInTree(anchorWidget);

    		/* ボタンの地をコントロールの地色で塗り、パネルに溶け込ませる（backgroundColor が無い環境では例外）
    		   Paint the control's own background so the widget blends into the panel; throws where backgroundColor is missing */
    		try {
    			graphics.newPath();
    			graphics.rectPath(0, 0, widgetWidth, widgetHeight);
    			graphics.fillPath(graphics.backgroundColor);
    		} catch (e) {}

    		var cellStep = cellSize + ANCHOR_WIDGET_CELL_GAP;
    		var gridSize = cellSize * 3 + ANCHOR_WIDGET_CELL_GAP * 2;
    		var originX = Math.round((widgetWidth - gridSize) / 2);
    		var originY = Math.round((widgetHeight - gridSize) / 2);
    		var cellPositions = [];
    		var i;
    		for (i = 0; i < 9; i++) {
    			cellPositions.push([originX + (i % 3) * cellStep, originY + Math.floor(i / 3) * cellStep]);
    		}

    		var linePen = graphics.newPen(graphics.PenType.SOLID_COLOR, isEnabled ? ANCHOR_WIDGET_LINE_COLOR : ANCHOR_WIDGET_DIM_LINE_COLOR, 1);
    		for (i = 0; i < ANCHOR_WIDGET_CONNECTIONS.length; i++) {
    			var cellA = cellPositions[ANCHOR_WIDGET_CONNECTIONS[i][0]];
    			var cellB = cellPositions[ANCHOR_WIDGET_CONNECTIONS[i][1]];
    			graphics.newPath();
    			if (ANCHOR_WIDGET_CONNECTIONS[i][1] - ANCHOR_WIDGET_CONNECTIONS[i][0] === 1) {
    				/* 横方向：右隣の□へ / horizontal: to the square on the right */
    				graphics.moveTo(cellA[0] + cellSize, cellA[1] + halfCell);
    				graphics.lineTo(cellB[0], cellB[1] + halfCell);
    			} else {
    				/* 縦方向：下の□へ / vertical: to the square below */
    				graphics.moveTo(cellA[0] + halfCell, cellA[1] + cellSize);
    				graphics.lineTo(cellB[0] + halfCell, cellB[1]);
    			}
    			graphics.strokePath(linePen);
    		}

    		for (i = 0; i < 9; i++) {
    			var isCellEnabled = isEnabled && !anchorWidget.anchorDisabledCells[i];
    			drawAnchorWidgetCell(graphics, cellPositions[i][0], cellPositions[i][1], i === anchorWidget.anchorWidgetIndex, isCellEnabled);
    		}
    	}

    	/**
    	 * □を1つ描く（選択中だけ塗り、枠は塗りの上に重ねる）
    	 * @param {ScriptUIGraphics} graphics - 描画先
    	 * @param {number} cellX - 左端
    	 * @param {number} cellY - 上端
    	 * @param {boolean} isSelected - 選択中なら true
    	 * @param {boolean} isEnabled - 選べるセルなら true（false なら薄く描く）
    	 * @returns {void}
    	 */
    	function drawAnchorWidgetCell(graphics, cellX, cellY, isSelected, isEnabled) {
    		var cellSize = ANCHOR_WIDGET_CELL_SIZE;
    		/* rectPath の前には毎回 newPath()（呼ばないとパスが累積して塗りが線画になる）
    		   Always call newPath() before rectPath(), or paths accumulate and fills turn into outlines */
    		if (isSelected) {
    			graphics.newPath();
    			graphics.rectPath(cellX, cellY, cellSize, cellSize);
    			graphics.fillPath(graphics.newBrush(graphics.BrushType.SOLID_COLOR, isEnabled ? ANCHOR_WIDGET_FILL_COLOR : ANCHOR_WIDGET_DIM_FILL_COLOR));
    		}
    		graphics.newPath();
    		graphics.rectPath(cellX, cellY, cellSize, cellSize);
    		graphics.strokePath(graphics.newPen(graphics.PenType.SOLID_COLOR, isEnabled ? ANCHOR_WIDGET_LINE_COLOR : ANCHOR_WIDGET_DIM_LINE_COLOR, 1));
    	}

    	/**
    	 * コントロールと、その親をたどってすべて有効かを返す（親の無効化は子の enabled に出ない）
    	 * @param {Object} control - 対象のコントロール
    	 * @returns {boolean} すべて有効なら true
    	 */
    	function isAnchorWidgetEnabledInTree(control) {
    		for (var node = control; node; node = node.parent) {
    			if (node.enabled === false) return false;
    		}
    		return true;
    	}

    	/**
    	 * ウィジェットの onDraw を呼び直す。notify("onDraw") は環境によって例外や空振りになるため、隠して再表示して描き直させる
    	 * @param {Button} anchorWidget - 描き直すウィジェット
    	 * @returns {void}
    	 */
    	function redrawAnchorWidget(anchorWidget) {
    		anchorWidget.hide();
    		anchorWidget.show();
    	}

    	// 基準点ウィジェット（再利用パーツ）ここまで / End of the reusable anchor widget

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
    	// パネル構築 / Panel builders
    	// =========================================
    	/* 反転・回転の4アイコン（左右反転／上下反転／回転CCW／回転CW）/ The four flip/rotate icons */
    	var ICON_BUTTON_DEFS = [
    		{ name: "FLIP_HORIZONTAL", icon: "flipHorizontal", tooltip: "tooltip.flipHorizontal" },
    		{ name: "FLIP_VERTICAL",   icon: "flipVertical",   tooltip: "tooltip.flipVertical" },
    		{ name: "ROTATE",          icon: "rotate",         tooltip: "tooltip.rotateCCW" },
    		{ name: "ROTATE_FLIP",     icon: "rotateFlip",     tooltip: "tooltip.rotateCW" }
    	];

    	/**
    	 * 反転・回転アイコンボタンを1つ生成する
    	 * @param {Group} parentGroup - 追加先のグループ
    	 * @param {{name: string, icon: string, tooltip: string}} buttonDef - ボタン定義
    	 * @returns {void}
    	 */
    	function addIconButton(parentGroup, buttonDef) {
    		var button = parentGroup.add("button", undefined, "");
    		button.helpTip = getLabel(buttonDef.tooltip);
    		/* 移動・複製の方向ボタンと同じ大きさに合わせる / Match the size of the move/duplicate direction buttons */
    		fixControlSize(button, ICON_SIZE, ICON_SIZE);
    		button.iconType = buttonDef.icon;
    		button.isHover = false;
    		button.onDraw = function () { drawIconButton(this); };
    		/* Option＝複製してから変形 / Option = duplicate before transforming */
    		button.onClick = function () { runIconAction(buttonDef.name, isAltPressed()); };
    		attachHover(button);
    	}

    	/**
    	 * 方向ボタンを追加する（クリックでその方向へ移動、Option＋クリックで複製）
    	 * @param {Group} parentRow - 追加先の行グループ
    	 * @param {string} directionKey - "up" / "left" / "right" / "down"
    	 * @returns {void}
    	 */
    	function addDirectionButton(parentRow, directionKey) {
    		var button = parentRow.add('iconbutton', undefined, undefined, { style: 'toolbutton' });
    		fixControlSize(button, ICON_SIZE, ICON_SIZE);
    		button.directionKey = directionKey;
    		button.isHover = false;
    		button.helpTip = getLabel('direction.' + directionKey) + '  —  ' + getLabel('tooltip.moveDuplicate');
    		button.onDraw = function () { drawDirectionButton(this); };
    		button.onClick = function () { runDirectionAction(this.directionKey); };
    		attachHover(button);
    	}

    	/**
    	 * 中央の複製ボタンを追加する
    	 * @param {Group} parentRow - 追加先の行グループ
    	 * @returns {void}
    	 */
    	function addCenterButton(parentRow) {
    		var button = parentRow.add('iconbutton', undefined, undefined, { style: 'toolbutton' });
    		fixControlSize(button, ICON_SIZE, ICON_SIZE);
    		button.isHover = false;
    		button.helpTip = getLabel('tooltip.duplicateInPlace');
    		button.onDraw = function () { drawCenterButton(this); };
    		button.onClick = function () { runDuplicateInPlace(); };
    		attachHover(button);
    	}

    	/**
    	 * 十字レイアウトの空セルを追加する
    	 * @param {Group} parentRow - 追加先の行グループ
    	 * @returns {void}
    	 */
    	function addSpacerCell(parentRow) {
    		fixControlSize(parentRow.add('statictext', undefined, ''), ICON_SIZE, ICON_SIZE);
    	}

    	/**
    	 * 回転スライダー（-180〜180°・15°刻み／Shift＝90°刻み）をパネル最下部に追加する
    	 * 基点は9軸ウィジェットに従い、正＝反時計回り
    	 * @param {Panel} parentPanel - 追加先のパネル
    	 * @returns {void}
    	 */
    	function addRotateSlider(parentPanel) {
    		var sliderRow = parentPanel.add('group');
    		setupRow(sliderRow, 'fill', SLIDER_ROW_SPACING);

    		/* スライダーの左に現在角度を数字で表示（スナップ後の値）/ Numeric angle readout to the left of the slider (snapped value) */
    		var angleLabel = sliderRow.add('statictext', undefined, '0°', { justify: 'right' });
    		angleLabel.preferredSize = [ANGLE_LABEL_WIDTH, SLIDER_ROW_HEIGHT];

    		var rotateSlider = sliderRow.add('slider', undefined, 0, -180, 180);
    		rotateSlider.helpTip = getLabel('tooltip.rotateSlider');
    		rotateSlider.alignment = ['fill', 'center'];
    		rotateSlider.preferredSize = [SLIDER_WIDTH, SLIDER_ROW_HEIGHT];

    		/* 前回適用したスナップ角（差分回転の基準。ドラッグ開始時は 0）/ Last applied snapped angle (baseline for delta rotation; 0 at drag start) */
    		var previousSnapped = 0;
    		/* このドラッグで基準点を控えたか（控えたあとは同じ基点で回し、離したときに余白を1回だけ足す）
    		   Whether this drag has stored its anchor (later ticks rotate about it; the margin is added once on release) */
    		var sliderAnchorStored = false;

    		/**
    		 * スライダー値を刻み幅（通常15°、Shift 押下中は90°）にスナップする
    		 * @param {number} value - スライダーの生の値
    		 * @returns {number} -180〜180 に収めたスナップ角
    		 */
    		function snapSliderAngle(value) {
    			var step = 15;
    			try {
    				if (ScriptUI.environment.keyboardState.shiftKey === true) { step = 90; }
    			} catch (e) {}
    			var snapped = Math.round(value / step) * step;
    			if (snapped < -180) { snapped = -180; }
    			if (snapped > 180) { snapped = 180; }
    			return snapped;
    		}

    		/**
    		 * スナップ角まで前回位置との差分だけ回転する（正＝反時計回り）
    		 * isBusy 中はスキップし、差分は次のティックで取り戻す（previousSnapped は適用時のみ進める）
    		 * 基点はドラッグの最初に測った基準点に固定し、余白はドラッグ中には足さない（離したときに1回）
    		 * @param {number} snapped - スナップ後の角度
    		 * @returns {void}
    		 */
    		function applySliderRotation(snapped) {
    			if (snapped === previousSnapped) { return; }
    			runExclusive(function () {
    				var settings = getTransformOptions();
    				var rotateResult = btRotateSelection(snapped - previousSnapped, false, 0, settings.usePreviewBounds, sliderAnchorStored ? 'reuse' : 'store');
    				/* 送らなかったときは進めない（差分は次のティックで取り戻す）/ not sent: keep the baseline so the next tick catches up */
    				if (rotateResult === "BUSY") { return; }
    				sliderAnchorStored = true;
    				previousSnapped = snapped;
    			});
    		}

    		/* ドラッグ中：刻み境界を越えるたびに差分回転し、角度表示も更新 / While dragging: rotate by the delta at each step boundary and refresh the readout */
    		rotateSlider.onChanging = function () {
    			var snapped = snapSliderAngle(this.value);
    			angleLabel.text = snapped + '°';
    			applySliderRotation(snapped);
    		};

    		/* 離した時：最終スナップ角まで回してからスライダーと表示を 0 に戻す（オブジェクトは回った位置のまま）/ On release: finish rotating, then reset the slider and readout to 0 (the object keeps its rotation) */
    		rotateSlider.onChange = function () {
    			applySliderRotation(snapSliderAngle(this.value));
    			/* 回したドラッグだけ、余白を1回足す / Add the margin once, only when this drag rotated something */
    			if (sliderAnchorStored) {
    				runExclusive(function () {
    					btTranslateSelectionByMargin(getTransformOptions().marginPt);
    				});
    			}
    			sliderAnchorStored = false;
    			previousSnapped = 0;
    			this.value = 0;
    			angleLabel.text = '0°';
    		};
    	}

    	/**
    	 * 反転・回転パネル（アイコン2×2＋9軸ウィジェット＋回転スライダー）を追加する
    	 * @param {Window} targetWindow - 追加先のウィンドウ
    	 * @returns {void}
    	 */
    	function buildFlipPanel(targetWindow) {
    		var flipPanel = targetWindow.add('panel', undefined, getLabel('panel.flip'));
    		setupPanel(flipPanel, 6);

    		/* アイコン2×2（左）と9軸ウィジェット（右）を横並び。パネルは fill なので中央寄せは行側で指定 / 2x2 icons (left) and the 9-axis widget (right); the panel fills, so center on the row */
    		var flipRow = flipPanel.add('group');
    		setupRow(flipRow, 'center', GROUP_SPACING);

    		/* アイコンボタンを ICON_COLUMNS_PER_ROW 個ごとに改行して並べる / Lay out icon buttons, wrapping every ICON_COLUMNS_PER_ROW */
    		var iconGrid = flipRow.add('group');
    		iconGrid.orientation = 'column';
    		iconGrid.alignChildren = ['center', 'center'];
    		iconGrid.spacing = ICON_GAP;

    		var iconRow = null;
    		for (var iconIndex = 0; iconIndex < ICON_BUTTON_DEFS.length; iconIndex++) {
    			if ((iconIndex % ICON_COLUMNS_PER_ROW) === 0) {
    				iconRow = iconGrid.add('group');
    				setupRow(iconRow, 'center', ICON_GAP);
    			}
    			addIconButton(iconRow, ICON_BUTTON_DEFS[iconIndex]);
    		}

    		/* 9軸（3×3）の基準点ウィジェット（アイコンの右。反転・回転の基点を指定）/ 9-axis anchor widget (right of the icons; sets the flip/rotate pivot) */
    		pivotAnchorWidget = addAnchorWidget(flipRow, 4);
    		pivotAnchorWidget.helpTip = getLabel('tooltip.anchor');

    		addRotateSlider(flipPanel);
    	}

    	/**
    	 * 移動・複製パネル（方向の十字ボタン。クリックで移動／Option＋クリックで複製）を追加する
    	 * @param {Window} targetWindow - 追加先のウィンドウ
    	 * @returns {void}
    	 */
    	function buildMovePanel(targetWindow) {
    		var directionPanel = targetWindow.add('panel', undefined, getLabel('panel.direction'));
    		setupPanel(directionPanel, 6);

    		/* 十字ボタンは専用サブグループへ（行間を密に保つ）。パネルは fill なので中央寄せはグループ側で指定 / Keep the cross in its own subgroup (tight rows); the panel fills, so center on the group */
    		var crossGroup = directionPanel.add('group');
    		crossGroup.orientation = 'column';
    		crossGroup.alignChildren = 'center';
    		crossGroup.alignment = ['center', 'top'];
    		crossGroup.spacing = CROSS_GAP;

    		var topRow = crossGroup.add('group');
    		setupRow(topRow, 'center', CROSS_GAP);
    		addSpacerCell(topRow);
    		addDirectionButton(topRow, 'up');
    		addSpacerCell(topRow);

    		var middleRow = crossGroup.add('group');
    		setupRow(middleRow, 'center', CROSS_GAP);
    		addDirectionButton(middleRow, 'left');
    		addCenterButton(middleRow);
    		addDirectionButton(middleRow, 'right');

    		var bottomRow = crossGroup.add('group');
    		setupRow(bottomRow, 'center', CROSS_GAP);
    		addSpacerCell(bottomRow);
    		addDirectionButton(bottomRow, 'down');
    		addSpacerCell(bottomRow);
    	}

    	/**
    	 * オプションパネル（マージン／プレビュー境界）を追加し、設定読取り関数を readTransformOptions に公開する
    	 * @param {Window} targetWindow - 追加先のウィンドウ
    	 * @returns {void}
    	 */
    	function buildOptionsPanel(targetWindow) {
    		var optionsPanel = targetWindow.add('panel', undefined, getLabel('panel.options'));
    		setupPanel(optionsPanel, 6);

    		var marginGroup = optionsPanel.add('group');
    		setupRow(marginGroup, 'left', LABEL_FIELD_SPACING);
    		marginGroup.add('statictext', undefined, labelText('fieldLabel.margin'));
    		/* ∧∨と入力欄は隙間0で突き合わせる。負値を許可（マイナスで重なり方向へ）なので下限は付けない
    		   Butt the stepper against the field; no minimum, since negatives move toward overlap */
    		var marginStepperGroup = marginGroup.add('group');
    		setupRow(marginStepperGroup, 'left', 0);
    		marginStepperGroup.margins = 0;
    		var marginInput;
    		var marginStepper = addStepper(marginStepperGroup, function () { return marginInput; }, {});
    		marginInput = marginStepperGroup.add('edittext', undefined, String(DEFAULT_MARGIN));
    		marginInput.characters = FIELD_CHARS;
    		bindSteppedArrowKeys(marginInput, marginStepper); /* ↑↓キーも∧∨と同じ処理で増減 / arrow keys share the stepper's logic */
    		var unitLabel = marginGroup.add('statictext', undefined, getUnitInfo().label);

    		var previewBoundsCheck = optionsPanel.add('checkbox', undefined, getLabel('checkbox.previewBounds'));
    		previewBoundsCheck.alignment = 'left'; /* パネルは fill なのでチェックボックスだけ左寄せに戻す / The panel fills, so pull the checkbox back to the left */
    		previewBoundsCheck.value = DEFAULT_PREVIEW_BOUNDS;

    		/**
    		 * UI からマージン／プレビュー境界を読む（不正値はここで 0 に落とし、単位表示も更新する）
    		 * @returns {{marginPt: number, usePreviewBounds: boolean}} 変形に使う設定
    		 */
    		function readSettings() {
    			var rulerUnit = getUnitInfo();
    			unitLabel.text = rulerUnit.label; /* 単位表示を更新 / refresh the unit label */
    			/* 確定前の式（2+3 など）も、欄の change と同じく計算してから使う / Evaluate an uncommitted expression (2+3 etc.) the same way the field's change handler does */
    			var marginValue = evaluateArithmetic(marginInput.text, marginStepper.stepOptions ? marginStepper.stepOptions.unit : undefined);
    			var leadingNumber = parseFloat(marginInput.text);
    			if (isNaN(marginValue)) { marginValue = leadingNumber; } /* 計算できなければ先頭の数値 / fall back to the leading number */
    			if (isNaN(marginValue)) { marginValue = 0; } /* 負値は許容（マイナスで重なり方向へ）/ Negatives allowed (moves toward overlap) */
    			/* 式を計算したときは change と同じく丸める（ただの数値はそのまま）/ Round a computed expression like the change handler does (plain numbers stay as typed) */
    			if (marginValue !== leadingNumber) { marginValue = Number(formatStepperNumber(marginValue)); }
    			marginInput.text = String(marginValue);
    			return {
    				marginPt: unitToPt(marginValue, rulerUnit),
    				usePreviewBounds: previewBoundsCheck.value
    			};
    		}
    		/* 移動・複製と反転・回転の双方から同じ設定を使えるよう公開 / Publish so both move-duplicate and flip-rotate reuse the same settings */
    		readTransformOptions = readSettings;
    	}

    	// =========================================
    	// パレット / Palette
    	// =========================================
    	/**
    	 * 常駐パレットを組み立てて表示する（重複起動の判定は IIFE 冒頭で済ませている）
    	 * @returns {void}
    	 */
    	function showPalette() {
    		/* UI の明暗からアイコンの配色を決定 / Decide icon colors from the light/dark UI */
    		initIconColors();

    		var win = new Window("palette", getLabel('dialog.title'), undefined, { resizeable: false });
    		setupWindow(win);

    		/* 1カラム：反転・回転 → 移動・複製 → オプションの順で縦積み / Single column: Flip-Rotate → Move-Duplicate → Options */
    		buildFlipPanel(win);
    		buildMovePanel(win);
    		buildOptionsPanel(win);

    		/* Esc で閉じる / Esc closes */
    		win.addEventListener('keydown', function (event) {
    			if (event.keyName === 'Escape') { win.close(); }
    		});
    		/* 閉じるとき：参照を解放（次回起動で作り直せるように）/ On close: release the reference so the next launch rebuilds */
    		win.onClose = function () {
    			$.global.__quickTransformPalette = null;
    			return true;
    		};

    		/* 常駐参照：GC 回避と二重起動の検出を兼ねる / Persistent reference: avoids GC and detects a second launch */
    		$.global.__quickTransformPalette = win;
    		/* フッターは layout の前に足す（後だと場所が無く表示されない） / Add the footer before layout, or it has no room and does not show */
    		addVersionFooter(win);
    		win.layout.layout(true);
    		win.show();
    	}

    	showPalette();

    }());

})();
