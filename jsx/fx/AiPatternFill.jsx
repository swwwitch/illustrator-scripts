#target illustrator
#targetengine "AiPatternFillEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.AiPatternFill
Meta-Default-language=ja
Name=選択したオブジェクトの中にパターンを敷き詰める
Name[en]=Fill the selected objects with a pattern
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.22.0
Release-Date=2026-12-31
Tags=effect,効果
X-com.swwwitch-Script-Name=AiPatternFill
X-com.swwwitch-Updated=2027-01-02
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiPatternFill.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AiPatternFill.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/nf6dbfad58aa1
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/AiPatternFill.jsx
Description-BEGIN
[ja]
ドット・線・波線・ジグザグ・同心円・方眼・織り目・ヘリンボーン・市松模様・ギンガムチェック・三角形・六角形・ダイヤ・コンフェッティの基本パターン、青海波・麻の葉・七宝などの和柄、ドキュメントのシンボル、Illustrator 付属のパターンライブラリ、開いているドキュメントのパターンスウォッチからパターンを選び、選択したオブジェクトの形の中に敷き詰めます。元のオブジェクトは残し、パターンとグループにします。何も選択していないときは、現在のアートボードを対象にします。
[en]
Pick a pattern from the basic dots, lines, waves, zigzags, concentric circles, grid lines, weave, herringbone, checkerboard, gingham, triangles, hexagons, diamonds and confetti, Japanese patterns such as seigaiha, asanoha and shippo, the document's symbols, Illustrator's bundled pattern libraries, or the swatches of open documents, and fill the shape of the selected objects with it. The original objects are kept and grouped with the pattern. With nothing selected, the current artboard is filled.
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
    "Version": "1.22.0",
    "Name": "選択したオブジェクトの中にパターンを敷き詰める",
    "X-com.swwwitch-Script-Name": "AiPatternFill",
    "X-com.swwwitch-Updated": "2027-01-02",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiPatternFill.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AiPatternFill.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/nf6dbfad58aa1",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/AiPatternFill.jsx"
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
    var DEFAULT_SCALE = 100;              /* 拡大・縮小率の初期値（％）/ default scale (%) */
    var DEFAULT_ANGLE = 0;                /* 角度の初期値（°）/ default angle (degrees) */
    var DEFAULT_BASIC_SIZE_MM = 1;        /* 基本パターンの直径・太さ・一辺・幅の初期値（mm）/ default dot diameter, line width and square side (mm) */
    var SIZE_SLIDER_MAX_MM = 10;          /* 直径・太さなどのスライダーの右端の値（mm）。これより大きい値は入力欄で / right end of the size slider (mm); type larger values in the field */
    var DEFAULT_BASIC_GAP_MM = 2;         /* 基本パターンの間隔（図形どうしの余白、mm）の初期値 / default gap between the shapes (mm) */
    var DEFAULT_MATCHES_GAP = false;      /* 間隔を太さ・直径などと同じにするかの初期値 / the gap does not follow the size by default */
    var DEFAULT_LINKS_PITCH = true;       /* 横と縦の間隔の［連動］の初期値 / horizontal and vertical pitch are linked by default */
    var DEFAULT_SIZE_JITTER = 0;          /* ドットの大きさのゆらぎの初期値（％）/ default size jitter of the dots (%) */
    var DEFAULT_DENSITY = 100;            /* ランダムのドットと多角形の密度の初期値（％）/ default density of random dots and polygons (%) */
    var DEFAULT_SIZE_GRADIENT = "none";   /* ドットの大きさ・線の太さのグラデーションの初期値（SIZE_GRADIENTS の key）/ default size gradient of dots and lines */
    var DEFAULT_KEEPS_OVERFLOW = false;   /* 縁で欠ける図形も残すか（［縁で欠ける図形を除く］の逆）の初期値 / opposite of Remove Shapes Cut by the Edge, which is on by default */
    var DEFAULT_EXPANDS_PATTERN = true;   /* ［拡張］の初期値 / Expand is on by default */
    var DEFAULT_APPLIES_TO_ORIGINAL = true; /* ［適用先］の初期値。false なら元のオブジェクトを残して複製に適用 / the pattern goes to the original; false keeps it and uses a copy */
    var DEFAULT_MAKES_SWATCH = false;     /* ［スウォッチ］の初期値 / Swatch is off by default */
    var DEFAULT_EDGE_FIT = "full";        /* 両端の扱いの初期値 / default fit to the edges */
    var EDGE_FITS = ["none", "half", "full"]; /* 両端の扱い：なし、半分、ぴったり / no fit, half a shape at each edge, a whole shape at each edge */
    var DEFAULT_BACKGROUND_NAME = "";     /* 背景色の初期値（空なら変更しない）/ default background; empty leaves the fill alone */
    var DEFAULT_FILLS_CLEAR_PARTS = false; /* 透過部分を図形にするかの初期値 / whether the transparent parts become shapes, by default */
    var NO_BACKGROUND = "<none>";         /* 背景色の［なし］を表す値 / stands for a background of None */
    var DEFAULT_SYMBOL_LAYOUT = "dotGrid"; /* シンボルの並べ方の初期値（BASIC_PATTERNS のドットの key）/ default arrangement of symbols, a dot key of BASIC_PATTERNS */
    var DEFAULT_LINE = "lineRising";      /* ［向き］の初期値（BASIC_PATTERNS の group が "line" の key）/ default direction of the diagonal line sample */
    var DEFAULT_WAVE = "wave";            /* 波線の［形］の初期値（BASIC_PATTERNS の group が "wave" の key）/ default shape of the wave sample */
    var DEFAULT_GRID = "gridLines";       /* 方眼の［形］の初期値（BASIC_PATTERNS の group が "grid" の key）/ default shape of the grid sample */
    var DEFAULT_GINGHAM = "gingham";      /* ギンガムチェックの［形］の初期値（BASIC_PATTERNS の group が "gingham" の key）/ default shape of the gingham sample */
    var DEFAULT_CONFETTI = "confetti";    /* コンフェッティの［形］の初期値（BASIC_PATTERNS の group が "confetti" の key）/ default kind of the confetti sample */
    var DEFAULT_POLYGON = "honeycomb";    /* ［形］の初期値（BASIC_PATTERNS の group が "polygon" の key）/ default shape of the polygon sample */
    var ANGLE_PRESETS = [45, 90, 180];    /* ［角度］の右のメニューに並べる値（°）/ angles offered beside the Angle field (degrees) */
    var SCALE_PRESETS = [25, 50, 100, 150, 200]; /* ［拡大・縮小率］の右のメニューに並べる値（%）/ scales offered beside the Scale field (%) */
    var DEFAULT_PREVIEW_BACKDROP = "white"; /* プレビューの背景の初期値（PREVIEW_BACKDROPS の key）/ default backdrop of the preview */
    var DEFAULT_MARGIN_MM = 0;            /* マージン（縁から内側に空けるアキ）の初期値（mm）/ default margin inside the object's edge (mm) */
    var BLEED_MM = 3;                     /* マージンがないときに、オブジェクトより大きく作る幅（mm）/ extra artwork around the object when there is no margin (mm) */

    // =========================================
    // 内部の設定 / Internal settings
    // =========================================
    var SLIVER_WIDTH_PT = 0.01;           /* 切り抜いたあと、これより細いパスは消す / cropped paths thinner than this are removed */
    var MIN_SIDE_PT = 0.1;                /* これより細いもの（直線など）は対象にしない / thinner objects such as lines are skipped */
    var WRAPPER_NOTE = SCRIPT_NAME;       /* オブジェクトと柄をまとめたグループの目印（属性のメモ）/ note marking the group that holds the object and its pattern */
    var MAX_ATTEMPTS = 20; /* レイヤーへの操作が失敗したときに、やり直す回数の上限 / attempts when the layer refuses a change */
    var RETRY_WAIT_MS = 50; /* やり直すまでに待つ時間（ミリ秒） / pause before each new attempt */
    var BUSY_ERROR_PATTERN = /TNAC|MRAP|Target layer cannot be modified/; /* 正しい操作でもときどき出るエラー（番号は 8705 か 1200）/ errors that valid operations raise now and then */
    var LAYER_BUSY_ERROR = 8705; /* 「Target layer cannot be modified」の番号（日本語のメッセージでも見分ける）/ its number, for localized messages */
    var STROKE_PROPERTIES = ["strokeColor", "strokeWidth", "strokeCap", "strokeJoin", "strokeMiterLimit", "strokeDashes", "strokeDashOffset", "strokeOverprint"]; /* マスクにしたあとで付け直す線の設定 / stroke settings restored after masking */
    var TRANSFORM_TAG = SCRIPT_NAME + "Transform"; /* ［変形］の効果を付けた目印（タグ）/ tag marking an object that already has the Transform effect */
    var ART_NOTE = SCRIPT_NAME + ":art";  /* 柄の目印 / note marking the pattern itself */
    var EXPAND_RESOLUTION = 300;          /* パターンの拡張で画像になる部分の解像度（ppi）/ resolution of the parts rasterized by Expand */
    var SAMPLE_SIDE_PT = 120;             /* 見本に写す範囲の一辺（pt、原寸の柄）/ side of the area shown in a sample, at 100% */
    var SAMPLE_RESOLUTION = 108;          /* 見本の解像度（120pt で 180px）/ sample resolution (180px for 120pt) */
    var PREVIEW_AREA_PT = [600, 387];     /* ライブラリの柄のプレビュー用に写す範囲（pt、原寸の柄）/ area captured for the preview of a library pattern, at 100% */
    var PREVIEW_RESOLUTION = 144;         /* その解像度 / its resolution */
    var PREVIEW_RENDER_PIXELS = 1200;     /* ［更新］で作る画像の長辺（px）/ long side of the image made by Update */
    var PREVIEW_RENDER_MAX_RESOLUTION = 432; /* ［更新］で作る画像の解像度の上限 / upper limit of its resolution */
    var TILE_OVERLAP_RATIO = 0.1;         /* 線のタイルを隣のタイルと重ねる割合。境目に筋が見えないようにする / overlap of neighboring line tiles, which hides the seams */
    var MAX_SAMPLE_COUNT = 300;           /* 見本を作る数の上限。超えた分は名前だけ / patterns beyond this get no sample */
    var MAX_DOT_COUNT = 50000;            /* ドットの数の上限（オブジェクト1つあたり）/ upper limit of dots per object */
    var MAX_RANDOM_DOT_COUNT = 10000;     /* ランダムのドットの数の上限。1つにつき何度も位置を試すので少なめ / lower for random, which tries many positions */
    var CLEAR_PART_TONE = 0.2;            /* 透過部分の図形の濃さ（背景色でカラーを選んでいないとき）/ tone of the shapes in the transparent parts when Background has no color */
    var CUTTER_NAME = "ClearPartsCutter";  /* 透過部分を作るとき、引くほうのパターンに付ける目印 / marks the pattern that is subtracted to get the transparent parts */
    var LIGHT_TONE_RATIO = 0.5;           /* ギンガムチェックの薄いマスの濃さ / tone of the light squares of the gingham */
    var MAX_RING_COUNT = 2000;            /* 同心円の数の上限（オブジェクト1つあたり）/ upper limit of concentric circles per object */
    var WEAVE_THREAD_TONE = 0.12;         /* 織り目の、上に出る糸の濃さ / tone of the threads on top in the weave */
    var WEAVE_SHADE_TONE = 0.4;           /* 織り目の、下にもぐる糸の濃さ / tone of the threads going under */
    var WEAVE_MIN_SHADE_RATIO = 0.15;     /* 下にもぐる部分の長さの下限（太さに対する割合）/ shortest length of the part going under, relative to the width */
    var SEIGAIHA_RING_COUNT = 3;          /* 青海波の、円1つあたりの線の数 / lines in each circle of the seigaiha */
    var SAMEKOMON_RING_COUNT = 6;         /* 鮫小紋の、扇形1つあたりの点の列の数 / rows of dots in each fan of the samekomon */
    var TSUMIKI_STRIPE_COUNT = 4;         /* 積木（縞）の、1面の縞の数 / stripes on each face of the striped tsumiki */
    var KAGOME_DOUBLE_ROW_RATIO = 5;      /* 籠目（二重線）の帯の間隔（線の間隔に対する比率）/ strip spacing of the double-line kagome, relative to the line pitch */
    var AJIRO_LENGTH_RATIO = 3;           /* 網代の帯の長さ（太さ＋間隔に対する倍率）/ length of an ajiro strip, in widths plus gaps */
    var HERRINGBONE_COLUMN_RATIO = 2;     /* ヘリンボーンの列の幅（線の縦の間隔に対する倍率）/ column width of the herringbone, relative to the vertical pitch of its lines */
    var MOTIF_CURVE_STEPS = 8;            /* ヘリンボーン・和柄の曲線1区間を折れ線に分ける数（画面に描くとき）/ line segments per curve of the motifs on screen */
    var NAMI_RADIUS_RATIO = 2.6;          /* 波の、渦の半径（太さ＋間隔に対する倍率）/ radius of a wave spiral, in widths plus gaps */
    var NAMI_TURN_RATIO = 1.3;            /* 波の渦が、1周で内側へ入る幅（同上）/ how far a wave spiral moves inward per turn */
    var NAMI_INNER_TURNS = 1.6;           /* 波の渦が、内側で巻く回数 / turns inside a wave spiral */
    var SAYAGATA_SLOPE = 0.79;            /* 紗綾形の線の傾き（横に対する縦の比率）/ slope of the lines of the sayagata */
    var MATSUKAWA_SLOPE = 0.6;            /* 松皮菱の線の傾き（横に対する縦の比率）/ slope of the lines of the matsukawabishi */
    var BISHAMON_ARM_RATIO = 0.6;         /* 毘沙門亀甲の、中の線の長さ（六角形の一辺に対する倍率）/ length of the inner lines of the bishamon kikko, relative to a hexagon side */
    var KAGOME_CLEARANCE_RATIO = 0.2;     /* 籠目の、上の帯との間のアキ（太さと間隔の小さいほうに対する割合）/ clearance beside the strip on top in the kagome, relative to the smaller of the width and the gap */
    var MAX_SYMBOL_COUNT = 10000;         /* シンボルの数の上限（オブジェクト1つあたり）/ upper limit of symbols per object */
    var MAX_CENTERING_DOT_COUNT = 10000;  /* 中央の置き方を試して選ぶ、ドットの数の上限 / up to this many dots, the best centering is searched for */
    var MAX_SIZE_JITTER = 90;             /* 大きさのゆらぎの上限（％）/ upper limit of the size jitter (%) */
    var DOT_SAMPLE_PITCH_COUNT = 5;       /* ドットの見本の一辺に入れる間隔の数 / pitches along one side of a dot sample */
    /* ［キャンセル］や Esc で閉じると show() は 2 を返すので、2 は使わない / show() returns 2 on Cancel or Esc, so never use 2 here */
    var RENDER_RESULT = 11;               /* ダイアログの戻り値：プレビューを作ってから開き直す / dialog result: render the preview, then reopen */
    var RELOAD_RESULT = 12;               /* ダイアログの戻り値：参照元を読み込んでから開き直す / dialog result: load the source, then reopen */
    /* 付属のパターンライブラリの場所（Illustrator のプリセットの言語フォルダーからの相対パス）/ bundled pattern libraries, relative to the presets' language folder */
    var LIBRARY_SUBPATHS = ["スウォッチ/パターン", "Swatches/Patterns"];
    /* 基本パターン。isOpen は、方眼の線を交点の手前で切るもの。baseAngle は並べる向き（°）で、［角度］はこれに足す。layout はドットの並べ方。hidesSample のものは見本に出さず、［並べ方］［向き］［形］で選ぶ。group が同じものは、メニューで選んだ1つだけを見本に出す。
       見本は種類ごとに行を分け、startsRow のものから次の行にする
       Basic patterns; isOpen grids stop their lines short of the crossings; the Angle option is added to baseAngle. layout is how the dots are arranged; hidesSample ones have no sample and are chosen from the Layout, Direction or Shape menu; those of the same group share a single sample. Samples are grouped by row; startsRow begins a new one */
    var BASIC_PATTERNS = [
        { key: "dotGrid", shape: "dot", layout: "grid", baseAngle: 0 },
        { key: "dotStaggered", shape: "dot", layout: "grid", baseAngle: 45, hidesSample: true },
        { key: "dotBrick", shape: "dot", layout: "brick", baseAngle: 0, hidesSample: true },
        { key: "dotBrickVertical", shape: "dot", layout: "brickVertical", baseAngle: 0, hidesSample: true },
        { key: "dotHexagon", shape: "dot", layout: "hexagon", baseAngle: 0 },
        { key: "dotRandom", shape: "dot", layout: "random", baseAngle: 0 },
        { key: "confetti", shape: "confetti", layout: "random", baseAngle: 0, group: "confetti" },
        { key: "confettiDetailed", shape: "confetti", isDetailed: true, layout: "random", baseAngle: 0, group: "confetti", hidesSample: true },
        { key: "confettiRound", shape: "confetti", isRound: true, layout: "random", baseAngle: 0, group: "confetti", hidesSample: true },
        { key: "lineHorizontal", shape: "line", baseAngle: 0, startsRow: true },
        { key: "lineVertical", shape: "line", baseAngle: 90 },
        { key: "lineRising", shape: "line", baseAngle: 45, group: "line" },
        { key: "lineFalling", shape: "line", baseAngle: -45, group: "line", hidesSample: true },
        { key: "wave", shape: "wave", baseAngle: 0, group: "wave" },
        { key: "zigzag", shape: "zigzag", baseAngle: 0, group: "wave", hidesSample: true },
        { key: "concentric", shape: "concentric", baseAngle: 0, group: "wave", hidesSample: true },
        { key: "gridLines", shape: "gridLines", baseAngle: 0, group: "grid", startsRow: true },
        { key: "gridLinesOpen", shape: "gridLines", isOpen: true, baseAngle: 0, group: "grid", hidesSample: true },
        { key: "checker", shape: "checker", baseAngle: 0 },
        { key: "gingham", shape: "gingham", baseAngle: 0, group: "gingham" },
        { key: "weave", shape: "weave", baseAngle: 0, group: "gingham", hidesSample: true },
        { key: "herringbone", shape: "herringbone", isMotif: true, baseAngle: 0, group: "gingham", hidesSample: true },
        { key: "honeycomb", shape: "honeycomb", baseAngle: 0, group: "polygon" },
        { key: "triangle", shape: "triangle", baseAngle: 0, group: "polygon", hidesSample: true },
        { key: "hexagon", shape: "hexagon", baseAngle: 0, group: "polygon", hidesSample: true },
        { key: "diamond", shape: "diamond", baseAngle: 0, group: "polygon", hidesSample: true },
        /* 和柄。参照元のメニューで、別のカテゴリにする / Japanese patterns, a category of their own in the source menu */
        { key: "seigaiha", shape: "seigaiha", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "scale", shape: "scale", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "samekomon", shape: "samekomon", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "amime", shape: "amime", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "shippo", shape: "shippo", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "shippoFill", shape: "shippoFill", category: "japanese", isMotif: true, baseAngle: 0, ignoresGap: true },
        { key: "asanoha", shape: "asanoha", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "kikko", shape: "kikko", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "kikkoFill", shape: "kikkoFill", category: "japanese", isMotif: true, baseAngle: 0, ignoresGap: true },
        { key: "komochiKikko", shape: "komochiKikko", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "hanaKikko", shape: "hanaKikko", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "kumiKikko", shape: "kumiKikko", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "tsumiki", shape: "tsumiki", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "tsumikiStripe", shape: "tsumikiStripe", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "bishamon", shape: "bishamon", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "kagome", shape: "kagome", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "kagomeLine", shape: "kagomeLine", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "kagomeDouble", shape: "kagomeDouble", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "sayagata", shape: "sayagata", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "koji", shape: "koji", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "raimon", shape: "raimon", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "ajiro", shape: "ajiro", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "higaki", shape: "higaki", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "higakiLine", shape: "higakiLine", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "sankuzushi", shape: "sankuzushi", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "hishi", shape: "hishi", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "irekobishi", shape: "irekobishi", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "waribishi", shape: "waribishi", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "matsukawa", shape: "matsukawa", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "nami", shape: "nami", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "tatewaku", shape: "tatewaku", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "fundo", shape: "fundo", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "fundoFill", shape: "fundoFill", category: "japanese", isMotif: true, baseAngle: 0, ignoresGap: true },
        { key: "juji", shape: "juji", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "kanoko", shape: "kanoko", category: "japanese", isMotif: true, baseAngle: 0 },
        { key: "kuginuki", shape: "kuginuki", category: "japanese", isMotif: true, baseAngle: 0, ignoresGap: true },
        { key: "houndstooth", shape: "houndstooth", category: "japanese", isMotif: true, baseAngle: 0, ignoresGap: true },
        { key: "uroko", shape: "uroko", category: "japanese", isMotif: true, baseAngle: 0, ignoresGap: true },
        { key: "kazaguruma", shape: "kazaguruma", category: "japanese", isMotif: true, baseAngle: 0, ignoresGap: true },
        { key: "yagasuri", shape: "yagasuri", category: "japanese", isMotif: true, baseAngle: 0, ignoresGap: true },
        { key: "umebachi", shape: "umebachi", category: "japanese", isMotif: true, baseAngle: 0, ignoresGap: true },
        { key: "sakura", shape: "sakura", category: "japanese", isMotif: true, baseAngle: 0, ignoresGap: true },
        { key: "kiku", shape: "kiku", category: "japanese", isMotif: true, baseAngle: 0, ignoresGap: true },
        { key: "tomoe", shape: "tomoe", category: "japanese", isMotif: true, baseAngle: 0, ignoresGap: true }
    ];

    /* 和柄の読み方。日本語の画面だけで、名前に添える / readings of the Japanese pattern names, shown only in the Japanese dialog */
    var PATTERN_READINGS = {
        seigaiha: "せいがいは", shippo: "しっぽう", shippoFill: "しっぽう", asanoha: "あさのは", kikko: "きっこう", kikkoFill: "きっこう",
        komochiKikko: "こもちきっこう", tsumiki: "つみき", tsumikiStripe: "つみき", bishamon: "びしゃもんきっこう", kagome: "かごめ", kagomeLine: "かごめ",
        kagomeDouble: "かごめ", sayagata: "さやがた", koji: "こうじつなぎ", raimon: "らいもん", ajiro: "あじろ", higaki: "ひがき",
        higakiLine: "ひがき", sankuzushi: "さんくずし", hishi: "ひし", irekobishi: "いれこびし", waribishi: "わりびし", matsukawa: "まつかわびし",
        nami: "なみ", tatewaku: "たてわく", fundo: "ふんどうつなぎ", fundoFill: "ふんどう", juji: "じゅうじつなぎ", kanoko: "かのこ",
        kuginuki: "くぎぬき", houndstooth: "ちどりごうし", uroko: "うろこ", kazaguruma: "かざぐるま", yagasuri: "やがすり", samekomon: "さめこもん",
        amime: "あみめ", umebachi: "うめばち", sakura: "さくら", kiku: "きく",
        hanaKikko: "きっこう", kumiKikko: "くみきっこう", tomoe: "ともえ"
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

    /* 長さの定数（pt）/ lengths in points */
    var BLEED_PT = unitToPt(BLEED_MM, UNITS[1]);

    // =========================================
    // レイアウト / Layout
    // =========================================
    var SAMPLE_CELL_SIZE = 76;            /* 見本1つの一辺（枠を含む）/ side of a sample cell, frame included */
    var SAMPLE_CELL_INSET = 4;            /* 選択の枠と見本の間 / gap between the selection frame and the sample */
    var SYMBOL_SAMPLE_INSET = 4;          /* 見本の中で、シンボルのまわりに空けるアキ / space around a symbol inside its sample */
    var SAMPLE_CELL_SPACING = 4;
    var SAMPLE_COLUMNS = 4;
    var SAMPLE_ROWS = 3;                  /* 一度に見える行数。多いときはスクロール / visible rows; scrolls when there are more */
    var SAMPLE_SCROLLBAR_WIDTH = 16;
    var PREVIEW_HEIGHT = 200;             /* プレビューの高さ。幅は見本の列とスクロールバーに合わせる / preview height; its width follows the sample columns and scrollbar */
    var PREVIEW_TOP_MARGIN = 20;          /* プレビューの上に足す余白 / extra margin above the preview */
    /* プレビューの背景。outline は、その上に描くオブジェクトの輪郭の色 / preview backdrops; outline is the color of the object's outline on them */
    var PREVIEW_BACKDROPS = [
        { key: "white", color: [1, 1, 1, 1], outline: [0.6, 0.6, 0.6, 1] },
        { key: "gray", color: [0.5, 0.5, 0.5, 1], outline: [0.8, 0.8, 0.8, 1] },
        { key: "black", color: [0, 0, 0, 1], outline: [0.5, 0.5, 0.5, 1] }
    ];
    /* ドットの大きさ・線の太さのグラデーション。0%から100%へ向かう方向（y は上が正）/ size gradients of dots and lines: the direction from 0% to 100% (y is up) */
    var SIZE_GRADIENTS = [
        { key: "none", x: 0, y: 0 },
        { key: "toRight", x: 1, y: 0 },
        { key: "toLeft", x: -1, y: 0 },
        { key: "toBottom", x: 0, y: -1 },
        { key: "toTop", x: 0, y: 1 }
    ];
    var MIN_GRADIENT_DIAMETER = 0.02;     /* グラデーションでこれより小さくなるドットは作らない（pt）/ dots shrunk below this by the gradient are dropped (pt) */
    var CONFETTI_LENGTH_RATIO = 5;        /* コンフェッティの長さ（太さに対する比率）。［大きさのゆらぎ］で、ここから短くする / confetti length relative to its width; the size jitter shortens it */
    var CONFETTI_SPREAD_RATIO = 1.25;     /* コンフェッティの散らばり方。大きいほどまばら / how sparsely the confetti is scattered */
    var DETAILED_CONFETTI_LENGTH_RATIO = 2.5; /* コンフェッティ（詳細）の長さ（太さに対する比率）/ length of the detailed confetti relative to its width */
    var DETAILED_CONFETTI_SPREAD_RATIO = 1.05; /* コンフェッティ（詳細）の散らばり方 / how sparsely the detailed confetti is scattered */
    var ROUND_END_STEPS = 8;              /* 画面に描くときの、丸い端1つの分割数 / segments of a rounded end when drawn on screen */
    var CONFETTI_SAMPLE_RATIO = 1 / 3;    /* 見本のコンフェッティの、太さと間隔の合計に対する太さの割合 / share of the width in the width plus gap, for the confetti sample */
    var sampleShapeCache = {};          /* 計算済みの見本の図形とドット。色や選択が変わっただけのときに、計算し直さない / shapes of the drawn samples, kept so that a change of color or selection does not compute them again */
    var CONFETTI_MAX_TRIES = 8;           /* コンフェッティ1つの位置と角度を試す回数。だめなら置かない / tries per piece before it is left out */
    var CONFETTI_EVEN_PASSES = 3;         /* コンフェッティのアキをならす回数 / passes that even out the space between the confetti */
    var CONFETTI_PUSH_RATIO = 0.12;       /* ならすときに離す強さ / how strongly they are pushed apart */
    var CONFETTI_MAX_PUSH = 0.3;          /* 1回に離す幅の上限（マスの一辺に対する割合）/ the most a piece moves in one pass, relative to the cell */
    var CONFETTI_SCATTER = 0.7;           /* コンフェッティを最初に置くときの、ばらつきの幅（マスの一辺に対する割合）/ how much the first placement varies, relative to the cell */
    var OPEN_GRID_CLEARANCE_RATIO = 0.09; /* 方眼（交点なし）で、線の端を、交わる線の縁から離す距離（マスの内側の幅に対する割合）/ distance from a line end to the crossing line, relative to the cell */
    var WAVE_HANDLE_RATIO = 0.3642;       /* 波線の山と谷のハンドルの長さ（波の半分に対する割合）。サインカーブに近くなる値 / handle length of a wave relative to half a wave; close to a sine curve */
    var SLOW_REDRAW_MS = 80;              /* 描き直しにこれより長くかかるときは、スライダーを離すまで描き直さない（ミリ秒）/ when a redraw takes longer, wait until the slider is released (ms) */
    var PREVIEW_INSET = 8;                /* プレビューの枠とオブジェクトの間 / gap between the preview frame and the object */
    var PREVIEW_MIN_PITCH = 8;            /* 間隔がこれより細かくなるときは、全体でなく中央を拡大する（px）/ below this pitch, show an enlarged center instead of the whole (px) */
    var FIELD_LABEL_WIDTH = 102;
    var COLOR_LIST_WIDTH = 160;
    var PRESET_LIST_WIDTH = 24;            /* ［拡大・縮小率］［角度］の右のメニューの幅。閉じているときは∨だけを見せる / width of the menu beside the Scale and Angle fields; only the arrow shows while it is closed */
    var SOURCE_LIST_WIDTH = 204;
    var SETTINGS_SPACING = 7;             /* 右の列のパネル内の行の間隔 / row spacing inside the panels of the right column */
    var FIELD_CHARACTERS = 7;             /* 右の列の入力欄の文字数 / width of the fields in the right column, in characters */
    var PATTERN_COUNT_INDENT = 8;         /* パターンの数の左に足すアキ（半文字強）/ extra space before the pattern count, a little over half a character */
    var PATTERN_COUNT_WIDTH = 65;         /* ［参照元］の右に出すパターンの数の幅 / width of the pattern count beside the source list */
    var MENU_RULE_INSET = 6;              /* メニューの罫線を、メニューの幅より短くする量（px）/ how much shorter a menu rule is than its menu */
    var PROGRESS_WIDTH = 320;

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
        "q": { unit: "mm", amount: 0.25 },    /* 級 / Q */
        "h": { unit: "mm", amount: 0.25 },    /* 歯 / H */
        "p": { unit: "pc", amount: 1 },       /* パイカ / pica */
        "ft/in": { unit: "ft", amount: 1 },   /* Illustrator の単位コード7の表示 / Illustrator unit code 7 */
        "c": { unit: "ci", amount: 1 },       /* シセロ（InDesign の表示） / ciceros as InDesign shows them */
        "ag": { unit: "in", amount: 1 / 14 }, /* アゲート / agates */
        "ap": { unit: "tpt", amount: 1 }      /* アメリカンポイント / American points */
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
     * 数値欄の単位を差し替える（単位の設定やドロップダウンを切り替えたとき用）。
     * shouldConvert が true なら値を新しい単位へ換算し（10 mm → 28.35 pt）、false なら数値はそのままで単位だけ付け替える
     * @param {EditText} numberInput - addSteppedField() で作った入力欄、または bindSteppedArrowKeys() を呼んだ入力欄
     * @param {string} unit - 新しい単位（例 " pt"。単位なしは ""）
     * @param {boolean} [shouldConvert] - 値も換算するなら true
     * @returns {void}
     */
    function setSteppedFieldUnit(numberInput, unit, shouldConvert) {
        var stepOptions = numberInput.stepperGroup.stepOptions;
        var oldUnit = stepOptions.unit || "";
        var value = parseFloat(numberInput.text);
        stepOptions.unit = unit;
        if (isNaN(value)) return;
        if (shouldConvert) {
            var converted = evaluateArithmetic(String(value) + oldUnit, unit);
            if (!isNaN(converted)) value = converted;
        }
        numberInput.text = formatStepperNumber(value) + unit;
        numberInput.lastValidText = numberInput.text;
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
            if (!hasOperator && value === parseFloat(numberInput.text)) {
                /* 単位を省いて入れた数値には、欄の単位だけ付け足す（桁は丸めない） / append the field unit to a bare number */
                var trimmedText = numberInput.text.replace(/^\s+|\s+$/g, "");
                if (fieldUnit && /[\d.]$/.test(trimmedText)) numberInput.text = trimmedText + fieldUnit;
                return;
            }
            numberInput.text = formatStepperNumber(value) + (fieldUnit || "");
        });
        numberInput.stepperGroup = stepperGroup; /* setSteppedFieldUnit() から∧∨の設定を引けるようにする / lets setSteppedFieldUnit() find the options */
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
            var unitMatch = /^(ft\/in|[A-Za-z]+|%|°)/i.exec(source.substring(position));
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

    // 縮小図（再利用パーツ） / Thumbnail canvas (reusable)

    var thumbnailFontCache = {}; /* 文字サイズごとの書体 / fonts per size */
    var THUMBNAIL_MEASURED_FONT_SIZE = 13; /* measureString が文字サイズの指定を無視するときに、実際に測っている文字サイズ（px） / size measureString really uses when it ignores the font size */
    var thumbnailIgnoresFontSize = null;   /* measureString だけが文字サイズの指定を無視するか（最初に測るときに調べる） / whether only measureString ignores the font size; checked on first use */

    /**
     * 縮小図を自作描画する描画域（group）を追加する
     * @param {Window|Panel|Group} parent - 追加先
     * @param {number[]} canvasSize - [幅, 高さ]（px）。fillWidth のときの幅は最小幅
     * @param {Function} drawFn - 描くたびに drawFn(canvasGraphics, canvasWidth, canvasHeight) で呼ぶ関数
     * @param {boolean} [fillWidth] - true なら親の幅いっぱいに伸ばす（ダイアログの幅は広げない）
     * @returns {Group} 描画域
     */
    function addThumbnailCanvas(parent, canvasSize, drawFn, fillWidth) {
        var thumbnailCanvas = parent.add("group");
        thumbnailCanvas.preferredSize = [canvasSize[0], canvasSize[1]];
        thumbnailCanvas.minimumSize = [canvasSize[0], canvasSize[1]];
        thumbnailCanvas.maximumSize = [fillWidth ? 10000 : canvasSize[0], canvasSize[1]];
        if (fillWidth) thumbnailCanvas.alignment = ["fill", "top"];
        thumbnailCanvas.onDraw = function () {
            var drawnSize = thumbnailCanvas.size;
            drawFn(thumbnailCanvas.graphics, drawnSize.width, drawnSize.height);
        };
        return thumbnailCanvas;
    }

    /**
     * 縮小図を描き直す（group には notify() が無いので、隠して再表示する）
     * @param {Group} thumbnailCanvas - addThumbnailCanvas() の戻り値
     * @returns {void}
     */
    function redrawThumbnailCanvas(thumbnailCanvas) {
        thumbnailCanvas.hide();
        thumbnailCanvas.show();
    }

    /**
     * 縮小図に矩形を塗る（rectPath の前に newPath を呼ばないとパスが重なって線画になる）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {number} left - 左（px）
     * @param {number} top - 上（px）
     * @param {number} width - 幅（px）
     * @param {number} height - 高さ（px）
     * @param {number[]} color - RGBA
     * @returns {void}
     */
    function fillThumbnailRect(canvasGraphics, left, top, width, height, color) {
        canvasGraphics.newPath();
        canvasGraphics.rectPath(left, top, width, height);
        canvasGraphics.fillPath(canvasGraphics.newBrush(canvasGraphics.BrushType.SOLID_COLOR, color));
    }

    /**
     * 縮小図に矩形の枠を描く（1px の線が内側に収まるよう 0.5px 内に寄せる）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {number} left - 左（px）
     * @param {number} top - 上（px）
     * @param {number} width - 幅（px）
     * @param {number} height - 高さ（px）
     * @param {number[]} color - RGBA
     * @returns {void}
     */
    function strokeThumbnailRect(canvasGraphics, left, top, width, height, color) {
        canvasGraphics.newPath();
        canvasGraphics.rectPath(left + 0.5, top + 0.5, Math.max(width - 1, 0), Math.max(height - 1, 0));
        canvasGraphics.strokePath(canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, color, 1));
    }

    /**
     * 縮小図の文字の書体を返す（作れない環境ではコントロールの書体を使う）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {number} fontSize - 文字サイズ（px。InDesign では無視される）
     * @returns {ScriptUIFont} 書体
     */
    function getThumbnailFont(canvasGraphics, fontSize) {
        if (thumbnailFontCache[fontSize]) return thumbnailFontCache[fontSize];
        try {
            thumbnailFontCache[fontSize] = ScriptUI.newFont(canvasGraphics.font.name, "REGULAR", fontSize);
        } catch (e) {
            thumbnailFontCache[fontSize] = canvasGraphics.font;
        }
        return thumbnailFontCache[fontSize];
    }

    /**
     * 文字列の幅と高さを、指定した書体の文字サイズで測る。
     * Illustrator の measureString は文字サイズの指定を無視して 13px 相当で測るので、比率で直す
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {string} text - 文字列
     * @param {ScriptUIFont} font - 書体
     * @returns {number[]} [幅, 高さ]（px）
     */
    function measureThumbnailText(canvasGraphics, text, font) {
        if (thumbnailIgnoresFontSize === null) {
            /* InDesign は描くときの文字サイズも無視するので、直さない / InDesign ignores the size when drawing too, so nothing to correct */
            thumbnailIgnoresFontSize = BridgeTalk.appName === "illustrator" &&
                readThumbnailTextSize(canvasGraphics, "MMMM", getThumbnailFont(canvasGraphics, 10))[0] ===
                readThumbnailTextSize(canvasGraphics, "MMMM", getThumbnailFont(canvasGraphics, 20))[0];
        }
        var measuredSize = readThumbnailTextSize(canvasGraphics, text, font);
        var sizeRatio = thumbnailIgnoresFontSize ? font.size / THUMBNAIL_MEASURED_FONT_SIZE : 1;
        return [measuredSize[0] * sizeRatio, measuredSize[1] * sizeRatio];
    }

    /**
     * measureString の戻り値を配列にそろえる（配列か {width, height} で返る）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {string} text - 文字列
     * @param {ScriptUIFont} font - 書体
     * @returns {number[]} [幅, 高さ]（px）
     */
    function readThumbnailTextSize(canvasGraphics, text, font) {
        var measured = canvasGraphics.measureString(text, font);
        if (measured.width !== undefined) return [measured.width, measured.height];
        return [measured[0], measured[1]];
    }

    // 縮小図（再利用パーツ）ここまで / End of the reusable thumbnail canvas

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
            title: { ja: "パターンメーカー", en: "Pattern Maker" }
        },
        panel: {
            pattern: { ja: "パターン", en: "Pattern" },
            basic: { ja: "基本パターンの設定", en: "Basic Pattern Settings" },
            dots: { ja: "ドットの設定", en: "Dot Settings" },
            symbol: { ja: "シンボルの設定", en: "Symbol Settings" },
            symbolLayout: { ja: "並べ方の設定", en: "Layout Settings" },
            polygon: { ja: "多角形の設定", en: "Polygon Settings" },
            confetti: { ja: "コンフェッティの設定", en: "Confetti Settings" },
            straightLine: { ja: "線の設定", en: "Line Settings" },
            line: { ja: "斜線の設定", en: "Diagonal Line Settings" },
            wave: { ja: "波線の設定", en: "Wave Settings" },
            grid: { ja: "方眼の設定", en: "Grid Settings" },
            gingham: { ja: "ギンガムチェックの設定", en: "Gingham Settings" },
            options: { ja: "オプション", en: "Options" }
        },
        fieldLabel: {
            source: { ja: "参照元", en: "Source" },
            basicSize: { ja: "直径・太さ", en: "Size" },
            dotSize: { ja: "直径", en: "Diameter" },
            symbolSize: { ja: "大きさ", en: "Size" },
            symbolLayout: { ja: "並べ方", en: "Layout" },
            lineSize: { ja: "太さ", en: "Width" },
            waveSize: { ja: "太さ", en: "Width" },
            zigzagSize: { ja: "太さ", en: "Width" },
            concentricSize: { ja: "太さ", en: "Width" },
            gridLinesSize: { ja: "太さ", en: "Width" },
            weaveSize: { ja: "太さ", en: "Width" },
            herringboneSize: { ja: "太さ", en: "Width" },
            shippoFillSize: { ja: "幅", en: "Width" },
            tsumikiSize: { ja: "太さ", en: "Width" },
            tsumikiStripeSize: { ja: "太さ", en: "Width" },
            irekobishiSize: { ja: "太さ", en: "Width" },
            waribishiSize: { ja: "太さ", en: "Width" },
            matsukawaSize: { ja: "太さ", en: "Width" },
            fundoFillSize: { ja: "幅", en: "Width" },
            kanokoSize: { ja: "太さ", en: "Width" },
            kuginukiSize: { ja: "幅", en: "Width" },
            urokoSize: { ja: "幅", en: "Width" },
            kazagurumaSize: { ja: "幅", en: "Width" },
            seigaihaSize: { ja: "太さ", en: "Width" },
            shippoSize: { ja: "太さ", en: "Width" },
            asanohaSize: { ja: "太さ", en: "Width" },
            kikkoSize: { ja: "太さ", en: "Width" },
            kikkoFillSize: { ja: "幅", en: "Width" },
            komochiKikkoSize: { ja: "太さ", en: "Width" },
            hanaKikkoSize: { ja: "太さ", en: "Width" },
            kumiKikkoSize: { ja: "太さ", en: "Width" },
            bishamonSize: { ja: "太さ", en: "Width" },
            kagomeSize: { ja: "太さ", en: "Width" },
            kagomeLineSize: { ja: "太さ", en: "Width" },
            kagomeDoubleSize: { ja: "太さ", en: "Width" },
            sayagataSize: { ja: "太さ", en: "Width" },
            kojiSize: { ja: "太さ", en: "Width" },
            raimonSize: { ja: "太さ", en: "Width" },
            ajiroSize: { ja: "太さ", en: "Width" },
            higakiSize: { ja: "太さ", en: "Width" },
            higakiLineSize: { ja: "太さ", en: "Width" },
            sankuzushiSize: { ja: "太さ", en: "Width" },
            hishiSize: { ja: "太さ", en: "Width" },
            namiSize: { ja: "太さ", en: "Width" },
            tatewakuSize: { ja: "太さ", en: "Width" },
            fundoSize: { ja: "太さ", en: "Width" },
            jujiSize: { ja: "太さ", en: "Width" },
            houndstoothSize: { ja: "幅", en: "Width" },
            yagasuriSize: { ja: "幅", en: "Width" },
            umebachiSize: { ja: "幅", en: "Width" },
            sakuraSize: { ja: "幅", en: "Width" },
            kikuSize: { ja: "幅", en: "Width" },
            tomoeSize: { ja: "幅", en: "Width" },
            checkerSize: { ja: "マスの一辺", en: "Square side" },
            ginghamSize: { ja: "マスの一辺", en: "Square side" },
            triangleSize: { ja: "一辺", en: "Side" },
            honeycombSize: { ja: "太さ", en: "Width" },
            hexagonSize: { ja: "幅", en: "Width" },
            diamondSize: { ja: "幅", en: "Width" },
            scaleSize: { ja: "幅", en: "Width" },
            samekomonSize: { ja: "直径", en: "Diameter" },
            amimeSize: { ja: "太さ", en: "Width" },
            confettiSize: { ja: "太さ", en: "Width" },
            polygon: { ja: "形", en: "Shape" },
            line: { ja: "向き", en: "Direction" },
            wave: { ja: "形", en: "Shape" },
            grid: { ja: "形", en: "Shape" },
            gingham: { ja: "形", en: "Shape" },
            confetti: { ja: "形", en: "Shape" },
            basicGap: { ja: "間隔（横）", en: "Horizontal gap" },
            basicGapY: { ja: "間隔（縦）", en: "Vertical gap" },
            sizeJitter: { ja: "大きさのゆらぎ", en: "Size jitter" },
            sizeGradient: { ja: "グラデーション", en: "Gradient" },
            density: { ja: "密度", en: "Density" },
            basicColor: { ja: "カラー", en: "Color" },
            background: { ja: "背景色", en: "Background" },
            edgeFit: { ja: "両端のフィット", en: "Fit to edges" },
            scale: { ja: "拡大・縮小率", en: "Scale" },
            angle: { ja: "角度", en: "Angle" },
            margin: { ja: "マージン", en: "Margin" },
            conversion: { ja: "パターン", en: "Pattern" },
            applyTo: { ja: "適用先", en: "Apply to" },
            patternName: { ja: "選択したパターン", en: "Selected pattern" },
            previewBackdrop: { ja: "背景", en: "Backdrop" }
        },
        statusText: {
            patternCount: { ja: "{count}個", en: "{count} items" },
            previewNone: { ja: "プレビューはありません", en: "No preview" },
            previewNoTurn: { ja: "プレビュー：シンボルの向きは未反映", en: "Preview: symbols not rotated" },
            previewNoAngle: { ja: "プレビュー：角度は未反映", en: "Preview: angle not applied" },
            previewExact: { ja: "プレビュー：実行結果と同じ状態", en: "Preview: same as the result" },
            previewCenter: { ja: "プレビュー：中央を拡大表示", en: "Preview: center, enlarged" }
        },
        tooltip: {
            source: {
                ja: "基本パターン、和柄、このドキュメントのシンボル、Illustrator 付属のパターンライブラリ、開いているドキュメントのパターンスウォッチから選びます",
                en: "Basic patterns, Japanese patterns, the symbols of this document, Illustrator's bundled pattern libraries, or the pattern swatches of open documents"
            },
            basicSize: {
                ja: "ドットの直径、線・織り目の糸・コンフェッティの太さ、市松模様・ギンガムチェックのマスや三角形の一辺、六角形の幅（向かい合う辺の間）、ダイヤの幅（左右の角の間）、またはシンボルの長いほうの辺",
                en: "Dot diameter, width of a line, thread or confetti strip, side of a checkerboard or gingham square or of a triangle, width of a hexagon (between opposite sides) or of a diamond (between its left and right corners), or longer side of a symbol"
            },
            basicGap: {
                ja: "隣り合うドット・線・三角形・六角形・ダイヤの間の、余白の距離。0 にすると接します。方眼と織り目では、縦横とも同じ間隔になります。ハニカムでは、向かい合う線の間の距離です。波線・ジグザグでは、波の大きさもこの値と太さに合わせて変わります。コンフェッティでは、帯どうしの間の最小の距離です。ドット以外では、この値だけを使います",
                en: "Blank space between neighboring dots, lines, triangles, hexagons or diamonds. They touch at 0. Grid lines and the weave use it in both directions. For the honeycomb, it is the space between facing lines. Waves and zigzags also grow with it and the width. For confetti it is the smallest distance between strips. Only dots also use the vertical gap"
            },
            basicGapY: {
                ja: "上下に隣り合うドットの間の、余白の距離。［ドット（六角形）］では、横と同じ値にすると、どの向きも同じ間隔になります",
                en: "Blank space between dots above and below. In the hexagonal layout, equal values give the same gap in every direction"
            },
            matchesGap: {
                ja: "間隔を、いつも太さ・直径・一辺・幅と同じ値にします。線では、［両端のフィット］で調整するときも同じ値を保ちます（太さも少し変わります）。波線・ジグザグ・方眼では、太さを変えずに間隔だけを調整します",
                en: "Keeps the gap equal to the width, diameter or side. For lines it stays equal when fitted to the edges, so the width also changes slightly. Waves, zigzags and grid lines keep their width and only the gap is adjusted"
            },
            linksPitch: { ja: "縦の間隔を、横の間隔と同じにします", en: "Keeps the vertical gap equal to the horizontal gap" },
            sizeGradient: {
                ja: "ドットの大きさや線の太さを、オブジェクトの端から端まで、0%から100%へ少しずつ変えます。100%は指定した直径・太さです。［マージン］があるときは、その内側の端から端までです",
                en: "Changes the dot size or the line width gradually from 0% to 100% across the object (inside the margin, if any). 100% is the given diameter or width"
            },
            sizeJitter: {
                ja: "ドットや多角形の大きさをばらつかせます。指定した大きさから、この割合まで小さくなります。コンフェッティでは、太さは変えずに長さだけを短くします",
                en: "Varies the size of dots and polygons. They shrink from the given size by up to this percentage. Confetti keeps its width and only gets shorter"
            },
            density: { ja: "ランダムに並べたドットと、多角形のうち、残す割合。多角形は、並びを保ったままランダムに間引きます", en: "Share of the randomly placed dots, or of the polygons, to keep. Polygons are removed at random without changing their arrangement" },
            removesCutShapes: {
                ja: "ドット、市松模様・ギンガムチェックのマス、三角形、六角形、ダイヤのうち、オブジェクトの形（［マージン］があるときは、その内側）に丸ごと収まるものだけを並べます。オフのときは、縁にかかるものも残し、形で切り抜きます",
                en: "Places only the dots, squares, triangles, hexagons or diamonds that fit completely inside the object's shape (inside the margin, if any). When off, those crossing the edge are kept and cropped"
            },
            renderPreview: {
                ja: "角度やパターンの位置も実行結果と同じプレビューを作ります。ダイアログボックスをいったん閉じて、開き直します",
                en: "Renders the preview exactly as the result, including the angle. The dialog closes and reopens"
            },
            polygon: { ja: "並べる図形。見本のハニカム・三角形・六角形・ダイヤを切り替えます。［ハニカム］は、線で六角形の網目を作ります", en: "The shape to place. Switches the sample between the honeycomb, triangles, hexagons and diamonds. Honeycomb draws a mesh of hexagons with lines" },
            lineDirection: { ja: "斜線の向き。見本の線も切り替わります", en: "The direction of the diagonal lines. The sample changes, too" },
            wave: { ja: "線の形。見本の波線・ジグザグ・同心円を切り替えます。［同心円］は、オブジェクトの中心から広がる円です", en: "The shape of the lines. Switches the sample between wavy lines, zigzag and concentric circles, which spread from the center of the object" },
            grid: { ja: "方眼の形。［交点なし］は、線を交わる手前で切ります（間隔が 0 のときは切りません）", en: "The shape of the grid. Open Corners stops the lines short of each crossing (not when the gap is 0)" },
            gingham: { ja: "見本のギンガムチェック・織り目・ヘリンボーンを切り替えます。［織り目］は、縦糸と横糸が交互に上になる平織りです。［ヘリンボーン］は斜線の向きを列ごとに変えます", en: "Switches the sample between the gingham, the weave (a plain weave whose threads alternate over and under) and herringbone (diagonal lines that change direction in every column)" },
            confetti: { ja: "コンフェッティの種類。［詳細］は、同じ太さ・間隔のまま、帯を短くして数を増やします。［丸型線端］は、帯の両端を丸くします（長さは同じ）", en: "The kind of confetti. Detailed uses shorter strips and more of them, with the same width and gap. Round Caps rounds both ends of the strips, which keep their length" },
            switchVariant: { ja: "{name}\noption＋クリックで切り替え", en: "{name}\nOption-click to switch" },
            scalePreset: { ja: "よく使う倍率を選んで、左の欄に入れます", en: "Puts a common scale in the field" },
            anglePreset: { ja: "よく使う角度を選んで、左の欄に入れます", en: "Puts a common angle in the field" },
            symbolLayout: { ja: "ドットとシンボルの並べ方。ドットでは、選んでいる見本と連動します", en: "How the dots or symbols are arranged. For dots, it is linked with the selected sample" },
            previewBackdrop: { ja: "プレビューと見本の背景の色です。作成するパターンには影響しません", en: "The color behind the preview and the samples. It does not affect the pattern that is made" },
            reset: { ja: "［参照元］とパターンの選択を除く、すべての設定を初期値に戻します", en: "Returns every setting to its default, except the source and the selected pattern" },
            reshuffle: { ja: "ランダムな並びと大きさのゆらぎを引き直します", en: "Draws a new random arrangement and size jitter" },
            basicColor: { ja: "ドキュメントのスウォッチから選びます。グローバルカラーと特色は、スウォッチとのつながりを保ちます。ギンガムチェックの薄いマスは、このカラーの50%です。織り目では、糸のすき間がこのカラーに、糸がその薄い色になります。七宝（塗り）は、片方の向きが50%です", en: "Swatches of the document. Global and spot colors stay linked to their swatches. The light squares of the gingham are 50% of this color. In the weave, the holes between the threads get this color and the threads lighter tones of it. Shippo (Filled) uses 50% for one of its directions" },
            edgeFit: {
                ja: "オブジェクトの両端がそろうように、パターンを少し調整します。［半分］は縁で図形や線、方眼のマスが半分になり、［ぴったり］は欠けずに縁に接します（ギンガムチェックでは縁が余白のマスの中央に、波線・ジグザグでは上下の縁が線と線の中央になります）。線・ドット・三角形・六角形・ダイヤは、図形の形と大きさを変えずに間隔を調整します（方眼は、マスがなるべく正方形になるようにします）。市松模様・ギンガムチェックと、間隔が 0 の三角形・六角形・ダイヤは、縦横の比率がなるべく変わらないように、数と大きさを調整します。斜めのパターンと［ドット（ランダム）］では使えません",
                en: "Adjusts the pattern slightly so that both ends match. Half cuts shapes, lines or the cells of the grid lines in half at the edges; Whole puts complete ones against the edges (for the gingham, the edges fall in the middle of the blank squares; for waves and zigzags, midway between two lines). Lines, dots, triangles, hexagons and diamonds keep their shape and size, and only the gap changes (grid lines keep their cells as square as possible). The checkerboard and gingham, and triangles, hexagons and diamonds with no gap, change in count and size so that their proportions stay as close as possible to the original. Not available for slanted patterns or random dots"
            },
            fillsClearParts: {
                ja: "図形や線のない部分を、つながりごとに1つずつ、塗りのある図形にします（方眼ではマス、線では線と線の間）。カラーは［背景色］で選んだもの、選んでいなければパターンのカラーの20%です。［スウォッチ］でも、この部分はスウォッチに含めず、図形にします",
                en: "Makes a filled shape of each separate area the pattern leaves empty (the cells of a grid, the space between lines). They take the Background color, or 20% of the pattern color if none is chosen. With Swatch, they stay out of the swatch and are still made as shapes"
            },
            background: {
                ja: "オブジェクトの塗りをこのカラーにします。［マージン］の部分も含めて、オブジェクト全体に付きます。［変更しない］では、今の塗りを残します。［透過部分を図形にする］がオンのときは、オブジェクトの塗りは変えず、その図形のカラーになります",
                en: "Sets the fill of the objects. It covers the whole object, including the margin. Leave As Is keeps the current fill. With Make Shapes of Transparent Parts on, it colors those shapes and leaves the object's fill alone"
            },
            margin: {
                ja: "オブジェクトの縁から内側に空けるアキ。パターンは、縁に沿ってこの幅だけ縮めた形の中に入ります。負の値にすると、縁からこの幅だけ外側まで、はみ出して入ります（いつも複製になります）",
                en: "Space between the object's edge and the pattern. The pattern fills the shape moved inward by this width. A negative value moves it outward, so the pattern extends beyond the edge (always as a copy)"
            },
            keepsPattern: {
                ja: "図形や線を並べるパターンは並べたまま、ライブラリなどのパターンはパターンの塗りのままにします",
                en: "Leaves separate shapes and lines as they are placed, and library patterns as pattern fills"
            },
            expandsPattern: {
                ja: "パターンを、通常のパスに変換します。オブジェクトの形からはみ出した分は［パスファインダー］の［切り抜き］で切り取るので、クリッピングマスクは付かず、パスも重なりません。図形を1つずつ編集できますが、パターンの塗りや線の設定には戻せません",
                en: "Converts the pattern to regular paths. Pathfinder Crop cuts off everything outside the object's shape, so there is no clipping mask and no paths overlap. You can edit each shape, but it is no longer a pattern fill or strokes"
            },
            applyTo: {
                ja: "［元のオブジェクト］では、このスクリプトで前に作ったパターンを置き換えます。［複製］では、前のパターンを残して、その前面に重ねます。\n［元のオブジェクト］では、パターンの塗りは元のオブジェクトの塗りにし、図形を並べるパターン（［マージン］があるときは、すべてのパターン）は元のオブジェクトをクリッピングマスクにします。塗りをパターンにするとき、［背景色］は使えません。［複製］では、元のオブジェクトを残し、同じ形のパターンをすぐ前面に置きます。［拡張］を選んだときと、［マージン］が負の値のときは、いつも複製です",
                en: "Original replaces a pattern made earlier with this script; Copy keeps it and adds the new one in front.\nOriginal: pattern fills replace the fill of the object itself; with separate shapes (or any pattern with a margin), the object becomes the clipping mask. Background is not available when the fill becomes a pattern. Copy: keeps the object and places the pattern in the same shape directly in front of it. Expand and negative margins always use a copy"
            },
            makesSwatch: {
                ja: "図形を並べる代わりに、くり返しの1つ分をパターンスウォッチに登録し、オブジェクトの形のパスをそのパターンで塗ります。塗りには［変形］の効果（100%、パターンだけを変形）を付けるので、あとから［アピアランス］パネルで大きさや角度を変えられます。縁にかかる図形は、縁で切れます。ドット（ランダムを除く。［大きさのゆらぎ］は0%、［グラデーション］は［なし］）、線（［グラデーション］は［なし］）、波線、ジグザグ、方眼、織り目、ヘリンボーン、ハニカム、市松模様、ギンガムチェックと、すべての和柄で使えます",
                en: "Instead of placing separate shapes, adds one repeat to the swatches as a pattern and fills a path in the object's shape with it. A Transform effect (100%, patterns only) is added, so you can change the size and angle later in the Appearance panel. Shapes crossing the edge are cut there. For dots (except random, and with no size jitter or gradient), lines (with no gradient), waves, zigzags, grid lines, the weave, herringbone, the honeycomb, the checkerboard, the gingham and all Japanese patterns"
            },
            stepUp: {
                ja: "値を増やす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Increase (Shift-click to snap to 10s, Option-click for 0.1 steps)"
            },
            stepDown: {
                ja: "値を減らす（shift＋クリックで10の倍数へ、option＋クリックで0.1ずつ）",
                en: "Decrease (Shift-click to snap to 10s, Option-click for 0.1 steps)"
            },
            stepUpInteger: { ja: "値を増やす（shift＋クリックで10の倍数へ）", en: "Increase (Shift-click to snap to 10s)" },
            stepDownInteger: { ja: "値を減らす（shift＋クリックで10の倍数へ）", en: "Decrease (Shift-click to snap to 10s)" }
        },
        checkbox: {
            dotMatchesGap: { ja: "直径と同じ", en: "Same as diameter" },
            symbolMatchesGap: { ja: "大きさと同じ", en: "Same as size" },
            lineMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            waveMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            zigzagMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            concentricMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            gridLinesMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            weaveMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            herringboneMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            tsumikiMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            irekobishiMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            waribishiMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            matsukawaMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            kanokoMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            seigaihaMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            shippoMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            asanohaMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            samekomonMatchesGap: { ja: "直径と同じ", en: "Same as diameter" },
            amimeMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            komochiKikkoMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            hanaKikkoMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            kumiKikkoMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            tsumikiStripeMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            kagomeLineMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            kagomeDoubleMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            kojiMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            higakiLineMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            kikkoMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            bishamonMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            kagomeMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            sayagataMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            raimonMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            ajiroMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            higakiMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            sankuzushiMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            hishiMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            namiMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            tatewakuMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            fundoMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            jujiMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            triangleMatchesGap: { ja: "一辺と同じ", en: "Same as side" },
            honeycombMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            hexagonMatchesGap: { ja: "幅と同じ", en: "Same as width" },
            diamondMatchesGap: { ja: "幅と同じ", en: "Same as width" },
            scaleMatchesGap: { ja: "幅と同じ", en: "Same as width" },
            confettiMatchesGap: { ja: "太さと同じ", en: "Same as width" },
            linksPitch: { ja: "連動", en: "Link" },
            removesCutShapes: { ja: "縁で欠ける図形を除く", en: "Remove Shapes Cut by the Edge" },
            fillsClearParts: { ja: "透過部分を図形にする", en: "Make Shapes of Transparent Parts" }
        },
        conversion: {
            none: { ja: "なし", en: "None" },
            expand: { ja: "拡張", en: "Expand" },
            swatch: { ja: "スウォッチ", en: "Swatch" }
        },
        edgeFit: {
            none: { ja: "なし", en: "None" },
            half: { ja: "半分", en: "Half" },
            full: { ja: "ぴったり", en: "Whole" }
        },
        previewBackdrop: {
            white: { ja: "白", en: "White" },
            gray: { ja: "グレー", en: "Gray" },
            black: { ja: "黒", en: "Black" }
        },
        applyTo: {
            original: { ja: "元のオブジェクト", en: "Original" },
            copy: { ja: "複製", en: "Copy" }
        },
        artName: {
            clearParts: { ja: "透過部分", en: "Transparent Parts" }
        },
        background: {
            unchanged: { ja: "変更しない", en: "Leave As Is" },
            none: { ja: "なし", en: "None" }
        },
        source: {
            basic: { ja: "基本パターン", en: "Basic Patterns" },
            japanese: { ja: "和柄", en: "Japanese Patterns" },
            symbols: { ja: "シンボル（ドキュメント内）", en: "Symbols (in Document)" },
            classic: { ja: "クラシック", en: "Classic" },
            openDocuments: { ja: "開いているドキュメント...", en: "Open Documents..." }
        },
        symbolLayout: {
            dotGrid: { ja: "グリッド", en: "Grid" },
            dotStaggered: { ja: "千鳥", en: "Staggered" },
            dotBrick: { ja: "レンガ状・横", en: "Brick by Row" },
            dotBrickVertical: { ja: "レンガ状・縦", en: "Brick by Column" },
            dotHexagon: { ja: "六角形", en: "Hexagon" },
            dotRandom: { ja: "ランダム", en: "Random" }
        },
        fallbackName: {
            black: { ja: "黒", en: "Black" }
        },
        sizeGradient: {
            none: { ja: "なし", en: "None" },
            toRight: { ja: "左から右へ大きく", en: "Larger to the Right" },
            toLeft: { ja: "右から左へ大きく", en: "Larger to the Left" },
            toBottom: { ja: "上から下へ大きく", en: "Larger to the Bottom" },
            toTop: { ja: "下から上へ大きく", en: "Larger to the Top" }
        },
        lineDirection: {
            lineRising: { ja: "右上がり", en: "Rising" },
            lineFalling: { ja: "右下がり", en: "Falling" }
        },
        basicPattern: {
            dotGrid: { ja: "ドット（グリッド）", en: "Dots (Grid)" },
            dotStaggered: { ja: "ドット（千鳥）", en: "Dots (Staggered)" },
            dotBrick: { ja: "ドット（レンガ状・横）", en: "Dots (Brick by Row)" },
            dotBrickVertical: { ja: "ドット（レンガ状・縦）", en: "Dots (Brick by Column)" },
            dotHexagon: { ja: "ドット（六角形）", en: "Dots (Hexagon)" },
            dotRandom: { ja: "ドット（ランダム）", en: "Dots (Random)" },
            lineRising: { ja: "斜線（右上がり）", en: "Diagonal Lines (Rising)" },
            lineFalling: { ja: "斜線（右下がり）", en: "Diagonal Lines (Falling)" },
            lineHorizontal: { ja: "水平線", en: "Horizontal Lines" },
            lineVertical: { ja: "垂直線", en: "Vertical Lines" },
            wave: { ja: "波線", en: "Wavy Lines" },
            zigzag: { ja: "ジグザグ", en: "Zigzag" },
            concentric: { ja: "同心円", en: "Concentric Circles" },
            checker: { ja: "市松模様", en: "Checkerboard" },
            gridLines: { ja: "方眼", en: "Grid Lines" },
            gridLinesOpen: { ja: "方眼（交点なし）", en: "Grid Lines (Open Corners)" },
            gingham: { ja: "ギンガムチェック", en: "Gingham" },
            weave: { ja: "織り目", en: "Weave" },
            herringbone: { ja: "ヘリンボーン", en: "Herringbone" },
            triangle: { ja: "三角形", en: "Triangles" },
            hexagon: { ja: "六角形", en: "Hexagons" },
            honeycomb: { ja: "ハニカム", en: "Honeycomb" },
            confetti: { ja: "コンフェッティ", en: "Confetti" },
            confettiDetailed: { ja: "コンフェッティ（詳細）", en: "Confetti (Detailed)" },
            confettiRound: { ja: "コンフェッティ（丸型線端）", en: "Confetti (Round Caps)" },
            diamond: { ja: "ダイヤ", en: "Diamonds" },
            scale: { ja: "うろこ", en: "Fish Scales" },
            shippoFill: { ja: "七宝（塗り）", en: "Shippo (Filled)" },
            tsumiki: { ja: "積木", en: "Tsumiki (Cubes)" },
            irekobishi: { ja: "入子菱", en: "Irekobishi (Nested Rhombi)" },
            waribishi: { ja: "割菱", en: "Waribishi (Split Rhombi)" },
            matsukawa: { ja: "松皮菱", en: "Matsukawabishi (Pine Bark)" },
            fundoFill: { ja: "分銅（塗り）", en: "Fundo (Filled)" },
            kanoko: { ja: "鹿の子", en: "Kanoko (Dappled)" },
            uroko: { ja: "鱗（三角）", en: "Uroko (Triangles)" },
            kazaguruma: { ja: "風車", en: "Kazaguruma (Pinwheels)" },
            samekomon: { ja: "鮫小紋", en: "Same Komon (Shark Skin)" },
            amime: { ja: "網目", en: "Amime (Fishing Net)" },
            kikkoFill: { ja: "亀甲（塗り）", en: "Kikko (Filled)" },
            komochiKikko: { ja: "子持ち亀甲", en: "Komochi Kikko (Nested Hexagons)" },
            hanaKikko: { ja: "亀甲（花入り）", en: "Kikko (with Flowers)" },
            kumiKikko: { ja: "組亀甲", en: "Kumi Kikko (Interlocking Y Shapes)" },
            tsumikiStripe: { ja: "積木（縞）", en: "Tsumiki (Striped)" },
            kagomeLine: { ja: "籠目（線）", en: "Kagome (Lines)" },
            kagomeDouble: { ja: "籠目（二重線）", en: "Kagome (Double Lines)" },
            koji: { ja: "工字つなぎ", en: "Koji (Linked I Shapes)" },
            higakiLine: { ja: "檜垣（線）", en: "Higaki (Lines)" },
            kuginuki: { ja: "釘抜", en: "Kuginuki (Nail Pullers)" },
            umebachi: { ja: "梅鉢", en: "Umebachi (Plum Blossoms)" },
            sakura: { ja: "桜", en: "Sakura (Cherry Blossoms)" },
            kiku: { ja: "菊", en: "Kiku (Chrysanthemums)" },
            tomoe: { ja: "巴", en: "Tomoe (Swirling Commas)" },
            seigaiha: { ja: "青海波", en: "Seigaiha (Waves)" },
            shippo: { ja: "七宝", en: "Shippo (Circles)" },
            asanoha: { ja: "麻の葉", en: "Asanoha (Hemp Leaves)" },
            kikko: { ja: "亀甲", en: "Kikko (Hexagons)" },
            bishamon: { ja: "毘沙門亀甲", en: "Bishamon Kikko" },
            kagome: { ja: "籠目", en: "Kagome (Basket Weave)" },
            sayagata: { ja: "紗綾形", en: "Sayagata" },
            raimon: { ja: "雷紋", en: "Raimon (Square Spirals)" },
            ajiro: { ja: "網代", en: "Ajiro (Interlocking Strips)" },
            higaki: { ja: "檜垣", en: "Higaki (Slanted Boards)" },
            sankuzushi: { ja: "三崩し", en: "Sankuzushi (Triple Strips)" },
            hishi: { ja: "菱", en: "Hishi (Rhombi)" },
            nami: { ja: "波", en: "Nami (Spiral Waves)" },
            tatewaku: { ja: "立涌", en: "Tatewaku (Rising Steam)" },
            fundo: { ja: "分銅つなぎ", en: "Fundo (Linked Weights)" },
            juji: { ja: "十字つなぎ", en: "Juji (Linked Crosses)" },
            houndstooth: { ja: "千鳥格子", en: "Houndstooth" },
            yagasuri: { ja: "矢絣", en: "Yagasuri (Arrow Feathers)" }
        },
        button: {
            renderPreview: { ja: "更新", en: "Update" },
            reshuffle: { ja: "再配置", en: "Reshuffle" },
            reset: { ja: "リセット", en: "Reset" },
            cancel: { ja: "キャンセル", en: "Cancel" },
            ok: { ja: "OK", en: "OK" }
        },
        progress: {
            rendering: { ja: "プレビューを作っています...", en: "Rendering the preview..." },
            listing: { ja: "パターンを読み込み、見本を作っています...", en: "Reading patterns and making samples..." },
            making: { ja: "パターンを敷き詰めています...（{current} / {total}）", en: "Filling with the pattern... ({current} / {total})" }
        },
        alert: {
            noDocument: { ja: "ドキュメントを開いてください。", en: "Please open a document." },
            layerNotEditable: {
                ja: "現在のレイヤーがロックされているか、非表示になっています。\nアートボードを対象にするときは、編集できるレイヤーを選んでください。",
                en: "The current layer is locked or hidden.\nTo fill the artboard, please choose a layer that can be edited."
            },
            noTarget: {
                ja: "長方形・楕円形・多角形などのパスか複合パスを選択してください。\nテキスト、画像、直線、クリッピングパス、ロックしたオブジェクトは対象外です。",
                en: "Please select paths or compound paths such as rectangles, ellipses and polygons.\nText, images, lines, clipping paths and locked objects are not supported."
            },
            noPattern: {
                ja: "開いているドキュメントに、パターンスウォッチがありません。",
                en: "No open document has pattern swatches."
            },
            noSymbol: { ja: "このドキュメントには、シンボルがありません。", en: "This document has no symbols." },
            symbolMissing: { ja: "選んだシンボルが見つかりません。", en: "The chosen symbol was not found." },
            emptyLibrary: { ja: "このライブラリには、パターンがありません。", en: "This library has no patterns." },
            readFailed: { ja: "パターンを読み込めませんでした。\n{message}", en: "The patterns could not be read.\n{message}" },
            renderFailed: { ja: "プレビューを作れませんでした。\n{message}", en: "The preview could not be rendered.\n{message}" },
            sourceChanged: { ja: "選んだドキュメントかパターンが見つかりません。", en: "The chosen document or pattern was not found." },
            tooManyDots: {
                ja: "ドットの数が多すぎます（約{count}個）。\n{limit}個以下になるように、間隔を広げてください。",
                en: "There would be too many dots (about {count}).\nIncrease the gap to bring them down to {limit} or fewer."
            },
            tooManySquares: {
                ja: "マスの数が多すぎます（約{count}個）。\n{limit}個以下になるように、マスの一辺を大きくしてください。",
                en: "There would be too many squares (about {count}).\nIncrease the square side to bring them down to {limit} or fewer."
            },
            tooManyShapes: {
                ja: "図形の数が多すぎます（約{count}個）。\n{limit}個以下になるように、間隔を広げてください。",
                en: "There would be too many shapes (about {count}).\nIncrease the gap to bring them down to {limit} or fewer."
            },
            marginTooLarge: {
                ja: "{count}個のオブジェクトは、［マージン］が大きすぎてパターンを適用する場所がないため、何も作っていません。",
                en: "Nothing was made in {count} objects because the margin leaves no room for the pattern."
            },
            noShapeFits: {
                ja: "{count}個のオブジェクトには、丸ごと収まる図形がないため、何も作っていません。\n図形を小さくするか、［縁で欠ける図形を除く］をオフにしてください。",
                en: "Nothing was made in {count} objects because no shape fits completely inside.\nReduce the size, or turn off Remove Shapes Cut by the Edge."
            },
            swatchFailed: { ja: "パターンスウォッチを作れませんでした。", en: "The pattern swatch could not be made." },
            writeFailed: { ja: "作業用のファイルを書き出せませんでした。\n{path}", en: "A working file could not be written.\n{path}" },
            fillFailed: { ja: "{count}個のオブジェクトで失敗しました。\n{message}", en: "The pattern could not be made in {count} objects.\n{message}" }
        }
    };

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
    // 対象のオブジェクト / Target objects
    // =========================================

    /**
     * 選択から、柄を入れられるパス・複合パスを集める（グループは中まで。このスクリプトで作った柄は除く）
     * @param {Array<PageItem>} selectedItems - 選択
     * @returns {Array<PageItem>} 対象のオブジェクト
     */
    function collectTargetItems(selectedItems) {
        var targetItems = [];

        /**
         * 1つのオブジェクトを調べて、対象なら足す
         * @param {PageItem} item - 調べるオブジェクト
         * @returns {void}
         */
        function collectFrom(item) {
            if (item.note === ART_NOTE) return;
            if (item.typename === "GroupItem") {
                for (var i = 0; i < item.pageItems.length; i++) collectFrom(item.pageItems[i]);
                return;
            }
            if (!isFillableItem(item)) return;
            var bounds = item.geometricBounds;
            if (bounds[2] - bounds[0] < MIN_SIDE_PT || bounds[1] - bounds[3] < MIN_SIDE_PT) return;
            targetItems.push(item);
        }

        for (var i = 0; i < selectedItems.length; i++) {
            var selectedItem = selectedItems[i];
            /* 複合パスの一部だけを選んでいるときは、複合パス全体を対象にする / a path inside a compound path stands for the whole */
            if (selectedItem.typename === "PathItem" && selectedItem.parent.typename === "CompoundPathItem") selectedItem = selectedItem.parent;
            if (!isInsideArt(selectedItem) && !containsItem(targetItems, selectedItem)) collectFrom(selectedItem);
        }
        return targetItems;
    }

    /**
     * 柄を入れられるオブジェクトか（編集できるパス・複合パスで、クリッピングパスやガイドではないもの）
     * @param {PageItem} item - 調べるオブジェクト
     * @returns {boolean} 入れられれば true
     */
    function isFillableItem(item) {
        if (!item.editable) return false;
        if (item.typename !== "PathItem" && (item.typename !== "CompoundPathItem" || item.pathItems.length === 0)) return false;
        var stylePath = getStylePath(item);
        return !stylePath.guides && (!stylePath.clipping || isOwnMask(item));
    }

    /**
     * 塗りや線を持つパスを返す（複合パスでは最初のパス）
     * @param {PageItem} item - パスか複合パス
     * @returns {PathItem} パス
     */
    function getStylePath(item) {
        return item.typename === "CompoundPathItem" ? item.pathItems[0] : item;
    }

    /**
     * このスクリプトが、元のオブジェクトをクリッピングマスクにしたものか
     * @param {PageItem} item - 調べるオブジェクト
     * @returns {boolean} そうなら true
     */
    function isOwnMask(item) {
        return item.parent.typename === "GroupItem" && item.parent.note === WRAPPER_NOTE && item.parent.clipped;
    }

    /**
     * このスクリプトで作った柄の中にあるオブジェクトか
     * @param {PageItem} item - 調べるオブジェクト
     * @returns {boolean} 中にあれば true
     */
    function isInsideArt(item) {
        for (var container = item.parent; container && container.typename === "GroupItem"; container = container.parent) {
            if (container.note === ART_NOTE) return true;
        }
        return false;
    }

    /**
     * 配列にオブジェクトが入っているか
     * @param {Array<PageItem>} items - 配列
     * @param {PageItem} item - 探すオブジェクト
     * @returns {boolean} 入っていれば true
     */
    function containsItem(items, item) {
        for (var i = 0; i < items.length; i++) if (items[i] === item) return true;
        return false;
    }

    /**
     * オブジェクトの形を DotShape にする（角丸などのライブコーナーは、反映した形になる）
     * @param {PageItem} item - パスか複合パス
     * @returns {DotShape} 形（pt）
     */
    function readTargetShape(item) {
        var bounds = item.geometricBounds;
        var center = [(bounds[0] + bounds[2]) / 2, (bounds[1] + bounds[3]) / 2];
        var paths = item.typename === "CompoundPathItem" ? item.pathItems : [item];
        var edges = [];
        var contours = [];
        for (var i = 0; i < paths.length; i++) {
            var nodes = readPathNodes(paths[i], center);
            contours.push(nodes);
            appendEdges(edges, flattenNodes(nodes));
        }
        return { width: bounds[2] - bounds[0], height: bounds[1] - bounds[3], edges: edges, contours: contours, center: center };
    }

    /**
     * パスを、中心を原点にした点にする
     * @param {PathItem} path - パス
     * @param {Array<number>} center - 原点にする位置の [x, y]
     * @returns {Array<Object>} createNode() の点
     */
    function readPathNodes(path, center) {
        function toCentered(point) { return [point[0] - center[0], point[1] - center[1]]; }
        var nodes = [];
        for (var i = 0; i < path.pathPoints.length; i++) {
            var pathPoint = path.pathPoints[i];
            nodes.push(createNode(toCentered(pathPoint.anchor), toCentered(pathPoint.leftDirection), toCentered(pathPoint.rightDirection)));
        }
        if (!path.closed && nodes.length > 0) {
            /* 開いたパスは、塗りと同じく始点と終点を直線で結ぶ / an open path is closed with a straight line, as its fill is */
            nodes[0].left = nodes[0].anchor;
            nodes[nodes.length - 1].right = nodes[nodes.length - 1].anchor;
        }
        return nodes;
    }

    /**
     * 2点の距離を返す
     * @param {Array<number>} pointA - [x, y]
     * @param {Array<number>} pointB - [x, y]
     * @returns {number} 距離
     */
    function getDistance(pointA, pointB) {
        var dx = pointB[0] - pointA[0];
        var dy = pointB[1] - pointA[1];
        return Math.sqrt(dx * dx + dy * dy);
    }

    // =========================================
    // 設定の保存 / Saved settings
    // =========================================

    /**
     * @typedef {Object} FillSettings - 長さはすべて pt
     * @property {string} sourceKey - 参照元のキー（PatternSource の key）
     * @property {string} patternName - パターン名（基本パターンのときは BASIC_PATTERNS の key）
     * @property {number} scale - 拡大・縮小率（％）
     * @property {number} angle - 角度（°）
     * @property {number} marginPt - マージン（オブジェクトの縁から内側に空けるアキ。負の値なら外側へ広げる）
     * @property {number} basicSizePt - 基本パターンの直径・太さ
     * @property {number} basicGapPt - 基本パターンの間隔（図形どうしの余白）。ドットでは横の間隔
     * @property {number} basicGapYPt - ドットの縦の間隔（図形どうしの余白）
     * @property {boolean} matchesGap - 間隔を大きさ（basicSizePt）と同じにするなら true
     * @property {boolean} linksPitch - 縦の間隔を横と同じにするなら true
     * @property {number} sizeJitter - ドット・多角形の大きさのゆらぎ（％）
     * @property {string} sizeGradient - ドットの大きさ・線の太さのグラデーション（SIZE_GRADIENTS の key。波線・方眼とシンボルには使わない）
     * @property {number} density - ランダムのドットと多角形の密度（％）
     * @property {boolean} keepsOverflow - 縁で欠ける図形も残すなら true
     * @property {number} randomSeed - 乱数の種（保存した値は使わない。実行するたびに変える）
     * @property {string} colorName - 基本パターンのカラー（スウォッチ名）。空なら黒
     * @property {string} edgeFit - 両端の扱い（EDGE_FITS の1つ）
     * @property {string} lineKey - ［向き］で選んでいる斜線（BASIC_PATTERNS の group が "line" の key）
     * @property {string} waveKey - 波線の［形］で選んでいるもの（BASIC_PATTERNS の group が "wave" の key）
     * @property {string} gridKey - 方眼の［形］で選んでいるもの（BASIC_PATTERNS の group が "grid" の key）
     * @property {string} ginghamKey - ギンガムチェックの［形］で選んでいるもの（BASIC_PATTERNS の group が "gingham" の key）
     * @property {string} confettiKey - コンフェッティの［形］で選んでいるもの（BASIC_PATTERNS の group が "confetti" の key）
     * @property {string} polygonShapeKey - ［形］で選んでいる図形（BASIC_PATTERNS の group が "polygon" の key）。v1.11.2 までの polygonKey は、初期値が違うので引き継がない
     * @property {string} symbolLayout - シンボルの並べ方（BASIC_PATTERNS のドットの key）。基本パターンのドットを選ぶと、その並べ方になる
     * @property {string} backgroundName - 基本パターンの背景色（スウォッチ名）。空なら変更しない、NO_BACKGROUND なら塗りなし
     * @property {boolean} fillsClearParts - 図形や線のない部分（透過部分）も図形にするなら true
     * @property {string} previewBackdrop - プレビューの背景（PREVIEW_BACKDROPS の key）
     * @property {boolean} expandsPattern - 通常のパスに変換するなら true
     * @property {boolean} appliesToOriginal - 元のオブジェクトに適用するなら true。false なら、元を残して複製に適用する
     * @property {boolean} makesSwatch - 基本パターンをパターンスウォッチにするなら true（canMakeSwatch() の柄だけ）
     */

    /**
     * 設定の初期値を作る
     * @returns {FillSettings} 初期値
     */
    function createDefaultSettings() {
        var rulerUnit = getUnitInfo();

        /**
         * mm で決めた初期値を pt にする。ルーラーの単位が pt・px のときは、きりのよい値にする
         * @param {number} millimeters - 初期値（mm）
         * @returns {number} 長さ（pt）
         */
        function toDefaultLength(millimeters) {
            var lengthPt = unitToPt(millimeters, UNITS[1]);
            return rulerUnit.label === "pt" || rulerUnit.label === "px" ? Math.round(lengthPt) : lengthPt;
        }

        return {
            sourceKey: "basic", patternName: "", lineKey: DEFAULT_LINE, waveKey: DEFAULT_WAVE, gridKey: DEFAULT_GRID, ginghamKey: DEFAULT_GINGHAM, confettiKey: DEFAULT_CONFETTI, polygonShapeKey: DEFAULT_POLYGON, scale: DEFAULT_SCALE, angle: DEFAULT_ANGLE,
            basicSizePt: toDefaultLength(DEFAULT_BASIC_SIZE_MM), basicGapPt: toDefaultLength(DEFAULT_BASIC_GAP_MM),
            basicGapYPt: toDefaultLength(DEFAULT_BASIC_GAP_MM), marginPt: toDefaultLength(DEFAULT_MARGIN_MM),
            matchesGap: DEFAULT_MATCHES_GAP, linksPitch: DEFAULT_LINKS_PITCH, sizeJitter: DEFAULT_SIZE_JITTER, sizeGradient: DEFAULT_SIZE_GRADIENT, density: DEFAULT_DENSITY,
            keepsOverflow: DEFAULT_KEEPS_OVERFLOW, expandsPattern: DEFAULT_EXPANDS_PATTERN, makesSwatch: DEFAULT_MAKES_SWATCH, appliesToOriginal: DEFAULT_APPLIES_TO_ORIGINAL,
            colorName: "", edgeFit: DEFAULT_EDGE_FIT, backgroundName: DEFAULT_BACKGROUND_NAME, fillsClearParts: DEFAULT_FILLS_CLEAR_PARTS, previewBackdrop: DEFAULT_PREVIEW_BACKDROP, symbolLayout: DEFAULT_SYMBOL_LAYOUT, randomSeed: createRandomSeed()
        };
    }

    /**
     * 長さの入力欄の、∧∨での増減量を決める
     * @param {{pointsPerUnit: number}} rulerUnit - ルーラーの単位
     * @returns {number} 増減量（ルーラーの単位）
     */
    function getLengthStep(rulerUnit) {
        var millimetersPerUnit = ptToUnit(unitToPt(1, rulerUnit), UNITS[1]);
        if (millimetersPerUnit > 5) return 0.05;
        return millimetersPerUnit < 0.9 ? 1 : 0.5;
    }

    /**
     * 図形の中心から、横に隣り合う図形の中心までの距離を求める
     * @param {Object} settings - FillSettings のうち、大きさと間隔
     * @returns {number} 距離（pt）
     */
    function getPitchX(settings) {
        return settings.basicSizePt + settings.basicGapPt;
    }

    /**
     * ドットの中心から、縦に隣り合うドットの中心までの距離を求める
     * @param {Object} settings - FillSettings のうち、大きさと間隔
     * @returns {number} 距離（pt）
     */
    function getPitchY(settings) {
        return settings.basicSizePt + settings.basicGapYPt;
    }

    // =========================================
    // ドットの配置 / Dot placement
    // =========================================
    /* 並べ方・ランダムの置き方は、TileInsideShape.jsx（オブジェクトの内側に敷き詰め）をもとに、タイルを円に限ったもの
       The layouts and the random placement come from TileInsideShape.jsx, reduced to circular tiles */

    /* 並べ方ごとのずらし方（"rows" は1行おきに横、"columns" は1列おきに縦）
       How each layout offsets: "rows" shifts every other row, "columns" every other column */
    var BRICK_DIRECTIONS = { brick: "rows", brickVertical: "columns", hexagon: "rows" };
    var DIAMOND_HEIGHT_RATIO = 1.5; /* ダイヤの、幅に対する高さの比率 / height of a diamond relative to its width */
    var HEXAGON_ROW_RATIO = Math.sqrt(3) / 2; /* 六角形で行の送りに掛ける比率 / row step ratio of the hexagonal layout */
    var RANDOM_ATTEMPTS_PER_CELL = 20;    /* ランダムで、マス1つあたりに位置を試す回数 / positions tried per grid cell when placing at random */
    var CURVE_FLATTEN_STEPS = 16;         /* 曲線の区間を折れ線に分ける数 / line segments per curved segment */
    var FIT_CELL_COUNT = 20;              /* 図形が収まるか調べるとき、形の長いほうの辺を分ける数 / cells along the longer side when testing what fits */
    var EDGE_TOLERANCE = 0.001;           /* 輪郭にちょうど接するドットを残すための許容値 / keeps dots that just touch the outline */
    var CIRCLE_HANDLE_RATIO = 0.5522847498; /* 円を4本のベジェ曲線で描くときのハンドルの比率 / Bezier handle ratio for a circle */

    /**
     * @typedef {Object} DotShape - ドットを収める形。中心が原点、Y は上が正
     * @property {number} width - 幅
     * @property {number} height - 高さ
     * @property {Array<{x1: number, y1: number, x2: number, y2: number}>} edges - 輪郭の辺
     * @property {Array<Array<Object>>} [contours] - 曲線のままの輪郭（createNode() の点。readTargetShape() のときだけ）
     * @property {Array<number>} [center] - ドキュメントでの中心の [x, y]（同上）
     */

    /**
     * @typedef {Object} DotLayout - ドットの並べ方。長さの単位は DotShape と同じ
     * @property {string} type - "grid"・"brick"・"brickVertical"・"hexagon"・"random"
     * @property {number} size - 直径
     * @property {number} pitchX - 横の間隔（中心から中心まで）
     * @property {number} pitchY - 縦の間隔（中心から中心まで）
     * @property {number} angle - 並びの角度（°、反時計回りが正）
     * @property {Array<number>|null} phase - 両端をそろえるときの起点のずれ（送りに対する割合 [横, 縦]）。null なら自動
     * @property {number} sizeJitter - 大きさのゆらぎ（％）
     * @property {number} density - 密度（％、ランダムのときだけ使う）
     * @property {number} seed - 乱数の種
     * @property {number} offset - 形を広げる量（負の値で内側に縮める）
     * @property {boolean} keepsOverflow - 縁で欠ける図形も残すなら true
     * @property {{width: number, height: number, angle: number}|null} [box] - シンボルを囲む長方形の、直径に対する幅と高さの割合と、角度（°）。ドットでは null
     */

    /**
     * 種から毎回同じ順に 0 以上 1 未満の乱数を返す関数を作る
     * @param {number} seed - 種（1〜2147483646 の整数）
     * @returns {Function} 呼ぶたびに次の乱数を返す関数
     */
    function createSeededRandom(seed) {
        var state = seed;
        return function () {
            /* Park-Miller 法。積は 2^53 未満なので誤差は出ない / Park-Miller; the product stays below 2^53, so it is exact */
            state = (state * 16807) % 2147483647;
            return (state - 1) / 2147483646;
        };
    }

    /**
     * 種から、用途ごとに別の乱数列を引くための種を作る
     * @param {number} seed - 元の種
     * @param {number} salt - 用途ごとの番号
     * @returns {number} 新しい種
     */
    function deriveSeed(seed, salt) {
        return ((seed - 1 + salt * 7919) % 2147483646) + 1;
    }

    /**
     * ランダムな並びの種を新しく作る
     * @returns {number} 種（1〜2147483646 の整数）
     */
    function createRandomSeed() {
        return Math.floor(Math.random() * 2147483646) + 1;
    }

    /**
     * 整数が奇数か判定する（負の数も扱う）
     * @param {number} value - 整数
     * @returns {boolean} 奇数なら true
     */
    function isOdd(value) {
        return value % 2 !== 0;
    }

    /**
     * 頂点を順に結ぶ辺を足す（最後の頂点と最初の頂点も結ぶ）
     * @param {Array<Object>} edges - 足す先
     * @param {Array<Array<number>>} points - 頂点の [x, y]
     * @returns {void}
     */
    function appendEdges(edges, points) {
        for (var i = 0; i < points.length; i++) {
            var next = points[(i + 1) % points.length];
            if (points[i][0] === next[0] && points[i][1] === next[1]) continue;
            edges.push({ x1: points[i][0], y1: points[i][1], x2: next[0], y2: next[1] });
        }
    }

    /**
     * 長方形の DotShape を作る
     * @param {number} width - 幅
     * @param {number} height - 高さ
     * @returns {DotShape} 形
     */
    function createRectangleShape(width, height) {
        var edges = [];
        appendEdges(edges, [[-width / 2, -height / 2], [width / 2, -height / 2], [width / 2, height / 2], [-width / 2, height / 2]]);
        return { width: width, height: height, edges: edges };
    }

    /**
     * ベジェ曲線を折れ線の頂点にして足す（始点は含めない）
     * @param {Array<Array<number>>} points - 足す先
     * @param {Array<number>} start - 始点
     * @param {Array<number>} startHandle - 始点側のハンドル
     * @param {Array<number>} endHandle - 終点側のハンドル
     * @param {Array<number>} end - 終点
     * @returns {void}
     */
    function appendCurve(points, start, startHandle, endHandle, end) {
        for (var i = 1; i <= CURVE_FLATTEN_STEPS; i++) {
            var t = i / CURVE_FLATTEN_STEPS;
            var u = 1 - t;
            points.push([
                u * u * u * start[0] + 3 * u * u * t * startHandle[0] + 3 * u * t * t * endHandle[0] + t * t * t * end[0],
                u * u * u * start[1] + 3 * u * u * t * startHandle[1] + 3 * u * t * t * endHandle[1] + t * t * t * end[1]
            ]);
        }
    }

    /**
     * 輪郭の点を作る
     * @param {Array<number>} anchor - アンカーポイントの [x, y]
     * @param {Array<number>} [left] - 前の点の側のハンドル。省くとアンカーポイントと同じ（直線）
     * @param {Array<number>} [right] - 次の点の側のハンドル
     * @returns {{anchor: Array<number>, left: Array<number>, right: Array<number>}} 点
     */
    function createNode(anchor, left, right) {
        return { anchor: anchor, left: left || anchor, right: right || anchor };
    }

    /**
     * 輪郭を折れ線の頂点にする
     * @param {Array<Object>} nodes - createNode() の点
     * @returns {Array<Array<number>>} 頂点の [x, y]
     */
    function flattenNodes(nodes) {
        var points = [];
        for (var i = 0; i < nodes.length; i++) {
            var from = nodes[i];
            var to = nodes[(i + 1) % nodes.length];
            var isStraight = getDistance(from.anchor, from.right) < EDGE_TOLERANCE && getDistance(to.anchor, to.left) < EDGE_TOLERANCE;
            if (isStraight) points.push(to.anchor);
            else appendCurve(points, from.anchor, from.right, to.left, to.anchor);
        }
        return points;
    }

    /**
     * 頂点の外接矩形を返す
     * @param {Array<Array<Array<number>>>} contours - 輪郭ごとの頂点
     * @returns {{left: number, top: number, right: number, bottom: number}} 外接矩形（top が小さい値）
     */
    function getPointsBounds(contours) {
        var bounds = { left: Infinity, top: Infinity, right: -Infinity, bottom: -Infinity };
        for (var i = 0; i < contours.length; i++) {
            for (var j = 0; j < contours[i].length; j++) {
                bounds.left = Math.min(bounds.left, contours[i][j][0]);
                bounds.right = Math.max(bounds.right, contours[i][j][0]);
                bounds.top = Math.min(bounds.top, contours[i][j][1]);
                bounds.bottom = Math.max(bounds.bottom, contours[i][j][1]);
            }
        }
        return bounds;
    }

    /**
     * 円が形に収まるか判定する。中心から輪郭までの最短距離を、中心が形の外なら負にして、半径と比べる
     * @param {DotShape} shape - 形
     * @param {number} x - 中心の X 座標
     * @param {number} y - 中心の Y 座標
     * @param {number} radius - 半径
     * @param {DotLayout} dotLayout - 並べ方（offset と keepsOverflow を使う）
     * @returns {boolean} 残すなら true（はみ出すドットも残すときは、少しでも形にかかれば true）
     */
    function isDotFitting(shape, x, y, radius, dotLayout) {
        var box = dotLayout.box;
        /* シンボルの角は、円の外に出る / the corners of a symbol reach beyond the circle */
        var reach = dotLayout.keepsOverflow ? radius * (box ? Math.sqrt(box.width * box.width + box.height * box.height) : 1) : dotLayout.offset - radius + EDGE_TOLERANCE;
        /* 外接矩形だけでわかるものを先に除く / drop what the bounds alone can rule out */
        if (Math.abs(x) > shape.width / 2 + reach || Math.abs(y) > shape.height / 2 + reach) return false;
        var nearestSquare = Infinity;
        var isInside = false;
        for (var i = 0; i < shape.edges.length; i++) {
            var edge = shape.edges[i];
            var dx = edge.x2 - edge.x1;
            var dy = edge.y2 - edge.y1;
            var fromX = x - edge.x1;
            var fromY = y - edge.y1;
            if ((edge.y1 > y) !== (edge.y2 > y) && fromX < dx * fromY / dy) isInside = !isInside;
            var position = (fromX * dx + fromY * dy) / (dx * dx + dy * dy);
            if (position < 0) position = 0;
            else if (position > 1) position = 1;
            var gapX = fromX - dx * position;
            var gapY = fromY - dy * position;
            var square = gapX * gapX + gapY * gapY;
            if (square < nearestSquare) nearestSquare = square;
        }
        var isFitting = (isInside ? Math.sqrt(nearestSquare) : -Math.sqrt(nearestSquare)) + reach > 0;
        return isFitting && box && !dotLayout.keepsOverflow ? areCornersFitting(shape, x, y, radius, dotLayout) : isFitting;
    }

    /**
     * シンボルを囲む長方形の四隅が、形に収まるか判定する
     * @param {DotShape} shape - 形
     * @param {number} x - 中心の X 座標
     * @param {number} y - 中心の Y 座標
     * @param {number} radius - 長いほうの辺の半分
     * @param {DotLayout} dotLayout - 並べ方（offset と box を使う）
     * @returns {boolean} 収まれば true
     */
    function areCornersFitting(shape, x, y, radius, dotLayout) {
        var radians = dotLayout.box.angle * Math.PI / 180;
        var cosValue = Math.cos(radians);
        var sinValue = Math.sin(radians);
        var pointLayout = { offset: dotLayout.offset, keepsOverflow: false };
        for (var i = 0; i < 4; i++) {
            var cornerX = (i % 2 === 0 ? -1 : 1) * radius * dotLayout.box.width;
            var cornerY = (i < 2 ? -1 : 1) * radius * dotLayout.box.height;
            if (!isDotFitting(shape, x + cornerX * cosValue - cornerY * sinValue, y + cornerX * sinValue + cornerY * cosValue, 0, pointLayout)) return false;
        }
        return true;
    }

    /**
     * 負のマージンで、縁から外側へ広げる幅を求める
     * @param {number} margin - マージン（pt）
     * @returns {number} 広げる幅（pt）。マージンが0以上なら0
     */
    function getOverhang(margin) {
        return Math.max(0, -margin);
    }

    /**
     * 負のマージンで広がる分も含めた、オブジェクトの大きさを求める
     * @param {{width: number, height: number}} frameSize - オブジェクトの大きさ（pt）
     * @param {number} margin - マージン（pt）
     * @returns {{width: number, height: number}} 大きさ（pt）
     */
    function getFilledSize(frameSize, margin) {
        return { width: frameSize.width + getOverhang(margin) * 2, height: frameSize.height + getOverhang(margin) * 2 };
    }

    /**
     * 形を覆うのに必要なマスの数を見積もる（多すぎるときに、計算の前に止めるため）
     * @param {DotShape} shape - 形
     * @param {DotLayout} dotLayout - 並べ方
     * @returns {number} マスの数
     */
    function estimateDotCount(shape, dotLayout) {
        var rowRatio = dotLayout.type === "hexagon" ? HEXAGON_ROW_RATIO : 1;
        return shape.width * shape.height / (dotLayout.pitchX * dotLayout.pitchY * rowRatio);
    }

    /**
     * 並べ方に応じて、ドットの位置と大きさを決める
     * @param {DotShape} shape - 形
     * @param {DotLayout} dotLayout - 並べ方
     * @returns {Array<{x: number, y: number, radius: number}>} ドット
     */
    function computeDots(shape, dotLayout) {
        if (dotLayout.type === "random") return computeRandomDots(shape, dotLayout);
        if (dotLayout.phase) return computeLatticeDots(shape, dotLayout, dotLayout.phase);
        /* 数が多いときは、起点を変えても見た目がほとんど変わらないので試さない / with many dots the origin hardly matters, so skip the trials */
        if (dotLayout.keepsOverflow || estimateDotCount(shape, dotLayout) > MAX_CENTERING_DOT_COUNT) return computeLatticeDots(shape, dotLayout, [0, 0]);
        /* 中心にドットを置くか、ドットの間を置くかを縦横で試し、いちばん多く収まる並びにする
           Try a dot or a gap at the center on each axis and keep the arrangement that fits the most */
        var centerPhases = [[0, 0], [0.5, 0], [0, 0.5], [0.5, 0.5]];
        /* 試すあいだは数だけを数え、選んだ並びだけを作る（作るほど遅くなるため）/ only count while trying, and build just the chosen one; building is what takes time */
        var bestCount = 0;
        var bestPhase = centerPhases[0];
        for (var i = 0; i < centerPhases.length; i++) {
            var candidateCount = computeLatticeDots(shape, dotLayout, centerPhases[i], true);
            if (candidateCount <= bestCount) continue;
            bestCount = candidateCount;
            bestPhase = centerPhases[i];
        }
        return bestCount > 0 ? computeLatticeDots(shape, dotLayout, bestPhase) : [];
    }

    /**
     * グラデーションの傾きを求める。中心からの位置 (x, y) での割合は 0.5 + x * slope.x + y * slope.y（端で 0 と 1）
     * @param {Object} settings - FillSettings のうち、sizeGradient・marginPt
     * @param {{width: number, height: number}} frameSize - オブジェクトの大きさ（pt）
     * @returns {{x: number, y: number}|null} 1pt あたりの変化。グラデーションなしでは null
     */
    function getGradientSlope(settings, frameSize) {
        var direction = SIZE_GRADIENTS[findGradientIndex(settings.sizeGradient)];
        if (direction.key === "none") return null;
        return {
            x: direction.x / Math.max(frameSize.width - settings.marginPt * 2, EDGE_TOLERANCE),
            y: direction.y / Math.max(frameSize.height - settings.marginPt * 2, EDGE_TOLERANCE)
        };
    }

    /**
     * ドットの大きさを、範囲の端から端まで0%〜100%に変える。位置は変えず、小さすぎるドットは除く
     * @param {Array<{x: number, y: number, radius: number}>} dots - computeDots() の結果
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（シンボルでは何もしない）
     * @param {Object} settings - FillSettings のうち、sizeGradient・marginPt
     * @param {{width: number, height: number}} frameSize - オブジェクトの大きさ（pt）
     * @returns {Array<{x: number, y: number, radius: number}>} ドット
     */
    function applySizeGradient(dots, basicPattern, settings, frameSize) {
        var slope = basicPattern.isSymbol ? null : getGradientSlope(settings, frameSize);
        if (!slope) return dots;
        var scaledDots = [];
        for (var i = 0; i < dots.length; i++) {
            var ratio = Math.max(0, Math.min(1, 0.5 + dots[i].x * slope.x + dots[i].y * slope.y));
            var radius = dots[i].radius * ratio;
            if (radius * 2 >= MIN_GRADIENT_DIAMETER) scaledDots.push({ x: dots[i].x, y: dots[i].y, radius: radius });
        }
        return scaledDots;
    }

    /**
     * グラデーションの番号を返す
     * @param {string} gradientKey - SIZE_GRADIENTS の key
     * @returns {number} 番号。なければ 0（なし）
     */
    function findGradientIndex(gradientKey) {
        for (var i = 0; i < SIZE_GRADIENTS.length; i++) if (SIZE_GRADIENTS[i].key === gradientKey) return i;
        return 0;
    }

    /**
     * グリッド・レンガ状・六角形の並びで、形の中心を起点にドットの位置を決める
     * @param {DotShape} shape - 形
     * @param {DotLayout} dotLayout - 並べ方
     * @param {Array<number>} centerPhase - 起点のずれ（送りに対する割合 [横, 縦]）
     * @param {boolean} [countsOnly] - 数だけを返すなら true
     * @returns {Array<{x: number, y: number, radius: number}>|number} ドット（countsOnly なら数）
     */
    function computeLatticeDots(shape, dotLayout, centerPhase, countsOnly) {
        var nextRandom = createSeededRandom(dotLayout.seed);
        var stepX = dotLayout.pitchX;
        var stepY = dotLayout.pitchY * (dotLayout.type === "hexagon" ? HEXAGON_ROW_RATIO : 1);
        var brickDirection = BRICK_DIRECTIONS[dotLayout.type] || "";
        var radians = dotLayout.angle * Math.PI / 180;
        var cosValue = Math.cos(radians);
        var sinValue = Math.sin(radians);
        var coverMargin = dotLayout.keepsOverflow ? dotLayout.size / 2 : Math.max(0, dotLayout.offset);
        var halfWidth = shape.width / 2 + coverMargin;
        var halfHeight = shape.height / 2 + coverMargin;
        /* 並びの向きで測った範囲。ずらした行・列の端も拾うように1マス足す
           The range measured along the layout, plus one cell for the ends of offset rows and columns */
        var columnCount = Math.ceil((halfWidth * Math.abs(cosValue) + halfHeight * Math.abs(sinValue)) / stepX) + 1;
        var rowCount = Math.ceil((halfWidth * Math.abs(sinValue) + halfHeight * Math.abs(cosValue)) / stepY) + 1;
        var dots = [];
        var dotCount = 0;
        for (var row = -rowCount; row <= rowCount; row++) {
            for (var column = -columnCount; column <= columnCount; column++) {
                /* 乱数は、置けるかどうかに関係なく同じ順で引く / draw in the same order whether or not the dot fits */
                var radius = dotLayout.size / 2 * (1 - dotLayout.sizeJitter / 100 * nextRandom());
                var localX = (column + centerPhase[0] + (brickDirection === "rows" && isOdd(row) ? 0.5 : 0)) * stepX;
                var localY = -(row + centerPhase[1] + (brickDirection === "columns" && isOdd(column) ? 0.5 : 0)) * stepY;
                var x = localX * cosValue - localY * sinValue;
                var y = localX * sinValue + localY * cosValue;
                if (!isDotFitting(shape, x, y, radius, dotLayout)) continue;
                dotCount++;
                if (!countsOnly) dots.push({ x: x, y: y, radius: radius });
            }
        }
        return countsOnly ? dotCount : dots;
    }

    /**
     * ランダムな位置を試し、置いたドットと間隔を空けて重ならず、形に収まるものを残す。
     * ［密度］が100%未満なら、その中からその割合だけ残す
     * @param {DotShape} shape - 形
     * @param {DotLayout} dotLayout - 並べ方
     * @returns {Array<{x: number, y: number, radius: number}>} ドット
     */
    function computeRandomDots(shape, dotLayout) {
        var nextRandom = createSeededRandom(deriveSeed(dotLayout.seed, 1));
        var coverMargin = dotLayout.keepsOverflow ? dotLayout.size / 2 : Math.max(0, dotLayout.offset);
        var width = shape.width + coverMargin * 2;
        var height = shape.height + coverMargin * 2;
        var gapX = dotLayout.pitchX - dotLayout.size;
        var gapY = dotLayout.pitchY - dotLayout.size;
        var attemptCount = Math.ceil(width / dotLayout.pitchX) * Math.ceil(height / dotLayout.pitchY) * RANDOM_ATTEMPTS_PER_CELL;
        /* 置いたドットを、いちばん離す距離を1マスにして振り分け、重なりは周りの9マスだけ調べる
           Bucket placed dots by the largest required distance, so overlaps are checked against the 9 neighbors only */
        var bucketSize = Math.max(dotLayout.pitchX, dotLayout.pitchY);
        var dotsByBucket = {};

        function overlapsPlacedDot(x, y, radius, bucketColumn, bucketRow) {
            for (var i = bucketColumn - 1; i <= bucketColumn + 1; i++) {
                for (var j = bucketRow - 1; j <= bucketRow + 1; j++) {
                    var bucketDots = dotsByBucket[i + "," + j];
                    if (!bucketDots) continue;
                    for (var k = 0; k < bucketDots.length; k++) {
                        /* 間隔が直径より小さくても、際限なく重ならないよう間隔の半分は離す
                           Keep half a pitch apart even when the pitch is below the size, so dots do not pile up endlessly */
                        var limitX = Math.max(radius + bucketDots[k].radius + gapX, dotLayout.pitchX / 2);
                        var limitY = Math.max(radius + bucketDots[k].radius + gapY, dotLayout.pitchY / 2);
                        var ratioX = (x - bucketDots[k].x) / limitX;
                        var ratioY = (y - bucketDots[k].y) / limitY;
                        if (ratioX * ratioX + ratioY * ratioY < 1) return true;
                    }
                }
            }
            return false;
        }

        var dots = [];
        for (var attempt = 0; attempt < attemptCount; attempt++) {
            var x = (nextRandom() - 0.5) * width;
            var y = (nextRandom() - 0.5) * height;
            var radius = dotLayout.size / 2 * (1 - dotLayout.sizeJitter / 100 * nextRandom());
            var bucketColumn = Math.floor(x / bucketSize);
            var bucketRow = Math.floor(y / bucketSize);
            if (overlapsPlacedDot(x, y, radius, bucketColumn, bucketRow)) continue;
            if (!isDotFitting(shape, x, y, radius, dotLayout)) continue;
            var dot = { x: x, y: y, radius: radius };
            dots.push(dot);
            var bucketKey = bucketColumn + "," + bucketRow;
            if (!dotsByBucket[bucketKey]) dotsByBucket[bucketKey] = [];
            dotsByBucket[bucketKey].push(dot);
        }
        if (dotLayout.density >= 100) return dots;
        /* 別の乱数列で選ぶ / picked with a separate sequence */
        var thinningRandom = createSeededRandom(deriveSeed(dotLayout.seed, 2));
        var keptDots = [];
        for (var i = 0; i < dots.length; i++) if (thinningRandom() * 100 < dotLayout.density) keptDots.push(dots[i]);
        return keptDots;
    }

    // =========================================
    // 基本パターンのカラー / Colors for the basic patterns
    // =========================================

    /**
     * 見本を描くための、おおよその RGB にする
     * @param {{space: string, values: Array<number>}} colorChoice - カラー
     * @returns {Array<number>} RGBA（0〜1）
     */
    function toPreviewColor(colorChoice) {
        var values = colorChoice.values;
        if (colorChoice.space === "RGB") return [values[0] / 255, values[1] / 255, values[2] / 255, 1];
        var blackRatio = 1 - values[3] / 100;
        return [(1 - values[0] / 100) * blackRatio, (1 - values[1] / 100) * blackRatio, (1 - values[2] / 100) * blackRatio, 1];
    }

    /**
     * 色を薄くする
     * @param {Array<number>} color - RGBA（0〜1）
     * @param {number} tone - 濃さ（1 でそのまま、0 で白）
     * @returns {Array<number>} RGBA（0〜1）
     */
    function lightenColor(color, tone) {
        function lighten(value) { return 1 - (1 - value) * tone; }
        return [lighten(color[0]), lighten(color[1]), lighten(color[2]), 1];
    }

    /**
     * 図形の濃さを返す（ギンガムチェックの薄いマスと、織り目の糸だけが薄い）
     * @param {Object} shape - ドットか多角形
     * @returns {number} 濃さ（1 でカラーそのまま）
     */
    function getShapeTone(shape) {
        if (shape.isLight) return LIGHT_TONE_RATIO;
        return shape.tone || 1;
    }

    /**
     * 濃さごとのブラシを返す関数を作る（同じ濃さのブラシは使い回す）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Array<number>} color - もとの色。RGBA（0〜1）
     * @returns {Function} 濃さを渡すと、ブラシを返す関数
     */
    function createToneBrushes(canvasGraphics, color) {
        var brushes = {};
        return function (tone) {
            if (!brushes["tone:" + tone]) brushes["tone:" + tone] = canvasGraphics.newBrush(canvasGraphics.BrushType.SOLID_COLOR, lightenColor(color, tone));
            return brushes["tone:" + tone];
        };
    }

    // =========================================
    // 基本パターンの見本 / Samples of the basic patterns
    // =========================================

    /**
     * ドットの見本を描く。実際と同じ計算で、間隔 DOT_SAMPLE_PITCH_COUNT 個分の正方形に並べる（マージンは反映しない）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {number} offset - 見本の左上の位置（px）
     * @param {number} side - 見本の一辺（px）
     * @param {DotLayout} dotLayout - 並べ方（pt）
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @param {string} sizeGradient - 大きさのグラデーション（SIZE_GRADIENTS の key）
     * @param {Array<number>} color - 色
     * @param {Array<number>} backgroundColor - 背景色
     * @returns {void}
     */
    function drawDotSample(canvasGraphics, offset, side, dotLayout, basicPattern, sizeGradient, color, backgroundColor) {
        fillThumbnailRect(canvasGraphics, offset, offset, side, side, backgroundColor);
        var dotBrush = canvasGraphics.newBrush(canvasGraphics.BrushType.SOLID_COLOR, color);
        var sampleSide = Math.max(dotLayout.pitchX, dotLayout.pitchY) * DOT_SAMPLE_PITCH_COUNT;
        /* 極端に細長い間隔では、描く数を抑えるために見本を出さない / skip the sample when the pitches differ too much to draw quickly */
        var sampleShape = createRectangleShape(sampleSide, sampleSide);
        if (estimateDotCount(sampleShape, dotLayout) > 1000) return;
        dotLayout.offset = 0;
        dotLayout.keepsOverflow = false; /* マスの外に描かない / never draw outside the cell */
        var cacheKey = [dotLayout.size, dotLayout.pitchX, dotLayout.pitchY, dotLayout.angle, dotLayout.sizeJitter, dotLayout.density, dotLayout.seed, String(dotLayout.phase), sizeGradient].join(",");
        var cached = sampleShapeCache[basicPattern.key];
        if (!cached || cached.key !== cacheKey) {
            cached = { key: cacheKey, dots: applySizeGradient(computeDots(sampleShape, dotLayout), basicPattern, { sizeGradient: sizeGradient, marginPt: 0 }, sampleShape) };
            sampleShapeCache[basicPattern.key] = cached;
        }
        var dots = cached.dots;
        var scale = side / sampleSide;
        for (var i = 0; i < dots.length; i++) {
            var radius = dots[i].radius * scale;
            canvasGraphics.newPath();
            canvasGraphics.ellipsePath(offset + side / 2 + dots[i].x * scale - radius, offset + side / 2 - dots[i].y * scale - radius, radius * 2, radius * 2);
            canvasGraphics.fillPath(dotBrush);
        }
    }

    /**
     * オブジェクトに入れたときのプレビューを計算する。細かすぎて見えないときは、中央部分を拡大する
     * @param {DotShape} frameShape - オブジェクトの形（pt）
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @param {FillSettings} settings - 設定
     * @param {Array<number>} canvasSize - 描く範囲の [幅, 高さ]（px）
     * @returns {Object} プレビュー。scale 倍率、isCropped 中央だけか、dots ドット、bands 線や多角形の頂点（pt、中心が原点）、needsMask 形で切り抜く必要があるか、
     *     statusKey 状態の文言のキー（全体が見えていれば空）、canRender［更新］を使えるか
     */
    function computePreview(frameShape, basicPattern, settings, canvasSize) {
        var isDot = (basicPattern.shape === "dot");
        var pitchX = getPitchX(settings);
        var size = settings.basicSizePt;
        if (isSquarePattern(basicPattern)) pitchX = size * 2;
        var lineLayouts = isLinePattern(basicPattern) ? computeLineLayouts(basicPattern, settings, frameShape) : null;
        if (lineLayouts) pitchX = Math.min(lineLayouts[0].pitch, lineLayouts[lineLayouts.length - 1].pitch);
        var minPitch = isDot ? Math.min(pitchX, getPitchY(settings)) : pitchX;
        var filledSize = getFilledSize(frameShape, settings.marginPt);
        var fitScale = Math.min((canvasSize[0] - PREVIEW_INSET * 2) / filledSize.width, (canvasSize[1] - PREVIEW_INSET * 2) / filledSize.height);
        var scale = Math.max(fitScale, PREVIEW_MIN_PITCH / minPitch);
        var preview = {
            scale: scale, isCropped: scale > fitScale, dots: [], bands: [], needsMask: isLinePattern(basicPattern) || keepsCutShapes(basicPattern, settings), margin: settings.marginPt,
            statusKey: scale > fitScale ? "previewCenter" : "", canRender: false
        };
        var viewWidth = Math.min(filledSize.width, canvasSize[0] / scale);
        var viewHeight = Math.min(filledSize.height, canvasSize[1] / scale);
        if (!isDot) {
            if (basicPattern.shape === "concentric") {
                preview.bands = computeRings(viewWidth, viewHeight, lineLayouts[0]);
                return preview;
            }
            if (basicPattern.shape === "weave") {
                preview.bands = computeWeaveShapes(viewWidth, viewHeight, lineLayouts);
                return preview;
            }
            if (isMotifPattern(basicPattern)) {
                preview.bands = coverAreaWithMotif(viewWidth, viewHeight, lineLayouts[0], false, scale);
                return preview;
            }
            if (lineLayouts) {
                for (var lineIndex = 0; lineIndex < lineLayouts.length; lineIndex++) {
                    var lineLayout = lineLayouts[lineIndex];
                    if (lineLayout.segment) {
                        preview.bands = preview.bands.concat(computeSegmentBands(viewWidth, viewHeight, lineLayout));
                        continue;
                    }
                    if (lineLayout.slope) {
                        preview.bands = preview.bands.concat(computeGradientLineBands(viewWidth, viewHeight, lineLayout));
                        continue;
                    }
                    preview.bands = preview.bands.concat(lineLayout.waveLength ? placeWaves(viewWidth, viewHeight, lineLayout, scale) :
                        computeLineBands(viewWidth, viewHeight, lineLayout.angle, lineLayout.size, lineLayout.pitch, lineLayout.phase));
                }
                return preview;
            }
            if (basicPattern.shape === "confetti") {
                var confettiArea = preview.isCropped ? { width: viewWidth, height: viewHeight } : (preview.needsMask ? createOverflowArea(frameShape, settings) : filledSize);
                preview.bands = varyPolygons(computeConfetti(confettiArea, settings, 0, preview.needsMask ? null : frameShape, basicPattern.isDetailed === true), basicPattern, settings, 0);
                preview.hasRoundEnds = basicPattern.isRound === true; /* drawPreview() が、描きながら丸める / drawPreview() rounds them as it draws */
                return preview;
            }
            var polygonFit = computePolygonFit(basicPattern, settings, frameShape);
            if (!preview.needsMask && !preview.isCropped) {
                preview.bands = computeFittingPolygons(basicPattern, settings, frameShape, polygonFit);
            } else {
                preview.bands = coverAreaWithPolygons(basicPattern, settings, { width: viewWidth, height: viewHeight }, polygonFit);
                if (!preview.needsMask) preview.bands = keepFittingPolygons(preview.bands, frameShape, preview.margin, 0, 0, {});
            }
            preview.bands = varyPolygons(connectGinghamSquares(preview.bands), basicPattern, settings, 0);
            return preview;
        }
        var dotLayout = createDotLayout(basicPattern, settings, 0, frameShape);
        if (!preview.isCropped) {
            preview.dots = applySizeGradient(computeDots(dotLayout.keepsOverflow ? createOverflowArea(frameShape, settings) : frameShape, dotLayout), basicPattern, settings, frameShape);
            return preview;
        }
        var fitsInside = !dotLayout.keepsOverflow;
        dotLayout.keepsOverflow = true; /* 見える範囲の端にかかるドットも描く / also draw dots on the edge of the view */
        var viewDots = computeDots(createRectangleShape(viewWidth, viewHeight), dotLayout);
        dotLayout.keepsOverflow = !fitsInside;
        for (var i = 0; i < viewDots.length; i++) {
            if (isDotFitting(frameShape, viewDots[i].x, viewDots[i].y, viewDots[i].radius, dotLayout)) preview.dots.push(viewDots[i]);
        }
        preview.dots = applySizeGradient(preview.dots, basicPattern, settings, frameShape);
        return preview;
    }

    /**
     * 画像を使うプレビュー（ライブラリ・ドキュメントの柄）を計算する。画像が足りないときは、中央部分だけを見せる
     * @param {DotShape} frameShape - オブジェクトの形（pt）
     * @param {Image} image - 柄の画像。なければ null
     * @param {Array<number>} imageSize - 画像がオブジェクト上で占める [幅, 高さ]（pt）
     * @param {number} margin - 縁から空ける距離（pt）
     * @param {Array<number>} canvasSize - 描く範囲の [幅, 高さ]（px）
     * @returns {Object} computePreview() と同じ形に、image と imageSize を足したもの
     */
    function computeImagePreview(frameShape, image, imageSize, margin, canvasSize) {
        var filledSize = getFilledSize(frameShape, margin);
        var scale = Math.min((canvasSize[0] - PREVIEW_INSET * 2) / filledSize.width, (canvasSize[1] - PREVIEW_INSET * 2) / filledSize.height);
        var isCropped = filledSize.width > imageSize[0] + 0.01 || filledSize.height > imageSize[1] + 0.01;
        if (isCropped) scale = Math.max(scale, canvasSize[0] / imageSize[0], canvasSize[1] / imageSize[1]);
        return {
            scale: scale, isCropped: isCropped, dots: [], bands: [], needsMask: true, margin: margin, image: image, imageSize: imageSize,
            statusKey: !image ? "previewNone" : (isCropped ? "previewCenter" : ""), canRender: false
        };
    }

    /**
     * 柄の端をオブジェクトの両端にそろえられるか（並びが縦横にまっすぐなときだけ。ランダムなドットは除く）
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @param {number} angle - ［角度］の値（°）
     * @returns {boolean} そろえられれば true
     */
    function canFitEdges(basicPattern, angle) {
        if (basicPattern.shape === "concentric") return true; /* 角度を使わない / the angle does not matter */
        if (basicPattern.shape === "line") return (basicPattern.baseAngle + angle) % 90 === 0;
        return basicPattern.layout !== "random" && angle % 90 === 0;
    }

    /**
     * パターンスウォッチにできる柄か（均等にくり返すドット・線・波線・ジグザグ・方眼・織り目・ヘリンボーン・和柄・市松模様・ギンガムチェック）
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @param {number} sizeJitter - 大きさのゆらぎ（％）
     * @param {string} sizeGradient - 大きさのグラデーション（SIZE_GRADIENTS の key）
     * @returns {boolean} できれば true
     */
    function canMakeSwatch(basicPattern, sizeJitter, sizeGradient) {
        if (basicPattern.isSymbol || basicPattern.shape === "concentric") return false;
        if (basicPattern.shape === "dot") return basicPattern.layout !== "random" && sizeJitter === 0 && sizeGradient === "none";
        if (basicPattern.shape === "line") return sizeGradient === "none";
        return isLinePattern(basicPattern) || isSquarePattern(basicPattern);
    }

    /**
     * 今の設定でパターンスウォッチにするか
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @param {Object} settings - FillSettings のうち、makesSwatch・sizeJitter・sizeGradient
     * @returns {boolean} するなら true
     */
    function usesSwatch(basicPattern, settings) {
        return settings.makesSwatch && canMakeSwatch(basicPattern, settings.sizeJitter, settings.sizeGradient);
    }

    /**
     * 柄を通常のパスに変換するか。パターンスウォッチにするときは変換しない
     * @param {Object|null} basicPattern - BASIC_PATTERNS の1つ。ライブラリ・ドキュメントの柄では null
     * @param {Object} settings - FillSettings のうち、expandsPattern・makesSwatch・sizeJitter
     * @returns {boolean} 変換するなら true
     */
    function expandsToPaths(basicPattern, settings) {
        return settings.expandsPattern && !(basicPattern && usesSwatch(basicPattern, settings));
    }

    /**
     * 柄が、オブジェクトの塗りになるか（図形や線を並べず、パターンで塗るもの）
     * @param {Object|null} basicPattern - BASIC_PATTERNS の1つ。ライブラリ・ドキュメントの柄では null
     * @param {Object} settings - FillSettings のうち、expandsPattern・makesSwatch・sizeJitter
     * @returns {boolean} 塗りになるなら true
     */
    function isPatternFill(basicPattern, settings) {
        return basicPattern ? usesSwatch(basicPattern, settings) : !settings.expandsPattern;
    }

    /**
     * 縁で欠ける図形も残すか。フィットで図形やマスを縁で半分にするときと、パターンスウォッチにするときは、［縁で欠ける図形を除く］によらず残す
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @param {Object} settings - FillSettings のうち、edgeFit・angle・keepsOverflow・makesSwatch・sizeJitter・sizeGradient
     * @returns {boolean} 残すなら true
     */
    function keepsCutShapes(basicPattern, settings) {
        return settings.keepsOverflow || usesSwatch(basicPattern, settings) || cutsShapesAtEdges(basicPattern, settings.edgeFit, settings.angle);
    }

    /**
     * フィットが、図形やマスを縁で半分にするものか（［半分］と、余白のマスを半分にするギンガムチェック）
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @param {string} edgeFit - EDGE_FITS の1つ
     * @param {number} angle - ［角度］の値（°）
     * @returns {boolean} 半分にするなら true
     */
    function cutsShapesAtEdges(basicPattern, edgeFit, angle) {
        if (edgeFit === "none" || isLinePattern(basicPattern) || !canFitEdges(basicPattern, angle)) return false;
        return edgeFit === "half" || basicPattern.shape === "gingham";
    }

    /**
     * 図形の大きさを変えずに、指定に最も近い間隔で両端をそろえる（線・ドット用）
     * @param {number} length - そろえる長さ
     * @param {number} size - 線の太さ・ドットの直径
     * @param {number} step - 指定の間隔
     * @param {number} minStep - 間隔の下限。図形どうしがくっつかないようにする
     * @param {string} edgeFit - "half" なら両端に図形の中心、"full" なら両端に図形の縁が来る
     * @returns {{step: number, phase: number}} 間隔と、起点のずれ（0 なら中央に図形、0.5 なら中央に図形の間）
     */
    function fitStep(length, size, step, minStep, edgeFit) {
        /* 両端の図形の、中心から中心まで / between the centers of the first and last shapes */
        var span = edgeFit === "half" ? length : length - size;
        if (span <= 0) return { step: step, phase: 0 };
        if (minStep > step) minStep = 0; /* もともと重ねる指定 / the shapes were meant to overlap */
        var gapCount = Math.max(1, Math.round(span / step));
        while (gapCount > 1 && span / gapCount < minStep) gapCount--;
        if (span / gapCount < minStep) return { step: step, phase: 0 };
        return { step: span / gapCount, phase: isOdd(gapCount) ? 0.5 : 0 };
    }

    /**
     * 線を並べるパターン（線・波線・ジグザグ・同心円・方眼・織り目・ヘリンボーン・和柄・ハニカム）か
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @returns {boolean} 線を並べるなら true
     */
    function isLinePattern(basicPattern) {
        return basicPattern.shape === "line" || basicPattern.shape === "gridLines" || basicPattern.shape === "weave" || basicPattern.shape === "honeycomb" || basicPattern.shape === "concentric" || isWavePattern(basicPattern) || isMotifPattern(basicPattern);
    }

    /**
     * 波線かジグザグか
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @returns {boolean} どちらかなら true
     */
    function isWavePattern(basicPattern) {
        return basicPattern.shape === "wave" || basicPattern.shape === "zigzag";
    }

    /**
     * 波線・ジグザグの並べ方
     * @typedef {Object} WaveLayout
     * @property {number} angle - 線の向き（°）
     * @property {number} size - 太さ（pt）
     * @property {number} pitch - 隣の線までの、縦の距離（pt）
     * @property {number} phase - 起点のずれ（0 なら中心に線、0.5 なら中心に線の間）
     * @property {number} waveLength - 波1つ分の長さ（pt）
     * @property {number} waveHeight - 山から谷までの高さ（pt、太さの中心どうし）
     * @property {boolean} isZigzag - ジグザグなら true
     * @property {boolean} [isMirrored] - 山と谷を逆にするなら true（ハニカム）
     */

    /**
     * 波線・ジグザグの、両端をそろえる前の並べ方を作る。波の大きさは、線の間隔に比例させる。
     * ジグザグは斜めの線どうしの間が指定の間隔になるように、縦の距離を √2 倍にする（折れる角は90°）
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（波線・ジグザグ）
     * @param {number} size - 太さ
     * @param {number} linePitch - 太さ＋間隔
     * @param {number} angle - 線の向き（°）
     * @returns {WaveLayout} 並べ方
     */
    function createWaveLayout(basicPattern, size, linePitch, angle) {
        var isZigzag = (basicPattern.shape === "zigzag");
        var pitch = linePitch * (isZigzag ? Math.SQRT2 : 1);
        return { angle: angle, size: size, pitch: pitch, phase: 0, waveLength: pitch * (isZigzag ? 2 : 4), waveHeight: pitch, isZigzag: isZigzag };
    }

    /**
     * 波線・ジグザグの並べ方を決める。両端をそろえるときは、左右の縁を波の山か谷に合わせ、
     * 上下の縁は、［半分］では線の中心、［ぴったり］では線と線の中央に合わせる（波が平らでなく、縁に沿わせられないため）
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（波線・ジグザグ）
     * @param {Object} settings - FillSettings のうち、間隔・太さ・角度・余白・edgeFit
     * @param {{width: number, height: number}} frameSize - オブジェクトの大きさ（pt）
     * @returns {WaveLayout} 並べ方
     */
    function computeWaveLayout(basicPattern, settings, frameSize) {
        var angle = basicPattern.baseAngle + settings.angle;
        var layout = createWaveLayout(basicPattern, settings.basicSizePt, getPitchX(settings), angle);
        if (settings.edgeFit === "none" || !canFitEdges(basicPattern, settings.angle)) return layout;
        var isVertical = (angle % 180 !== 0);
        var lengthAlong = (isVertical ? frameSize.height : frameSize.width) - settings.marginPt * 2;
        var lengthAcross = (isVertical ? frameSize.width : frameSize.height) - settings.marginPt * 2;
        if (lengthAlong <= 0 || lengthAcross <= 0) return layout;
        var counts = findEvenCounts({ length: lengthAlong, step: layout.waveLength, extra: 0, minCount: 1 }, { length: lengthAcross, step: layout.pitch, extra: 0, minCount: 1 });
        var heightRatio = layout.waveHeight / layout.waveLength;
        layout.waveLength = lengthAlong / counts[0];
        layout.waveHeight = layout.waveLength * heightRatio;
        layout.pitch = lengthAcross / counts[1];
        layout.phase = (isOdd(counts[1]) === (settings.edgeFit === "half")) ? 0.5 : 0;
        return layout;
    }

    /**
     * 波線・ジグザグの1本の上の位置を返す（線の向きを横とし、中心は山）
     * @param {WaveLayout} layout - 並べ方
     * @param {number} position - 山から数えた位置（波の半分を1とする。偶数が山、奇数が谷）
     * @param {number} offset - 線の中心から、線と直角に離す距離（上が正）
     * @returns {Array<number>} [x, y]
     */
    function getWavePoint(layout, position, offset) {
        var halfLength = layout.waveLength / 2;
        var startIndex = Math.floor(position);
        var t = position - startIndex;
        var startY = (isOdd(startIndex) === (layout.isMirrored === true) ? 1 : -1) * layout.waveHeight / 2;
        if (layout.isZigzag) {
            /* 縦にずらすと、角までそろった太さになる / a vertical shift gives an even width, corners included */
            return [position * halfLength, startY * (1 - t * 2) + offset * Math.sqrt(1 + Math.pow(layout.waveHeight / halfLength, 2))];
        }
        /* 山と谷を、水平なハンドルの曲線でつなぐ / crests and troughs joined by curves with horizontal handles */
        var s = 1 - t;
        var x = (startIndex + 3 * s * s * t * WAVE_HANDLE_RATIO + 3 * s * t * t * (1 - WAVE_HANDLE_RATIO) + t * t * t) * halfLength;
        var y = startY * (s * s * s + 3 * s * s * t - 3 * s * t * t - t * t * t);
        var slopeX = 3 * (s * s * WAVE_HANDLE_RATIO + 2 * s * t * (1 - 2 * WAVE_HANDLE_RATIO) + t * t * WAVE_HANDLE_RATIO) * halfLength;
        var slopeY = -12 * s * t * startY;
        var slopeLength = Math.sqrt(slopeX * slopeX + slopeY * slopeY);
        return [x - slopeY / slopeLength * offset, y + slopeX / slopeLength * offset];
    }

    /**
     * 波線・ジグザグの1本を、太さのある輪郭で返す（中心が原点、回転させる前）
     * @param {WaveLayout} layout - 並べ方
     * @param {number} endPosition - 端の位置（getWavePoint() の position。反対の端は負の値）
     * @param {boolean} isCurved - 曲線のハンドル（点の left・right）を付けるなら true。なければ細かい折れ線
     * @param {boolean} [isCoarse] - 折れ線の点を半分にするなら true
     * @returns {Array<Array<number>>} 頂点の [x, y]
     */
    function computeWaveOutline(layout, endPosition, isCurved, isCoarse) {
        var step = layout.isZigzag ? 1 : (isCurved || isCoarse ? 0.25 : 0.125);
        var positions = [-endPosition];
        for (var i = Math.floor(-endPosition / step) + 1; i * step < endPosition - 1e-6; i++) positions.push(i * step);
        positions.push(endPosition);
        var points = [];
        for (var j = 0; j < positions.length; j++) addPoint(j, 1);
        for (var k = positions.length - 1; k >= 0; k--) addPoint(k, -1);
        return points;

        function addPoint(index, side) {
            var offset = layout.size / 2 * side;
            var point = getWavePoint(layout, positions[index], offset);
            if (isCurved && !layout.isZigzag) {
                point.left = getHandle(point, index, index - side, offset);
                point.right = getHandle(point, index, index + side, offset);
            }
            points.push(point);
        }

        /* 隣の点へ向かうハンドル。曲線の傾きから求める / the handle toward a neighbor, from the slope of the curve */
        function getHandle(point, index, neighborIndex, offset) {
            if (neighborIndex < 0 || neighborIndex >= positions.length) return [point[0], point[1]];
            var DELTA = 0.001;
            var distance = positions[neighborIndex] - positions[index];
            var nearPoint = getWavePoint(layout, positions[index] + (distance > 0 ? DELTA : -DELTA), offset);
            var ratio = Math.abs(distance) / 3 / DELTA;
            return [point[0] + (nearPoint[0] - point[0]) * ratio, point[1] + (nearPoint[1] - point[1]) * ratio];
        }
    }

    /**
     * 範囲を覆うのに必要な、波線・ジグザグの長さと本数を求める
     * @param {number} width - 範囲の幅
     * @param {number} height - 範囲の高さ
     * @param {WaveLayout} layout - 並べ方
     * @returns {{endPosition: number, halfCount: number}} 端の位置（波の半分の数）と、中心から片側の本数
     */
    function getWaveReach(width, height, layout) {
        /* 範囲を線の向きに合わせて測る / the area measured along and across the lines */
        var cosValue = Math.abs(Math.cos(layout.angle * Math.PI / 180));
        var sinValue = Math.abs(Math.sin(layout.angle * Math.PI / 180));
        var halfAlong = (width * cosValue + height * sinValue) / 2;
        var halfAcross = (width * sinValue + height * cosValue) / 2;
        return {
            endPosition: Math.ceil(halfAlong / (layout.waveLength / 2)) + 1,
            halfCount: Math.ceil((halfAcross + layout.waveHeight / 2 + layout.size) / layout.pitch + layout.phase)
        };
    }

    /**
     * 範囲を覆う波線・ジグザグを、折れ線で求める。どれも同じ形なので、頂点は使い回す
     * @param {number} width - 範囲の幅
     * @param {number} height - 範囲の高さ
     * @param {WaveLayout} layout - 並べ方
     * @param {number} [scale] - 表示倍率（小さく描くときは、点を減らす）
     * @returns {Array<PlacedShape>} 1本ごとの輪郭（中心が原点、Y は上が正）
     */
    function placeWaves(width, height, layout, scale) {
        var reach = getWaveReach(width, height, layout);
        var points = computeWaveOutline(layout, reach.endPosition, false, layout.waveLength * (scale || 1) < 60);
        var directionX = Math.cos(layout.angle * Math.PI / 180);
        var directionY = Math.sin(layout.angle * Math.PI / 180);
        for (var j = 0; j < points.length; j++) {
            var along = points[j][0];
            var across = points[j][1];
            points[j][0] = directionX * along - directionY * across;
            points[j][1] = directionY * along + directionX * across;
        }
        var waves = [];
        for (var i = -reach.halfCount; i <= reach.halfCount; i++) {
            var shift = (i + layout.phase) * layout.pitch;
            waves.push({ points: points, x: -directionY * shift, y: directionX * shift });
        }
        return waves;
    }

    /**
     * 範囲を覆う波線・ジグザグの輪郭を求める（プレビューと見本用の折れ線）
     * @param {number} width - 範囲の幅
     * @param {number} height - 範囲の高さ
     * @param {WaveLayout} layout - 並べ方
     * @param {number} [scale] - 描くときの倍率（px/pt）。波が小さく見えるときは、点を減らして速くする
     * @returns {Array<Array<Array<number>>>} 線ごとの頂点の [x, y]（中心が原点、Y は上が正）
     */
    function computeWaveBands(width, height, layout, scale) {
        return expandPlacedShapes(placeWaves(width, height, layout, scale));
    }

    /**
     * 並べる線を、向きごとに決める（方眼は2つ、ハニカムは4つ、ほかは1つ）
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（isLinePattern() のもの）
     * @param {Object} settings - FillSettings のうち、間隔・太さ・角度・余白・edgeFit・matchesGap
     * @param {{width: number, height: number}} frameSize - オブジェクトの大きさ（pt）
     * @returns {Array<{angle: number, size: number, pitch: number, phase: number}>} 線の向き（°）と、computeLineLayout() と同じ項目。波線・ジグザグでは WaveLayout。線には、太さのグラデーション slope（getGradientSlope() の結果）も付ける
     */
    function computeLineLayouts(basicPattern, settings, frameSize) {
        if (basicPattern.shape === "gridLines" || basicPattern.shape === "weave") return computeGridLineLayouts(basicPattern, settings, frameSize);
        if (basicPattern.shape === "honeycomb") return computeHoneycombLayouts(basicPattern, settings, frameSize);
        if (isWavePattern(basicPattern)) return [computeWaveLayout(basicPattern, settings, frameSize)];
        if (basicPattern.shape === "concentric") return [computeRingLayout(settings, frameSize)];
        if (isMotifPattern(basicPattern)) return [computeMotifLayout(basicPattern, settings, frameSize)];
        var lineLayout = computeLineLayout(basicPattern, settings, frameSize);
        lineLayout.angle = basicPattern.baseAngle + settings.angle;
        lineLayout.slope = getGradientSlope(settings, frameSize);
        return [lineLayout];
    }

    /**
     * 同心円の間隔を決める。両端をそろえるときは、太さを変えずに間隔を調整し、短いほうの辺に円を合わせる
     * （［ぴったり］では円の外側、［半分］では円の線の中央が縁に来る）
     * @param {Object} settings - FillSettings のうち、間隔・太さ・余白・edgeFit
     * @param {{width: number, height: number}} frameSize - オブジェクトの大きさ（pt）
     * @returns {{angle: number, size: number, pitch: number, phase: number, isConcentric: boolean}} 並べ方。中心に直径 size の円を置き、pitch ごとに広げる
     */
    function computeRingLayout(settings, frameSize) {
        var size = settings.basicSizePt;
        var layout = { angle: 0, size: size, pitch: getPitchX(settings), phase: 0, isConcentric: true };
        if (settings.edgeFit === "none") return layout;
        var span = Math.min(frameSize.width, frameSize.height) / 2 - settings.marginPt - (settings.edgeFit === "full" ? size / 2 : 0);
        if (span < size) return layout;
        var ringCount = Math.max(1, Math.round(span / layout.pitch));
        /* 円どうしがくっつくときは、数を減らす / use fewer rings when they would touch */
        while (ringCount > 1 && span / ringCount < size) ringCount--;
        layout.pitch = span / ringCount;
        return layout;
    }

    /**
     * 範囲を覆う同心円を求める（中央の1つは、穴のない円）
     * @param {number} width - 範囲の幅
     * @param {number} height - 範囲の高さ
     * @param {{size: number, pitch: number}} layout - computeRingLayout() の結果
     * @returns {Array<{x: number, y: number, radius: number, innerRadius: number}>} 円の外側と内側の半径（中心が原点）
     */
    function computeRings(width, height, layout) {
        var halfDiagonal = Math.sqrt(width * width + height * height) / 2;
        var rings = [];
        for (var i = 0; i * layout.pitch - layout.size / 2 < halfDiagonal; i++) {
            rings.push({ x: 0, y: 0, radius: i * layout.pitch + layout.size / 2, innerRadius: Math.max(0, i * layout.pitch - layout.size / 2) });
        }
        return rings;
    }

    /**
     * 同心円を、画面に描くための折れ線にする。外側を1周してから内側を逆に戻り、1つの多角形で輪にする
     * @param {Array<Object>} rings - computeRings() の結果
     * @param {number} scale - 描くときの倍率（大きく見える円ほど細かく分ける）
     * @returns {Array<Array<Array<number>>>} 円ごとの頂点の [x, y]
     */
    function flattenRings(rings, scale) {
        var bands = [];
        for (var i = 0; i < rings.length; i++) {
            var band = [];
            traceRing(rings[i], scale, addPoint);
            bands.push(band);
        }
        return bands;

        function addPoint(x, y) { band.push([x, y]); }
    }

    /**
     * 輪を折れ線でたどる。外側の円を1周し、内側の円を逆向きに戻る
     * @param {{radius: number, innerRadius: number}} ring - computeRings() の1つ
     * @param {number} scale - 表示倍率（小さく描くときは、点を減らす）
     * @param {function(number, number): void} addPoint - 点ごとに x・y を渡して呼ぶ
     * @returns {void}
     */
    function traceRing(ring, scale, addPoint) {
        var stepCount = Math.min(120, Math.max(16, Math.ceil(ring.radius * scale * Math.PI * 2 / 5)));
        var unit = Math.PI * 2 / stepCount;
        var i;
        for (i = 0; i <= stepCount; i++) addPoint(Math.cos(i * unit) * ring.radius, Math.sin(i * unit) * ring.radius);
        for (i = stepCount; ring.innerRadius > 0 && i >= 0; i--) addPoint(Math.cos(i * unit) * ring.innerRadius, Math.sin(i * unit) * ring.innerRadius);
    }

    /**
     * 方眼の線を、横線・縦線の順に決める（角度を付けたときは、横線・縦線をその角度だけ回したもの）。
     * 両端をそろえるときは、線の太さを変えず、マスがなるべく正方形になる本数を選んで、間隔を調整する
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（方眼）
     * @param {Object} settings - FillSettings のうち、間隔・太さ・角度・余白・edgeFit
     * @param {{width: number, height: number}} frameSize - オブジェクトの大きさ（pt）
     * @returns {Array<{angle: number, size: number, pitch: number, phase: number, segment: Object}>} 2つの向きの線。交点で切るときは、線に沿った並べ方 segment {length, pitch, phase} を付ける
     */
    function computeGridLineLayouts(basicPattern, settings, frameSize) {
        var size = settings.basicSizePt;
        var pitch = getPitchX(settings);
        var angle = basicPattern.baseAngle + settings.angle;
        var layouts = [
            { angle: angle, size: size, pitch: pitch, phase: 0 },
            { angle: angle + 90, size: size, pitch: pitch, phase: 0 }
        ];
        if (settings.edgeFit === "none" || !canFitEdges(basicPattern, settings.angle)) return addSegments();
        /* ［ぴったり］は両端の線の中心から中心まで、［半分］は縁から縁まで / between the centers of the first and last lines for "full", from edge to edge for "half" */
        var inset = settings.marginPt * 2 + (settings.edgeFit === "full" ? size : 0);
        var spanX = frameSize.width - inset;
        var spanY = frameSize.height - inset;
        if (spanX < size || spanY < size) return addSegments();
        /* 縦横とも90°の倍数なので、線の向きはページの縦横に合わせ直してよい / at right angles the lines can be named by the page's own axes */
        layouts[0].angle = 0;
        layouts[1].angle = 90;
        var counts = findEvenCounts({ length: spanX, step: pitch, extra: 0, minCount: 1 }, { length: spanY, step: pitch, extra: 0, minCount: 1 });
        fitLines(layouts[0], spanY, counts[1]);
        fitLines(layouts[1], spanX, counts[0]);
        return addSegments();

        /* 交点で切る長さは、交わる線の間隔から決める。中心は線と線の中央 / each segment is centered between two crossing lines */
        function addSegments() {
            for (var i = 0; basicPattern.isOpen && i < 2; i++) {
                var crossing = layouts[1 - i];
                var length = getOpenSegmentLength(size, crossing.pitch);
                if (length > 0) layouts[i].segment = { length: length, pitch: crossing.pitch, phase: crossing.phase + 0.5 };
            }
            return layouts;
        }

        /* 線どうしがくっつくときは、本数を減らす / use fewer lines when they would touch */
        function fitLines(layout, span, gapCount) {
            while (gapCount > 1 && span / gapCount < size) gapCount--;
            layout.pitch = span / gapCount;
            /* ［半分］は、両端のマスが半分になるように、線を間隔の半分だけずらす / "half" moves the lines by half a pitch, so that the cells at both ends are cut in half */
            layout.phase = (isOdd(gapCount) === (settings.edgeFit === "half")) ? 0 : 0.5;
        }
    }

    /**
     * ハニカムの線を、向きと位置ごとに決める。1行おきに裏返したジグザグ2組と、その頂点をつなぐ縦線2組で、六角形の網目にする
     * @param {number} size - 太さ（pt）
     * @param {number} cellWidth - 隣の六角形の中心までの横の距離（pt）
     * @param {number} sideLength - 六角形の縦線の長さ（pt）。正六角形なら cellWidth ÷ √3
     * @param {number} angle - 向き（°）
     * @param {number} shiftRatio - 縦のずれ（くり返しの高さに対する割合）
     * @returns {Array<Object>} computeLineLayouts() と同じ項目の並べ方4つ
     */
    function createHoneycombLayouts(size, cellWidth, sideLength, angle, shiftRatio) {
        var repeatHeight = sideLength * 3; /* 2行でひと組 / two rows make one repeat */
        function createZigzag(isMirrored) {
            return {
                angle: angle, size: size, pitch: repeatHeight, phase: shiftRatio + (isMirrored ? 0.5 : 0),
                waveLength: cellWidth, waveHeight: sideLength / 2, isZigzag: true, isMirrored: isMirrored
            };
        }
        function createWalls(columnPhase, rowPhase) {
            return { angle: angle + 90, size: size, pitch: cellWidth, phase: columnPhase, segment: { length: sideLength, pitch: repeatHeight, phase: shiftRatio + rowPhase } };
        }
        return [createZigzag(false), createZigzag(true), createWalls(0, 0.25), createWalls(0.5, -0.25)];
    }

    /**
     * ハニカムの並べ方を、両端のフィットも含めて決める。比率がなるべく変わらない数を選び、太さは変えない。
     * ［ぴったり］では外側の線が縁に接し、［半分］では線の中心が縁に来る
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（ハニカム）
     * @param {Object} settings - FillSettings のうち、間隔・太さ・角度・余白・edgeFit
     * @param {{width: number, height: number}} frameSize - オブジェクトの大きさ（pt）
     * @returns {Array<Object>} createHoneycombLayouts() の結果
     */
    function computeHoneycombLayouts(basicPattern, settings, frameSize) {
        var size = settings.basicSizePt;
        var cellWidth = getPitchX(settings);
        var sideLength = cellWidth / Math.sqrt(3);
        var angle = basicPattern.baseAngle + settings.angle;
        var plainLayouts = createHoneycombLayouts(size, cellWidth, sideLength, angle, 0);
        if (settings.edgeFit === "none" || !canFitEdges(basicPattern, settings.angle)) return plainLayouts;
        var isTurned = (angle % 180 !== 0);
        var isFull = (settings.edgeFit === "full");
        /* ジグザグの山と谷の、太さの分のはみ出し / how far the line width reaches beyond the crests */
        var insetX = settings.marginPt * 2 + (isFull ? size : 0);
        var insetY = settings.marginPt * 2 + (isFull ? size * 2 / Math.sqrt(3) : 0);
        var lengthX = (isTurned ? frameSize.height : frameSize.width) - insetX;
        var lengthY = (isTurned ? frameSize.width : frameSize.height) - insetY;
        if (lengthX <= 0 || lengthY <= 0) return plainLayouts;
        var rowStep = sideLength * 1.5;
        var extraHeight = isFull ? sideLength / 2 : 0;
        var counts = findEvenCounts({ length: lengthX, step: cellWidth, extra: 0, minCount: 1 }, { length: lengthY, step: rowStep, extra: extraHeight, minCount: 1 });
        var fittedWidth = lengthX / counts[0];
        /* 縁が細くて線どうしがくっつくときは、合わせない / leave it alone when the lines would touch */
        if (fittedWidth <= size) return plainLayouts;
        var fittedSide = sideLength * lengthY / (counts[1] * rowStep + extraHeight);
        /* 行の数が奇数のときは、1行の半分（くり返しの4分の1）ずらして上下をそろえる / an odd number of rows is centered by shifting half a row */
        return createHoneycombLayouts(size, fittedWidth, fittedSide, angle, isOdd(counts[1]) ? 0.25 : 0);
    }

    /**
     * 方眼（交点なし）の、線1本分の長さを返す。太い線でも切れ目が見えるように、交わる線の縁から太さの半分は離す（マスの内側の4分の1まで）
     * @param {number} size - 太さ
     * @param {number} pitch - 交わる線の、中心から中心まで
     * @returns {number} 長さ。マスの内側に幅がなければ 0
     */
    function getOpenSegmentLength(size, pitch) {
        var innerWidth = pitch - size;
        if (innerWidth <= 0.01) return 0;
        var clearance = Math.min(Math.max(innerWidth * OPEN_GRID_CLEARANCE_RATIO, size / 2), innerWidth / 4);
        return innerWidth - clearance * 2;
    }

    /**
     * 線の太さ・間隔・起点を決める。太さが変わるのは、間隔を太さと同じにして両端をそろえるときだけ
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（線）
     * @param {Object} settings - FillSettings のうち、間隔・太さ・角度・余白・edgeFit・matchesGap
     * @param {{width: number, height: number}} frameSize - オブジェクトの大きさ（pt）
     * @returns {{size: number, pitch: number, phase: number}} 太さ、中心から中心まで（pt）、起点のずれ（0 なら中心に線、0.5 なら中心に線の間）
     */
    function computeLineLayout(basicPattern, settings, frameSize) {
        var pitch = getPitchX(settings);
        var size = settings.basicSizePt;
        if (settings.edgeFit === "none" || !canFitEdges(basicPattern, settings.angle)) return { size: size, pitch: pitch, phase: 0 };
        var isVertical = (basicPattern.baseAngle + settings.angle) % 180 !== 0;
        var length = (isVertical ? frameSize.width : frameSize.height) - settings.marginPt * 2;
        if (settings.matchesGap && length > 0) {
            /* 長さを太さ何本分にするか。［ぴったり］では線が1本多いので奇数、［半分］では偶数になる
               How many widths fill the length: odd for "full", which has one more line than gaps, even for "half" */
            var extraLine = settings.edgeFit === "full" ? 1 : 0;
            var gapCount = Math.max(1, Math.round((length / size - extraLine) / 2));
            size = length / (gapCount * 2 + extraLine);
            return { size: size, pitch: size * 2, phase: isOdd(gapCount) ? 0.5 : 0 };
        }
        var fitted = fitStep(length, size, pitch, size, settings.edgeFit);
        return { size: size, pitch: fitted.step, phase: fitted.phase };
    }

    /**
     * ドットの並べ方を、縦横の両端がそろうように調整する。直径は変えない
     * @param {DotLayout} dotLayout - 並べ方（書き換える）
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（ランダムを除くドット）
     * @param {Object} settings - FillSettings のうち、角度・余白・edgeFit
     * @param {{width: number, height: number}} frameSize - オブジェクトの大きさ（pt）
     * @returns {void}
     */
    function fitDotLayout(dotLayout, basicPattern, settings, frameSize) {
        var inset = dotLayout.keepsOverflow ? settings.marginPt : -dotLayout.offset;
        var isTurned = settings.angle % 180 !== 0;
        var lengthX = (isTurned ? frameSize.height : frameSize.width) - inset * 2;
        var lengthY = (isTurned ? frameSize.width : frameSize.height) - inset * 2;
        if (basicPattern.baseAngle === 45) {
            /* 45°のグリッドは、1行おきに半分ずらした並びと同じ / a grid at 45 degrees equals rows with every other one shifted by half */
            dotLayout.type = "brick";
            dotLayout.pitchX *= Math.SQRT2;
            dotLayout.pitchY *= Math.SQRT1_2;
            dotLayout.angle = settings.angle;
        }
        var rowRatio = dotLayout.type === "hexagon" ? HEXAGON_ROW_RATIO : 1;
        var stepY = dotLayout.pitchY * rowRatio;
        /* 指定の間隔と直径の比率までは詰めてよい / may tighten down to the given ratio of diameter to pitch */
        var fittedX = fitStep(lengthX, dotLayout.size, dotLayout.pitchX, dotLayout.pitchX * dotLayout.size / getPitchX(settings), settings.edgeFit);
        var fittedY = fitStep(lengthY, dotLayout.size, stepY, stepY * dotLayout.size / getPitchY(settings), settings.edgeFit);
        dotLayout.pitchX = fittedX.step;
        dotLayout.pitchY = fittedY.step / rowRatio;
        dotLayout.phase = [fittedX.phase, fittedY.phase];
    }

    /**
     * 1方向のくり返し。両端の間の長さは「回数×step＋extra」になる
     * @typedef {Object} FitAxis
     * @property {number} length - そろえる長さ（pt）
     * @property {number} step - くり返しの1つ分
     * @property {number} extra - くり返しに足す長さ（［ぴったり］では図形1つ分）
     * @property {number} minCount - 回数の下限
     */

    /**
     * 縦横のくり返しの回数を、倍率の縦横の差がなるべく小さくなるように選ぶ。次に、もとの大きさに近いものを優先する
     * @param {FitAxis} axisX - 横
     * @param {FitAxis} axisY - 縦
     * @returns {Array<number>} 横と縦の回数
     */
    function findEvenCounts(axisX, axisY) {
        var ASPECT_WEIGHT = 4;   /* 縦横比のくずれを、大きさの変化の何倍重く見るか / how much more distortion counts than a change in size */
        var MAX_SEARCH_COUNT = 20;

        function getScale(axis, count) {
            return axis.length / (count * axis.step + axis.extra);
        }

        /* 倍率 scale に最も近くなる回数（小数）/ the fractional count that would give this scale */
        function getCount(axis, scale) {
            return Math.max(axis.minCount, (axis.length / scale - axis.extra) / axis.step);
        }

        var best = null;
        function tryCounts(countX, countY) {
            var logX = Math.log(getScale(axisX, countX));
            var logY = Math.log(getScale(axisY, countY));
            var cost = Math.abs(logX - logY) * ASPECT_WEIGHT + Math.abs(logX + logY) / 2;
            if (!best || cost < best.cost - 1e-9) best = { cost: cost, counts: [countX, countY] };
        }

        /* 一方の回数を決め、もう一方は、同じ倍率に近い回数を前後2つ試す / fix one count and try the two counts around the same scale for the other */
        function searchFrom(axis, otherAxis, isX) {
            var idealCount = getCount(axis, 1);
            var reach = Math.min(MAX_SEARCH_COUNT, Math.ceil(idealCount * 0.25) + 1);
            for (var count = Math.max(axis.minCount, Math.round(idealCount) - reach); count <= Math.round(idealCount) + reach; count++) {
                var otherCount = getCount(otherAxis, getScale(axis, count));
                for (var i = 0; i < 2; i++) {
                    var candidate = Math.floor(otherCount + EDGE_TOLERANCE) + i;
                    if (isX) tryCounts(count, candidate);
                    else tryCounts(candidate, count);
                }
            }
        }

        searchFrom(axisX, axisY, true);
        searchFrom(axisY, axisX, false);
        return best.counts;
    }

    /**
     * 多角形のパターンの、縦横の両端がそろう並べ方を求める。図形の縦横比は、なるべく変えない。
     * 三角形・六角形・ダイヤは、図形をそのままにして間隔だけを変える。すき間のない並び（市松模様・ギンガムチェックと、間隔が 0 のとき）は、縦横がほぼ同じ倍率になる数を選ぶ
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（線・ドット以外）
     * @param {Object} settings - FillSettings のうち、大きさ・間隔・角度・余白・edgeFit
     * @param {{width: number, height: number}} frameSize - オブジェクトの大きさ（pt）
     * @returns {{scaleX: number, scaleY: number, shiftX: number, shiftY: number, pitch: number, rowPitch: number}|null}
     *     倍率、伸び縮みさせる前のずれ、列と行の間隔（pt）。そろえないときは null
     */
    function computePolygonFit(basicPattern, settings, frameSize) {
        if (settings.edgeFit === "none" || !canFitEdges(basicPattern, settings.angle)) return null;
        var inset = settings.marginPt;
        var isTurned = settings.angle % 180 !== 0;
        var lengthX = (isTurned ? frameSize.height : frameSize.width) - inset * 2;
        var lengthY = (isTurned ? frameSize.width : frameSize.height) - inset * 2;
        if (lengthX <= 0 || lengthY <= 0) return null;

        var isFull = (settings.edgeFit === "full");
        var isGingham = (basicPattern.shape === "gingham");
        var size = settings.basicSizePt;
        var isSquare = isSquarePattern(basicPattern);
        var pitch = isSquare ? size : getPitchX(settings);
        var rowPitch = pitch * getRowRatio(basicPattern);
        var shapeHeight = size;
        if (basicPattern.shape === "triangle") shapeHeight = size * Math.sqrt(3) / 2;
        else if (basicPattern.shape === "hexagon") shapeHeight = size * 2 / Math.sqrt(3);
        else if (basicPattern.shape === "diamond") shapeHeight = size * DIAMOND_HEIGHT_RATIO;

        var hasGap = !isSquare && pitch > size + EDGE_TOLERANCE;
        var fitsShape = !isFull || (lengthX >= size && lengthY >= shapeHeight);
        if (hasGap && fitsShape) {
            var fittedX = fitStep(lengthX, size, pitch, size, settings.edgeFit);
            var fittedY = fitStep(lengthY, shapeHeight, rowPitch, rowPitch * size / pitch, settings.edgeFit);
            var gapShiftX = fittedX.phase * fittedX.step;
            var gapShiftY = fittedY.phase * fittedY.step;
            /* ずれはページの縦横、間隔は並びの向き / the shifts follow the page's axes, the pitches follow the rows */
            return { scaleX: 1, scaleY: 1, shiftX: isTurned ? gapShiftY : gapShiftX, shiftY: isTurned ? gapShiftX : gapShiftY, pitch: fittedX.step, rowPitch: fittedY.step };
        }

        /* ギンガムチェックは、帯と余白の組をくり返しの単位にする。［ぴったり］では両端に余白の半分、［半分］では帯の半分が来る
           The gingham repeats a band and a blank. "full" puts half a blank at each edge, "half" puts half a band there */
        var addsShape = isFull && !isGingham;
        var stepX = isGingham ? size * 2 : pitch;
        var stepY = isGingham ? size * 2 : rowPitch;
        var minCount = addsShape ? 0 : 1;
        var counts = findEvenCounts({ length: lengthX, step: stepX, extra: addsShape ? size : 0, minCount: minCount },
            { length: lengthY, step: stepY, extra: addsShape ? shapeHeight : 0, minCount: minCount });
        var scaleX = lengthX / (counts[0] * stepX + (addsShape ? size : 0));
        var scaleY = lengthY / (counts[1] * stepY + (addsShape ? shapeHeight : 0));

        /* 中央に図形が来ないときは、半分ずらす / shift by half when no shape comes to the center */
        function getShift(count, step) {
            var hasShapeAtCenter = isGingham ? isOdd(count) === isFull : !isOdd(count);
            return hasShapeAtCenter ? 0 : step / 2;
        }

        var shiftX = getShift(counts[0], stepX);
        var shiftY = getShift(counts[1], stepY);
        /* 90°回したときは、ページの縦横に直す / swap to the page's axes when turned by 90 degrees */
        return isTurned ? { scaleX: scaleY, scaleY: scaleX, shiftX: shiftY, shiftY: shiftX, pitch: pitch, rowPitch: rowPitch } :
            { scaleX: scaleX, scaleY: scaleY, shiftX: shiftX, shiftY: shiftY, pitch: pitch, rowPitch: rowPitch };
    }

    /**
     * 行の間隔の、列の間隔に対する比率。三角形・六角形は1行ごとに半分ずらして詰める
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（線・ドット以外）
     * @returns {number} 比率
     */
    function getRowRatio(basicPattern) {
        if (basicPattern.shape === "diamond") return DIAMOND_HEIGHT_RATIO / 2;
        return isSquarePattern(basicPattern) ? 1 : HEXAGON_ROW_RATIO;
    }

    /**
     * 範囲を覆う多角形の柄を、フィットの倍率とずれを反映して並べる
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @param {Object} settings - FillSettings のうち、大きさ・間隔・角度
     * @param {{width: number, height: number}} area - 範囲（pt）
     * @param {Object|null} polygonFit - computePolygonFit() の結果
     * @returns {Array<PlacedShape>} 1つごとの頂点
     */
    function coverAreaWithPolygons(basicPattern, settings, area, polygonFit) {
        var angle = basicPattern.baseAngle + settings.angle;
        var size = settings.basicSizePt;
        var pitch = getPitchX(settings);
        if (!polygonFit) return computePolygons(basicPattern, area.width, area.height, angle, size, pitch, pitch * getRowRatio(basicPattern));
        var polygons = computePolygons(basicPattern, area.width / polygonFit.scaleX + polygonFit.shiftX * 2, area.height / polygonFit.scaleY + polygonFit.shiftY * 2,
            angle, size, polygonFit.pitch, polygonFit.rowPitch);
        if (polygons.length === 0) return polygons;
        var points = [];
        var left = Infinity, right = -Infinity, bottom = Infinity, top = -Infinity;
        for (var i = 0; i < polygons[0].points.length; i++) {
            var point = [polygons[0].points[i][0] * polygonFit.scaleX, polygons[0].points[i][1] * polygonFit.scaleY];
            points.push(point);
            left = Math.min(left, point[0]);
            right = Math.max(right, point[0]);
            bottom = Math.min(bottom, point[1]);
            top = Math.max(top, point[1]);
        }
        var visiblePolygons = [];
        for (var j = 0; j < polygons.length; j++) {
            var polygon = polygons[j];
            polygon.points = points;
            polygon.x = (polygon.x + polygonFit.shiftX) * polygonFit.scaleX;
            polygon.y = (polygon.y + polygonFit.shiftY) * polygonFit.scaleY;
            var isVisible = polygon.x + right > -area.width / 2 + EDGE_TOLERANCE && polygon.x + left < area.width / 2 - EDGE_TOLERANCE &&
                polygon.y + top > -area.height / 2 + EDGE_TOLERANCE && polygon.y + bottom < area.height / 2 - EDGE_TOLERANCE;
            if (isVisible) visiblePolygons.push(polygon);
        }
        return visiblePolygons;
    }

    /**
     * 範囲を覆う線の四隅を求める（線は中心から対称。makeLineFilesInIllustrator() と同じ並び）
     * @param {number} width - 範囲の幅
     * @param {number} height - 範囲の高さ
     * @param {number} angle - 線の角度（°）
     * @param {number} size - 太さ
     * @param {number} pitch - 間隔
     * @param {number} phase - 起点のずれ（間隔に対する割合）
     * @returns {Array<Array<Array<number>>>} 線ごとの四隅の [x, y]（中心が原点、Y は上が正）
     */
    function computeLineBands(width, height, angle, size, pitch, phase) {
        var directionX = Math.cos(angle * Math.PI / 180);
        var directionY = Math.sin(angle * Math.PI / 180);
        var halfLength = Math.sqrt(width * width + height * height) / 2;
        var halfCount = Math.ceil((halfLength + size / 2) / pitch + phase);
        var bands = [];
        for (var i = -halfCount; i <= halfCount; i++) {
            var near = (i + phase) * pitch - size / 2;
            var far = (i + phase) * pitch + size / 2;
            bands.push([
                [-directionX * halfLength - directionY * near, -directionY * halfLength + directionX * near],
                [directionX * halfLength - directionY * near, directionY * halfLength + directionX * near],
                [directionX * halfLength - directionY * far, directionY * halfLength + directionX * far],
                [-directionX * halfLength - directionY * far, -directionY * halfLength + directionX * far]
            ]);
        }
        return bands;
    }

    /**
     * 太さのグラデーションを付けた線の輪郭を求める。線に沿って太さが変わるときは、くさび形になる
     * @param {number} width - 範囲の幅
     * @param {number} height - 範囲の高さ
     * @param {{angle: number, size: number, pitch: number, phase: number, slope: {x: number, y: number}}} layout - computeLineLayouts() の結果（slope のあるもの）
     * @returns {Array<Array<Array<number>>>} 線ごとの頂点の [x, y]（中心が原点、Y は上が正）
     */
    function computeGradientLineBands(width, height, layout) {
        var directionX = Math.cos(layout.angle * Math.PI / 180);
        var directionY = Math.sin(layout.angle * Math.PI / 180);
        var halfLength = Math.sqrt(width * width + height * height) / 2;
        var halfCount = Math.ceil((halfLength + layout.size / 2) / layout.pitch + layout.phase);
        var slopeAlong = directionX * layout.slope.x + directionY * layout.slope.y;
        if (Math.abs(slopeAlong * halfLength) < 1e-6) slopeAlong = 0;
        var bands = [];

        for (var i = -halfCount; i <= halfCount; i++) {
            var across = (i + layout.phase) * layout.pitch;
            var centerRatio = 0.5 + across * (directionX * layout.slope.y - directionY * layout.slope.x);
            /* 太さが 0 になるところで切る / cut the line where its width reaches 0 */
            var start = -halfLength;
            var end = halfLength;
            if (slopeAlong > 0) start = Math.max(start, -centerRatio / slopeAlong);
            if (slopeAlong < 0) end = Math.min(end, -centerRatio / slopeAlong);
            if (start >= end) continue;
            var startSize = layout.size * (centerRatio + start * slopeAlong);
            var endSize = layout.size * (centerRatio + end * slopeAlong);
            if (Math.max(startSize, endSize) < MIN_GRADIENT_DIAMETER) continue;
            var points = [pointAt(start, across - startSize / 2), pointAt(end, across - endSize / 2)];
            /* 太さ 0 の端は、点を1つにする / an end of no width is a single point */
            if (endSize > EDGE_TOLERANCE) points.push(pointAt(end, across + endSize / 2));
            if (startSize > EDGE_TOLERANCE) points.push(pointAt(start, across + startSize / 2));
            bands.push(points);
        }
        return bands;

        function pointAt(along, across) {
            return [directionX * along - directionY * across, directionY * along + directionX * across];
        }
    }

    /**
     * 同じ形を並べるときの、1つ分の図形。頂点の配列はみんなで使い回し、置く位置だけを持つ
     * （ExtendScript は配列やオブジェクトを作るほど遅くなるため。頂点そのものが要るところでは expandPlacedShapes() で展開する）
     * @typedef {Object} PlacedShape
     * @property {Array<Array<number>>} points - 頂点の [x, y]（isLight・tone が付くことがある）。使い回すので書き換えない
     * @property {number} x - 横に置く位置
     * @property {number} y - 縦に置く位置
     * @property {number} [scale] - 頂点に掛ける倍率（省略すると等倍）
     */

    /**
     * 位置だけを持つ図形を、1つごとの頂点の配列に展開する
     * @param {Array<PlacedShape|Array<Array<number>>>} shapes - 図形（頂点の配列が混じっていれば、そのまま返す）
     * @returns {Array<Array<Array<number>>>} 1つごとの頂点の [x, y]（isLight・tone は引き継ぐ）
     */
    function expandPlacedShapes(shapes) {
        var expandedShapes = [];
        for (var i = 0; i < shapes.length; i++) {
            var shape = shapes[i];
            if (!shape.points) {
                expandedShapes.push(shape);
                continue;
            }
            var scale = shape.scale || 1;
            var points = [];
            for (var j = 0; j < shape.points.length; j++) points.push([shape.x + shape.points[j][0] * scale, shape.y + shape.points[j][1] * scale]);
            if (shape.points.isLight) points.isLight = true;
            if (shape.points.tone) points.tone = shape.points.tone;
            expandedShapes.push(points);
        }
        return expandedShapes;
    }

    /**
     * 範囲を覆う、方眼（交点なし）の1方向の線の四隅を求める
     * @param {number} width - 範囲の幅
     * @param {number} height - 範囲の高さ
     * @param {{angle: number, size: number, pitch: number, phase: number, segment: Object}} layout - computeGridLineLayouts() の1つ（segment のあるもの）
     * @returns {Array<PlacedShape>} 線ごとの四隅（中心が原点、Y は上が正）
     */
    function computeSegmentBands(width, height, layout) {
        var directionX = Math.cos(layout.angle * Math.PI / 180);
        var directionY = Math.sin(layout.angle * Math.PI / 180);
        var segment = layout.segment;
        var alongCount = Math.ceil((width * Math.abs(directionX) + height * Math.abs(directionY)) / 2 / segment.pitch) + 1;
        var acrossCount = Math.ceil((width * Math.abs(directionY) + height * Math.abs(directionX)) / 2 / layout.pitch) + 1;
        /* 範囲の外の線は除く / skip segments outside the area */
        var limitX = (width + segment.length * Math.abs(directionX) + layout.size * Math.abs(directionY)) / 2 + EDGE_TOLERANCE;
        var limitY = (height + segment.length * Math.abs(directionY) + layout.size * Math.abs(directionX)) / 2 + EDGE_TOLERANCE;
        var halfLengthX = directionX * segment.length / 2;
        var halfLengthY = directionY * segment.length / 2;
        var halfSizeX = -directionY * layout.size / 2;
        var halfSizeY = directionX * layout.size / 2;
        var corners = [
            [-halfLengthX - halfSizeX, -halfLengthY - halfSizeY], [halfLengthX - halfSizeX, halfLengthY - halfSizeY],
            [halfLengthX + halfSizeX, halfLengthY + halfSizeY], [-halfLengthX + halfSizeX, -halfLengthY + halfSizeY]
        ];
        var bands = [];
        for (var i = -acrossCount; i <= acrossCount; i++) {
            var across = (i + layout.phase) * layout.pitch;
            for (var j = -alongCount; j <= alongCount; j++) {
                var along = (j + segment.phase) * segment.pitch;
                var x = directionX * along - directionY * across;
                var y = directionY * along + directionX * across;
                if (Math.abs(x) > limitX || Math.abs(y) > limitY) continue;
                bands.push({ points: corners, x: x, y: y });
            }
        }
        return bands;
    }

    /**
     * 範囲を覆う織り目（平織り）の図形を求める。全体を下にもぐる糸の色で塗り、その上に、糸のすき間と、上に出る糸を並べる。
     * 縦横の糸は、交わるところごとに交互に上になる
     * @param {number} width - 範囲の幅
     * @param {number} height - 範囲の高さ
     * @param {Array<{angle: number, size: number, pitch: number, phase: number}>} layouts - computeGridLineLayouts() の結果（横糸・縦糸）
     * @returns {Array<PlacedShape>} 塗る順の四隅（中心が原点、Y は上が正）。濃さ tone 付き。最初の1つは全体の長方形
     */
    function computeWeaveShapes(width, height, layouts) {
        var cosValue = Math.cos(layouts[0].angle * Math.PI / 180);
        var sinValue = Math.sin(layouts[0].angle * Math.PI / 180);
        var size = layouts[0].size;
        var pitchX = layouts[1].pitch;
        var pitchY = layouts[0].pitch;
        var gapX = Math.max(pitchX - size, 0);
        var gapY = Math.max(pitchY - size, 0);
        /* 上に出る糸は、隣の糸の手前で終わり、そこから先は下にもぐる / a thread on top ends short of its neighbor, and goes under from there */
        var minShade = size * WEAVE_MIN_SHADE_RATIO;
        var halfLengthX = size / 2 + gapX - Math.max(gapX / 2, minShade);
        var halfLengthY = size / 2 + gapY - Math.max(gapY / 2, minShade);
        var columnCount = Math.ceil((width * Math.abs(cosValue) + height * Math.abs(sinValue)) / 2 / pitchX) + 1;
        var rowCount = Math.ceil((width * Math.abs(sinValue) + height * Math.abs(cosValue)) / 2 / pitchY) + 1;
        var base = [[-width / 2, -height / 2], [width / 2, -height / 2], [width / 2, height / 2], [-width / 2, height / 2]];
        base.tone = WEAVE_SHADE_TONE;
        var hole = createRectangle(gapX / 2, gapY / 2, 1);
        var uprightThread = createRectangle(size / 2, halfLengthY, WEAVE_THREAD_TONE);
        var levelThread = createRectangle(halfLengthX, size / 2, WEAVE_THREAD_TONE);
        var holes = [];
        var threads = [];
        for (var row = -rowCount; row <= rowCount; row++) {
            for (var column = -columnCount; column <= columnCount; column++) {
                var x = (column + layouts[1].phase) * pitchX;
                var y = (row + layouts[0].phase) * pitchY;
                if (gapX > EDGE_TOLERANCE && gapY > EDGE_TOLERANCE) addRectangle(holes, x + pitchX / 2, y + pitchY / 2, hole);
                if (isOdd(row + column)) addRectangle(threads, x, y, uprightThread);
                else addRectangle(threads, x, y, levelThread);
            }
        }
        return [{ points: base, x: 0, y: 0 }].concat(holes, threads);

        /* 中心を原点にした長方形。範囲にかかる距離も控える / a rectangle around the origin, with how far it reaches */
        function createRectangle(halfX, halfY, tone) {
            var acrossX = halfX * cosValue;
            var acrossY = halfX * sinValue;
            var upX = -halfY * sinValue;
            var upY = halfY * cosValue;
            var corners = [[-acrossX - upX, -acrossY - upY], [acrossX - upX, acrossY - upY], [acrossX + upX, acrossY + upY], [-acrossX + upX, -acrossY + upY]];
            corners.tone = tone;
            return { corners: corners, reachX: Math.abs(acrossX) + Math.abs(upX), reachY: Math.abs(acrossY) + Math.abs(upY) };
        }

        /* 範囲にかからないものは除く / skips those outside the area */
        function addRectangle(list, x, y, rectangle) {
            var centerX = x * cosValue - y * sinValue;
            var centerY = x * sinValue + y * cosValue;
            if (Math.abs(centerX) >= width / 2 + rectangle.reachX - EDGE_TOLERANCE) return;
            if (Math.abs(centerY) >= height / 2 + rectangle.reachY - EDGE_TOLERANCE) return;
            list.push({ points: rectangle.corners, x: centerX, y: centerY });
        }
    }

    /**
     * ダイアログボックスに出すパターンの名前を返す。日本語では、和柄に読み方を添える（例：青海波（せいがいは）、七宝（しっぽう）・塗り）。
     * 作ったオブジェクトやスウォッチの名前には、読み方を付けない
     * @param {string} patternKey - BASIC_PATTERNS の key
     * @returns {string} 名前
     */
    function getPatternDisplayName(patternKey) {
        var name = getLabel("basicPattern." + patternKey);
        var reading = PATTERN_READINGS[patternKey];
        if (!reading || uiLang !== "ja") return name;
        var parts = name.match(/^([^（]+)（(.+)）$/);
        return parts ? parts[1] + "（" + reading + "）・" + parts[2] : name + "（" + reading + "）";
    }

    /**
     * くり返しの1つ分を敷き詰めるパターン（ヘリンボーン・和柄）か
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @returns {boolean} どれかなら true
     */
    function isMotifPattern(basicPattern) {
        return basicPattern.isMotif === true;
    }

    /**
     * くり返しの1つ分を作る（太さ・間隔は指定のまま。両端のフィットの前）。
     * 線のパターンは中心線で持ち、finishMotif() で太さを付ける（フィットで伸び縮みさせても、太さが変わらないように）
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（isMotifPattern() のもの）
     * @param {number} size - 線や帯の太さ。千鳥格子・矢絣では幅
     * @param {number} pitch - 隣の線までの距離（太さ＋間隔）
     * @returns {Object} くり返しの width・height、両端をそろえるときの刻み stepX・stepY と、次のもの。
     *     shapes 塗る図形の頂点、strokes 折れ線の頂点、curves 曲線（at(t) で位置を返す関数と start・end・steps・isRound）、
     *     lines 端のない線（通る点 x・y、向き dx・dy、隣の線への移動 nextX・nextY）、strands 両端を斜めに切る帯（from・to と、切る向き cut）
     */
    function createMotif(basicPattern, size, pitch) {
        var builders = {
            seigaiha: createSeigaiha, ajiro: createAjiro, herringbone: createHerringbone, hishi: createHishi, asanoha: createAsanoha, nami: createNami,
            raimon: createRaimon, sankuzushi: createSankuzushi, kagome: createKagome, higaki: createHigaki, sayagata: createSayagata, houndstooth: createHoundstooth,
            yagasuri: createYagasuri, tatewaku: createTatewaku, kikko: createKikko, bishamon: createBishamon, juji: createJuji, shippo: createShippo, fundo: createFundo,
            shippoFill: createShippoFill, tsumiki: createTsumiki, irekobishi: createIrekobishi, waribishi: createWaribishi, matsukawa: createMatsukawa, fundoFill: createFundoFill, kanoko: createKanoko, scale: createScale, uroko: createUroko, kazaguruma: createKazaguruma,
            samekomon: createSamekomon, amime: createAmime, kikkoFill: createKikkoFill, komochiKikko: createKomochiKikko, tsumikiStripe: createTsumikiStripe, kagomeLine: createKagomeLine, kagomeDouble: createKagomeDouble,
            koji: createKoji, higakiLine: createHigakiLine, kuginuki: createKuginuki, umebachi: createUmebachi, sakura: createSakura, kiku: createKiku,
            hanaKikko: createHanaKikko, kumiKikko: createKumiKikko, tomoe: createTomoe
        };
        return builders[basicPattern.shape]();

        function makeMotif(width, height, stepX, stepY, parts) {
            return {
                width: width, height: height, stepX: stepX, stepY: stepY, shapes: parts.shapes || [], strokes: parts.strokes || [],
                curves: parts.curves || [], lines: parts.lines || [], strands: parts.strands || []
            };
        }

        /* 単位の長さで書いた点の並びを、拡大して移す / scales and moves points written in units */
        function place(points, unit, x, y) {
            var placed = [];
            for (var i = 0; i < points.length; i++) placed.push([points[i][0] * unit + x, points[i][1] * unit + y]);
            return placed;
        }

        function makeStrip(x, y, halfX, halfY) {
            return [[x - halfX, y - halfY], [x + halfX, y - halfY], [x + halfX, y + halfY], [x - halfX, y + halfY]];
        }

        /* 円を半径の半分ずつ下にずらして重ねる。手前の円に隠れる部分は、はじめから描かない / circles overlap by rows half a radius apart; the parts hidden by the circles in front are never drawn */
        function createSeigaiha() {
            var radius = pitch * SEIGAIHA_RING_COUNT;
            var shapes = [];
            for (var i = 0; i < SEIGAIHA_RING_COUNT; i++) {
                var outerRadius = radius - i * pitch;
                shapes.push(makeArcBand(0, 0, outerRadius, outerRadius - size, radius), makeArcBand(radius, -radius / 2, outerRadius, outerRadius - size, radius));
            }
            return makeMotif(radius * 2, radius, radius, radius / 2, { shapes: shapes });
        }

        /* 手前の円に隠れずに残る、輪の上側の部分 / the upper part of a ring left by the circles in front */
        function makeArcBand(centerX, centerY, outerRadius, innerRadius, radius) {
            var outerStart = findArcStart(outerRadius, radius);
            var points = makeArc(centerX, centerY, outerRadius, outerStart, Math.PI - outerStart);
            if (innerRadius > EDGE_TOLERANCE) {
                var innerStart = findArcStart(innerRadius, radius);
                points = points.concat(makeArc(centerX, centerY, innerRadius, Math.PI - innerStart, innerStart));
            } else points.push([centerX, centerY]);
            points.isCurved = true;
            return points;
        }

        /* 円弧が、手前の円の線の中央に届く角度。線の下まで伸ばして、境目に筋が見えないようにする / the angle where an arc reaches the middle of the front circle's line; it runs under that line, so no seam shows */
        function findArcStart(arcRadius, radius) {
            var coverRadius = radius - size / 2;
            var start = -Math.PI / 2;
            var sideRatio = (arcRadius * arcRadius + radius * radius * 1.25 - coverRadius * coverRadius) / (arcRadius * radius * Math.sqrt(5));
            if (sideRatio < 1) start = Math.max(start, Math.acos(Math.max(sideRatio, -1)) - Math.atan(0.5));
            var belowRatio = (arcRadius * arcRadius + radius * radius - coverRadius * coverRadius) / (arcRadius * radius * 2);
            if (belowRatio < 1) start = Math.max(start, -Math.asin(belowRatio));
            return start;
        }

        function makeArc(centerX, centerY, arcRadius, start, end) {
            var segmentCount = Math.max(1, Math.ceil(Math.abs(end - start) / (Math.PI / 2) - EDGE_TOLERANCE));
            var step = (end - start) / segmentCount;
            var handle = Math.tan(step / 4) * 4 / 3 * arcRadius;
            var points = [];
            for (var i = 0; i <= segmentCount; i++) {
                var radians = start + step * i;
                var cosValue = Math.cos(radians);
                var sinValue = Math.sin(radians);
                var point = [centerX + cosValue * arcRadius, centerY + sinValue * arcRadius];
                if (i > 0) point.left = [point[0] + sinValue * handle, point[1] - cosValue * handle];
                if (i < segmentCount) point.right = [point[0] - sinValue * handle, point[1] + cosValue * handle];
                points.push(point);
            }
            return points;
        }

        /* 縦横の帯を、1本ごとに1マスずつずらして組む / strips in both directions, each one shifted by a cell */
        function createAjiro() {
            var period = AJIRO_LENGTH_RATIO * 2;
            var halfLength = (AJIRO_LENGTH_RATIO * pitch - (pitch - size)) / 2;
            var shapes = [];
            for (var i = 0; i < period; i++) {
                shapes.push(makeStrip((i + AJIRO_LENGTH_RATIO / 2) * pitch, (i + 0.5) * pitch, halfLength, size / 2));
                shapes.push(makeStrip((i + 0.5) * pitch, (i + 1 - AJIRO_LENGTH_RATIO * 1.5) * pitch, size / 2, halfLength));
            }
            return makeMotif(period * pitch, period * pitch, pitch, pitch, { shapes: shapes });
        }

        /* 45°の斜線を列に分け、1列ごとに向きを変えて、縦に半分ずらす / 45-degree lines in columns that alternate in direction and are offset by half */
        function createHerringbone() {
            var rise = pitch * Math.SQRT2;
            var halfHeight = size * Math.SQRT1_2;
            var columnWidth = rise * HERRINGBONE_COLUMN_RATIO;
            return makeMotif(columnWidth * 2, rise, columnWidth, rise, {
                shapes: [
                    [[0, -halfHeight], [columnWidth, columnWidth - halfHeight], [columnWidth, columnWidth + halfHeight], [0, halfHeight]],
                    [[columnWidth, columnWidth + rise / 2 - halfHeight], [columnWidth * 2, rise / 2 - halfHeight], [columnWidth * 2, rise / 2 + halfHeight], [columnWidth, columnWidth + rise / 2 + halfHeight]]
                ]
            });
        }

        /* 菱：横が縦の2倍のひし形になる、2方向の線 / two sets of lines that form rhombi twice as wide as high */
        function createHishi() {
            var width = pitch * Math.sqrt(5);
            var height = width / 2;
            return makeMotif(width, height, width, height, {
                lines: [
                    { x: 0, y: 0, dx: width, dy: height, nextX: 0, nextY: height },
                    { x: 0, y: 0, dx: width, dy: -height, nextX: 0, nextY: height }
                ]
            });
        }

        /* 麻の葉：正三角形の格子と、三角形の中心から3つの角への線 / a grid of triangles, with lines from the center of each to its corners */
        function createAsanoha() {
            var side = pitch * 2 * Math.sqrt(3);
            var rowHeight = pitch * 3;
            var strokes = [];
            function addTriangle(left, right, tip) {
                var center = [(left[0] + right[0] + tip[0]) / 3, (left[1] + right[1] + tip[1]) / 3];
                strokes.push([left, center, right], [center, tip]);
            }
            addTriangle([0, 0], [side, 0], [side / 2, rowHeight]);
            addTriangle([side / 2, rowHeight], [side * 1.5, rowHeight], [side, 0]);
            addTriangle([side / 2, rowHeight], [side * 1.5, rowHeight], [side, rowHeight * 2]);
            addTriangle([0, rowHeight * 2], [side, rowHeight * 2], [side / 2, rowHeight]);
            return makeMotif(side, rowHeight * 2, side, rowHeight, {
                strokes: strokes,
                lines: [
                    { x: 0, y: 0, dx: 1, dy: 0, nextX: 0, nextY: rowHeight },
                    { x: 0, y: 0, dx: side / 2, dy: rowHeight, nextX: side, nextY: 0 },
                    { x: 0, y: 0, dx: side / 2, dy: -rowHeight, nextX: side, nextY: 0 }
                ]
            });
        }

        /* 波：渦を巻いた線が、隣の渦の外側を回ってつながる。渦は斜め上・斜め下へ交互に続き、1段ごとに左右の向きを変える
           Waves: each spiral runs on around the next one. They go up and down in turn, and every other row is mirrored */
        function createNami() {
            var radius = pitch * NAMI_RADIUS_RATIO;
            var stepAcross = radius * Math.sqrt(3);
            var width = stepAcross * 2;
            var height = radius * 4;
            var curves = [];
            for (var row = 0; row < 2; row++) {
                for (var i = 0; i < 2; i++) curves.push(makeSpiral(i * stepAcross, row * radius * 2 + (i === 0 ? 0 : radius), i === 0, row === 1));
            }
            return makeMotif(width, height, width, height, { curves: curves });

            function makeSpiral(centerX, centerY, goesUp, isMirrored) {
                var outAngle = (goesUp ? 30 : -30) * Math.PI / 180; /* 次の渦に接する向き / toward the next spiral */
                var tailLength = Math.PI + outAngle * 2; /* 次の渦の外側を回る角度 / how far it runs around the next spiral */
                var nextX = centerX + Math.cos(outAngle) * radius * 2;
                var nextY = centerY + Math.sin(outAngle) * radius * 2;
                return {
                    start: -NAMI_INNER_TURNS * Math.PI * 2, end: tailLength, steps: 24, isRound: true,
                    at: function (t) {
                        var x, y;
                        if (t > 0) {
                            x = nextX + Math.cos(outAngle + Math.PI - t) * radius;
                            y = nextY + Math.sin(outAngle + Math.PI - t) * radius;
                        } else {
                            var spiralRadius = radius + pitch * NAMI_TURN_RATIO * t / (Math.PI * 2);
                            x = centerX + Math.cos(outAngle + t) * spiralRadius;
                            y = centerY + Math.sin(outAngle + t) * spiralRadius;
                        }
                        return [isMirrored ? width - x : x, y];
                    }
                };
            }
        }

        /* 雷紋：四角い渦。隣どうしで左右と上下の向きを変える / square spirals, mirrored from one to the next */
        function createRaimon() {
            var side = pitch * 7;
            var spiral = [[0.5, 0.5], [6.5, 0.5], [6.5, 6.5], [0.5, 6.5], [0.5, 1.5], [5.5, 1.5], [5.5, 5.5], [1.5, 5.5], [1.5, 2.5], [4.5, 2.5], [4.5, 4.5], [2.5, 4.5], [2.5, 3.5], [3.5, 3.5]];
            var strokes = [];
            for (var row = 0; row < 2; row++) {
                for (var column = 0; column < 2; column++) {
                    var points = [];
                    for (var i = 0; i < spiral.length; i++) points.push([(column === 0 ? spiral[i][0] : 14 - spiral[i][0]) * pitch, (row === 0 ? spiral[i][1] : 14 - spiral[i][1]) * pitch]);
                    strokes.push(points);
                }
            }
            return makeMotif(side * 2, side * 2, side, side, { strokes: strokes });
        }

        /* 三崩し：3本ずつの帯を、縦と横に交互に並べる / three strips at a time, horizontal and vertical in turn */
        function createSankuzushi() {
            var side = pitch * 3;
            var halfLength = (side - (pitch - size)) / 2;
            var shapes = [];
            for (var i = 0; i < 3; i++) {
                var across = (i + 0.5) * pitch;
                shapes.push(makeStrip(side / 2, across, halfLength, size / 2), makeStrip(side * 1.5, side + across, halfLength, size / 2));
                shapes.push(makeStrip(side + across, side / 2, size / 2, halfLength), makeStrip(across, side * 1.5, size / 2, halfLength));
            }
            return makeMotif(side * 2, side * 2, side, side, { shapes: shapes });
        }

        /* 籠目：3方向の帯が、交わるところごとに上下を入れ替える。下になる帯を、上の帯の手前で切る / strips in three directions that go over and under in turn; the one under is cut short of the one over it */
        function createKagome() {
            return makeKagome(pitch * 2, 0);
        }

        /* 籠目（二重線）：籠目の帯を、両側の線だけで描く / the strips of the kagome as two lines each */
        function createKagomeDouble() {
            return makeKagome(pitch * KAGOME_DOUBLE_ROW_RATIO, pitch);
        }

        /* lineOffset は、帯を2本の線で描くときの、線の中心どうしの距離。0 なら帯を塗る / lineOffset is the distance between the two lines of a strip, or 0 for solid strips */
        function makeKagome(rowHeight, lineOffset) {
            var side = rowHeight / Math.sqrt(3);
            var right = [1, 0];
            var rising = [side, rowHeight];
            var falling = [side, -rowHeight];
            var strands = [];
            for (var row = 0; row < 2; row++) {
                var x = row * side;
                var y = row * rowHeight;
                strands.push({ from: [x - side, y], to: [x + side, y], cut: falling, lineOffset: lineOffset });
                strands.push({ from: [x, y], to: [x + side, y + rowHeight], cut: right, lineOffset: lineOffset });
                strands.push({ from: [x + side / 2, y + rowHeight / 2], to: [x + side * 1.5, y - rowHeight / 2], cut: rising, lineOffset: lineOffset });
            }
            return makeMotif(side * 2, rowHeight * 2, side * 2, rowHeight, { strands: strands });
        }

        /* 檜垣：長さが幅の2倍の板を、斜めに組む / slanted boards, twice as long as wide */
        function createHigaki() {
            var gap = pitch - size;
            var boards = [makeStrip(pitch, pitch / 2, pitch - gap / 2, size / 2), makeStrip(pitch / 2, -pitch * 2, size / 2, pitch - gap / 2)];
            var shapes = [];
            for (var i = 0; i < boards.length; i++) {
                shapes.push(mapPoints(boards[i], function (point) { return [(point[0] - point[1]) * Math.SQRT1_2, (point[0] + point[1]) * Math.SQRT1_2]; }));
            }
            return makeMotif(pitch * 2 * Math.SQRT2, pitch * Math.SQRT2, pitch * Math.SQRT2, pitch * Math.SQRT2, { shapes: shapes });
        }

        /* 紗綾形：卍を斜めにくずし、長い線でつなぐ。[右上へ, 右下へ] の歩数で書く / slanted, linked manji; written in steps [up right, down right] */
        function createSayagata() {
            var stepX = pitch * Math.sqrt(1 + SAYAGATA_SLOPE * SAYAGATA_SLOPE) / (SAYAGATA_SLOPE * 2);
            var stepY = stepX * SAYAGATA_SLOPE;
            var paths = [
                [[0, 0], [1, 0], [1, 1], [2, 1], [2, -6], [1, -6], [1, -5], [0, -5]],
                [[0, 0], [0, 1], [-1, 1], [-1, 2], [6, 2], [6, 1], [5, 1], [5, 0]]
            ];
            var strokes = [];
            for (var i = 0; i < paths.length; i++) {
                for (var sign = -1; sign <= 1; sign += 2) {
                    var points = [];
                    for (var j = 0; j < paths[i].length; j++) points.push([(paths[i][j][0] + paths[i][j][1]) * stepX * sign, (paths[i][j][0] - paths[i][j][1]) * stepY * sign]);
                    strokes.push(points);
                }
            }
            return makeMotif(stepX * 10, stepY * 10, stepX * 5, stepY * 5, { strokes: strokes });
        }

        function createHoundstooth() {
            var tooth = [[0, 2], [1, 2], [2, 3], [2, 2], [3, 2], [2, 1], [2, 0], [0, -2], [0, -1], [1, 0], [0, 0], [0, 1], [-1, 0], [-2, 0]];
            return makeMotif(size * 2, size * 2, size, size, { shapes: [place(tooth, size / 2, 0, 0)] });
        }

        /* 矢絣：矢羽根を、1列ごとに半分ずらす。濃い羽根には軸を白く抜き、間の羽根には軸だけを描く / arrow feathers offset by half in every other column; the shaft is left blank in the dark ones and drawn in the others */
        function createYagasuri() {
            var featherHeight = size * 2;
            var drop = size / 2;
            var halfShaft = size * 0.035;
            var innerDrop = drop * (1 - halfShaft * 2 / size);
            var shapes = [];
            for (var column = 0; column < 2; column++) {
                var x = (column + 0.5) * size;
                var y = column * featherHeight;
                for (var side = -1; side <= 1; side += 2) {
                    shapes.push([[x + side * size / 2, y], [x + side * halfShaft, y - innerDrop], [x + side * halfShaft, y + featherHeight - innerDrop], [x + side * size / 2, y + featherHeight]]);
                }
                shapes.push(makeStrip(x, y - innerDrop - featherHeight / 2, halfShaft, featherHeight / 2));
            }
            return makeMotif(size * 2, featherHeight * 2, size, featherHeight, { shapes: shapes });
        }

        /* 立涌：ふくらみとくびれをくり返す、向かい合った縦の線 / facing vertical lines that swell and narrow */
        function createTatewaku() {
            var columnWidth = pitch * 2.4;
            var height = columnWidth * 3.6;
            return makeMotif(columnWidth * 2, height, columnWidth, height / 2, { curves: [makeWavyLine(columnWidth / 2, 1), makeWavyLine(columnWidth * 1.5, -1)] });

            function makeWavyLine(x, side) {
                /* 上下を少し重ねて、境目に筋が見えないようにする / overlaps a little at both ends, so that no seam shows */
                return { start: -0.02, end: 1.02, steps: 12, at: function (t) { return [x + side * Math.cos(t * Math.PI * 2) * columnWidth * 0.3, t * height]; } };
            }
        }

        /* 亀甲：正六角形の網目 / a mesh of regular hexagons */
        function createKikko() {
            var side = pitch / Math.sqrt(3);
            var strokes = [];
            for (var row = 0; row < 2; row++) {
                var x = row * pitch / 2;
                var y = row * side * 1.5;
                strokes.push([[x, y], [x, y + side]], [[x, y], [x - pitch / 2, y - side / 2]], [[x, y], [x + pitch / 2, y - side / 2]]);
            }
            return makeMotif(pitch, side * 3, pitch / 2, side * 1.5, { strokes: strokes });
        }

        /* 毘沙門亀甲：六角形を3つずつつなげた形。中に、短い三つまたの線を入れる / hexagons joined three at a time, with a short three-armed line inside */
        function createBishamon() {
            var side = pitch * 2 / Math.sqrt(3);
            var halfWidth = Math.sqrt(3) / 2;
            var paths = [
                [[-halfWidth, 1.5], [0, 1], [halfWidth, 1.5]], [[-halfWidth, -1.5], [-halfWidth, -0.5], [-halfWidth * 2, 0]], [[halfWidth, -1.5], [halfWidth, -0.5], [halfWidth * 2, 0]],
                [[0, 0], [0, BISHAMON_ARM_RATIO]], [[0, 0], [-halfWidth * BISHAMON_ARM_RATIO, -BISHAMON_ARM_RATIO / 2]], [[0, 0], [halfWidth * BISHAMON_ARM_RATIO, -BISHAMON_ARM_RATIO / 2]]
            ];
            var strokes = [];
            for (var i = 0; i < paths.length; i++) strokes.push(place(paths[i], side, 0, 0), place(paths[i], side, side * halfWidth * 3, side * 1.5));
            return makeMotif(side * halfWidth * 6, side * 3, side * halfWidth * 3, side * 1.5, { strokes: strokes });
        }

        /* 十字つなぎ：十字の形をすき間なく並べた輪郭 / the outlines of crosses that fit together */
        function createJuji() {
            var strokes = [];
            for (var i = 0; i < 5; i++) {
                strokes.push(place([[1.5, -0.5], [1.5, 0.5], [0.5, 0.5], [0.5, 1.5]], pitch, (i * 2 % 5) * pitch, i * pitch));
                strokes.push(place([[0.5, 1.5], [-0.5, 1.5], [-0.5, 0.5], [-1.5, 0.5]], pitch, (i * 2 % 5) * pitch, i * pitch));
            }
            return makeMotif(pitch * 5, pitch * 5, pitch, pitch, { strokes: strokes });
        }

        /* 七宝：円を、半径の長さずつずらして重ねる。円の始まりは、ほかの円と交わるところに置く / circles overlapping by quarters; each one starts where it meets others */
        function createShippo() {
            var radius = pitch * 2;
            return makeMotif(radius * 2, radius * 2, radius, radius, { curves: [makeCircle(0, 0), makeCircle(radius, radius)] });

            function makeCircle(x, y) {
                return { start: 0, end: Math.PI * 2, steps: 8, at: function (t) { return [x + Math.cos(t) * radius, y + Math.sin(t) * radius]; } };
            }
        }

        /* 分銅つなぎ：四分円を1つおきに反対へふくらませた線を、斜めに交わらせる / crossing lines of quarter circles that bulge to either side in turn */
        function createFundo() {
            var side = pitch * 1.7;
            var radius = side * Math.SQRT1_2;
            return makeMotif(side * Math.SQRT2, side * Math.SQRT2, side * Math.SQRT1_2, side * Math.SQRT1_2, { curves: [makeLine(false), makeLine(true)] });

            function makeLine(isUpward) {
                return {
                    start: 0, end: 2, steps: 4,
                    at: function (t) {
                        var isSecond = t > 1;
                        var radians = ((isSecond ? t - 1 : t) - 0.5) * Math.PI / 2;
                        var along = (isSecond ? 1.5 : 0.5) * side + Math.sin(radians) * radius;
                        var across = (Math.cos(radians) * radius - side / 2) * (isSecond ? -1 : 1);
                        var x = isUpward ? -across : along;
                        var y = isUpward ? along : across;
                        return [(x - y) * Math.SQRT1_2, (x + y) * Math.SQRT1_2];
                    }
                };
            }
        }

        /* 四分円2つで囲んだ花びら。(x, y) から (x + radius, y + radius) の正方形の対角線に置く / a petal between two quarter circles, on the diagonal of a square */
        function makePetal(x, y, radius, isRising, tone) {
            var handle = radius * CIRCLE_HANDLE_RATIO;
            function at(px, py) { return [x + (isRising ? radius - px : px), y + py]; }
            var start = at(radius, 0);
            var end = at(0, radius);
            start.right = at(radius, handle);
            end.left = at(handle, radius);
            end.right = at(0, radius - handle);
            start.left = at(radius - handle, 0);
            var petal = [start, end];
            petal.isCurved = true;
            petal.tone = tone;
            return petal;
        }

        /* 七宝（塗り）：円の重なりだけを塗る。向きで濃淡を分ける / only the overlaps of the circles are filled, in two tones by direction */
        function createShippoFill() {
            return makeMotif(size * 2, size * 2, size, size, {
                shapes: [makePetal(0, 0, size, false, LIGHT_TONE_RATIO), makePetal(size, size, size, false, LIGHT_TONE_RATIO), makePetal(size, 0, size, true, 1), makePetal(0, size, size, true, 1)]
            });
        }

        /* 分銅（塗り）：分銅の形を、市松に塗る / the weights filled like a checkerboard */
        function createFundoFill() {
            return makeMotif(size * 2, size * 2, size, size, { shapes: [makeWeight(0, 0), makeWeight(size, size)] });

            function makeWeight(x, y) {
                var handle = size * CIRCLE_HANDLE_RATIO / 2;
                var corners = [[x, y], [x + size, y], [x + size, y + size], [x, y + size]];
                var directions = [[1, 0], [0, 1], [-1, 0], [0, -1]];
                for (var i = 0; i < 4; i++) {
                    var next = (i + 1) % 4;
                    var dx = directions[i][0];
                    var dy = directions[i][1];
                    var bulge = i % 2 === 0 ? 1 : -1; /* 上下はふくらみ、左右はへこむ / top and bottom bulge, the sides go in */
                    corners[i].right = [corners[i][0] + (dx + dy * bulge) * handle, corners[i][1] + (dy - dx * bulge) * handle];
                    corners[next].left = [corners[next][0] + (dy * bulge - dx) * handle, corners[next][1] + (-dx * bulge - dy) * handle];
                }
                corners.isCurved = true;
                return corners;
            }
        }

        /* 鱗：正三角形を、1段ごとに半分ずらす / equilateral triangles, every other row shifted by half */
        function createUroko() {
            var rowHeight = size * Math.sqrt(3) / 2;
            return makeMotif(size, rowHeight * 2, size / 2, rowHeight, {
                shapes: [[[0, 0], [size, 0], [size / 2, rowHeight]], [[size / 2, rowHeight], [size * 1.5, rowHeight], [size, rowHeight * 2]]]
            });
        }

        /* うろこ：上は半円、下は隣のうろこの円に沿ってくぼむ。1段ごとに半分ずらす / fish scales: a semicircle on top, hollowed along the neighbouring circles at the bottom; every other row is shifted by half */
        function createScale() {
            return makeMotif(pitch, pitch, pitch / 2, pitch / 2, { shapes: [makeScale(0, 0), makeScale(pitch / 2, pitch / 2)] });

            function makeScale(x, y) {
                var radius = size / 2;
                var k = CIRCLE_HANDLE_RATIO;
                function pointAt(along, up) { return [x + along * radius, y + up * radius]; }
                var points = [pointAt(1, 0), pointAt(0, 1), pointAt(-1, 0), pointAt(0, -1)];
                points[0].left = pointAt(1 - k, 0);
                points[0].right = pointAt(1, k);
                points[1].left = pointAt(k, 1);
                points[1].right = pointAt(-k, 1);
                points[2].left = pointAt(-1, k);
                points[2].right = pointAt(k - 1, 0);
                points[3].left = points[3].right = pointAt(0, k - 1);
                points.isCurved = true;
                return points;
            }
        }

        /* 風車：正方形を対角線で塗り分け、4つで1つの羽根にする / squares halved diagonally, four of them making a pinwheel */
        function createKazaguruma() {
            return makeMotif(size * 2, size * 2, size, size, {
                shapes: [[[0, 0], [size, size], [0, size]], [[size * 2, 0], [size, size], [size, 0]], [[size * 2, size * 2], [size, size], [size * 2, size]], [[0, size * 2], [size, size], [size, size * 2]]]
            });
        }

        /* 積木：正六角形の中に、三つまたの線を入れて立方体に見せる / hexagons with a three-armed line inside, like stacked cubes */
        function createTsumiki() {
            return makeCubes(pitch, 1);
        }

        /* 積木（縞）：立方体の3つの面に、向きの異なる縞を入れる / cubes with stripes in a different direction on each face */
        function createTsumikiStripe() {
            return makeCubes(pitch * TSUMIKI_STRIPE_COUNT, TSUMIKI_STRIPE_COUNT);
        }

        function makeCubes(halfWidth, stripeCount) {
            var side = halfWidth * 2 / Math.sqrt(3);
            var arms = [[0, side], [halfWidth, -side / 2], [-halfWidth, -side / 2]];
            var strokes = [];
            for (var row = 0; row < 2; row++) {
                var x = row * halfWidth;
                var y = row * side * 1.5;
                strokes.push([[x, y], [x, y + side]], [[x - halfWidth, y - side / 2], [x, y], [x + halfWidth, y - side / 2]]);
                strokes.push([[x, y + side], [x + halfWidth, y + side / 2], [x + halfWidth * 2, y + side]], [[x + halfWidth, y + side / 2], [x + halfWidth, y - side / 2]]);
                for (var face = 0; face < arms.length; face++) {
                    var along = arms[face];
                    var across = arms[(face + 1) % arms.length];
                    for (var i = 1; i < stripeCount; i++) {
                        var startX = x + across[0] * i / stripeCount;
                        var startY = y + across[1] * i / stripeCount;
                        strokes.push([[startX, startY], [startX + along[0], startY + along[1]]]);
                    }
                }
            }
            return makeMotif(halfWidth * 2, side * 3, halfWidth, side * 1.5, { strokes: strokes });
        }

        /* 松皮菱：途中で一度もどる山形の線を、左右対称に向かい合わせる / zigzags that step back halfway, mirrored against each other */
        function createMatsukawa() {
            var path = [[1, 1], [2, 2], [1, 3], [3, 5], [1, 7], [2, 8], [0, 10], [1, 11]];
            var strokes = [[], []];
            for (var i = 0; i < path.length; i++) {
                var y = path[i][1] * pitch * MATSUKAWA_SLOPE;
                strokes[0].push([path[i][0] * pitch, y]);
                strokes[1].push([(6 - path[i][0]) * pitch, y]);
            }
            return makeMotif(pitch * 6, pitch * 10 * MATSUKAWA_SLOPE, pitch * 3, pitch * 5 * MATSUKAWA_SLOPE, { strokes: strokes });
        }

        /* ひし形の輪。継ぎ目が角に来ないように、辺の途中から始める / a rhombus outline that starts in the middle of a side, to keep the corners clean */
        function makeRhombusRing(x, y, halfWidth, halfHeight) {
            var middle = [x + halfWidth / 2, y + halfHeight / 2];
            return [middle, [x, y + halfHeight], [x - halfWidth, y], [x, y - halfHeight], [x + halfWidth, y], [middle[0], middle[1]]];
        }

        function makeRhombus(x, y, halfWidth, halfHeight) {
            return [[x, y + halfHeight], [x - halfWidth, y], [x, y - halfHeight], [x + halfWidth, y]];
        }

        /* 菱の線の間隔を5倍に広げ、中に図形を入れる / the hishi grid five times as wide, with figures inside */
        function createFilledHishi(addFigures) {
            var width = pitch * 5 * Math.sqrt(5);
            var height = width / 2;
            var parts = {
                shapes: [], strokes: [],
                lines: [{ x: 0, y: 0, dx: width, dy: height, nextX: 0, nextY: height }, { x: 0, y: 0, dx: width, dy: -height, nextX: 0, nextY: height }]
            };
            addFigures(parts, width / 2, 0, width, height);
            addFigures(parts, 0, height / 2, width, height);
            return makeMotif(width, height, width / 2, height / 2, parts);
        }

        /* 入子菱：ひし形の中に、ひと回りずつ小さいひし形を入れる / smaller and smaller rhombi inside each rhombus */
        function createIrekobishi() {
            return createFilledHishi(function (parts, x, y, width, height) {
                parts.strokes.push(makeRhombusRing(x, y, width * 0.3, height * 0.3), makeRhombusRing(x, y, width * 0.1, height * 0.1));
            });
        }

        /* 割菱：ひし形の中に、4つに割ったひし形を入れる / a rhombus split into four inside each rhombus */
        function createWaribishi() {
            var ratio = (1.5 - (pitch - size) / pitch) / 10;
            return createFilledHishi(function (parts, x, y, width, height) {
                for (var sign = -1; sign <= 1; sign += 2) {
                    parts.shapes.push(makeRhombus(x + width * 0.15 * sign, y, width * ratio, height * ratio), makeRhombus(x, y + height * 0.15 * sign, width * ratio, height * ratio));
                }
            });
        }

        function makeDisc(x, y, radius) {
            var disc = makeArc(x, y, radius, 0, Math.PI * 2);
            disc[0].left = disc.pop().left;
            disc.isCurved = true;
            return disc;
        }

        /* 中を抜いた図形。外側の輪郭に、逆回りの内側の輪郭をつなげる / a shape with a hole: the outer outline joined to the inner one in reverse */
        function makeHollow(outer, inner) {
            return outer.concat([outer[0], inner[0]], inner.slice(1).reverse(), [inner[0]]);
        }

        /* 左右が縦の辺の正六角形。inradius は中心から辺までの距離 / a regular hexagon with vertical sides; inradius is the distance from its center to a side */
        function makeHexagon(x, y, inradius) {
            return place([[0, 2], [-Math.sqrt(3), 1], [-Math.sqrt(3), -1], [0, -2], [Math.sqrt(3), -1], [Math.sqrt(3), 1]], inradius / Math.sqrt(3), x, y);
        }

        /* 図形を、1段ごとに半分ずらして並べる / rows of a figure, every other one shifted by half */
        function makeStaggered(columnPitch, rowPitch, makeFigure) {
            return makeMotif(columnPitch, rowPitch * 2, columnPitch / 2, rowPitch, { shapes: makeFigure(0, 0).concat(makeFigure(columnPitch / 2, rowPitch)) });
        }

        /* 鮫小紋：点を、青海波のように重ねた扇形に沿って並べる / dots along the arcs of overlapping fans, arranged like the seigaiha */
        function createSamekomon() {
            var radius = pitch * SAMEKOMON_RING_COUNT;
            var fronts = [[-radius, -radius / 2], [radius, -radius / 2], [0, -radius]];
            var shapes = [];
            for (var ring = 0; ring < SAMEKOMON_RING_COUNT; ring++) {
                var ringRadius = (ring + 0.5) * pitch;
                var step = Math.PI / Math.max(1, Math.round(Math.PI * ringRadius / pitch));
                for (var radians = ring % 2 === 0 ? 0 : step / 2; radians < Math.PI * 2 - EDGE_TOLERANCE; radians += step) {
                    var x = Math.sin(radians) * ringRadius;
                    var y = Math.cos(radians) * ringRadius;
                    if (isHidden(x, y)) continue;
                    shapes.push(makeDisc(x, y, size / 2), makeDisc(x + radius, y + radius / 2, size / 2));
                }
            }
            return makeMotif(radius * 2, radius, radius, radius / 2, { shapes: shapes });

            /* 手前の扇形に隠れる点は、はじめから描かない / dots behind the fans in front are never drawn */
            function isHidden(x, y) {
                for (var i = 0; i < fronts.length; i++) if (getDistance([x, y], fronts[i]) < radius + pitch * 0.2) return true;
                return false;
            }
        }

        /* 網目：山と谷が接する波線を、1段ごとに半分ずらす / wavy lines whose crests touch the troughs of the next */
        function createAmime() {
            var cellWidth = pitch * 3;
            return makeMotif(cellWidth, cellWidth * 2, cellWidth / 2, cellWidth, { curves: [makeWave(0, 1), makeWave(cellWidth, -1)] });

            function makeWave(y, side) {
                return { start: -0.02, end: 1.02, steps: 12, at: function (t) { return [t * cellWidth, y + side * Math.cos(t * Math.PI * 2) * cellWidth / 2]; } };
            }
        }

        /* 亀甲（塗り）：六角形を塗り、内側に細い線を抜く / filled hexagons with a thin blank line inside */
        function createKikkoFill() {
            return makeStaggered(size, size * Math.sqrt(3) / 2, function (x, y) {
                return [makeHollow(makeHexagon(x, y, size * 0.46), makeHexagon(x, y, size * 0.4)), makeHexagon(x, y, size * 0.375)];
            });
        }

        /* 子持ち亀甲：亀甲の中に、ひと回り小さい六角形を入れる / a smaller hexagon inside each cell of the kikko */
        function createKomochiKikko() {
            return makeNestedHexagons(pitch * 5, null);
        }

        /* 亀甲（花入り）：子持ち亀甲の中に、6枚の花びらの花を入れる / the nested hexagons with a six-petal flower in each */
        function createHanaKikko() {
            var half = [[0, 0.14, null, [0.05, 0.03]], [0.18, 0.37, [-0.01, -0.09], [0.01, 0.08]], [0, 0.5, [0.09, 0], null]];
            var diameter = pitch * 4 + size;
            return makeNestedHexagons(pitch * 8, function (x, y) { return [makeDisc(x, y, diameter * 0.09)].concat(makeFlower(half, 6, x, y, diameter)); });
        }

        function makeNestedHexagons(width, makeFigure) {
            var side = width / Math.sqrt(3);
            var strokes = [];
            var shapes = [];
            for (var row = 0; row < 2; row++) {
                var x = row * width / 2;
                var y = row * side * 1.5;
                strokes.push([[x, y], [x, y + side]], [[x - width / 2, y - side / 2], [x, y], [x + width / 2, y - side / 2]]);
                /* 継ぎ目が角に来ないように、辺の途中から始める / starts in the middle of a side, to keep the corners clean */
                var ring = makeHexagon(x + width / 2, y + side / 2, width / 2 - pitch);
                var middle = [ring[5][0], y + side / 2];
                strokes.push([middle].concat(ring.slice(5), ring.slice(0, 5), [[middle[0], middle[1]]]));
                if (makeFigure) shapes = shapes.concat(makeFigure(x + width / 2, y + side / 2));
            }
            return makeMotif(width, side * 3, width / 2, side * 1.5, { strokes: strokes, shapes: shapes });
        }

        /* 組亀甲：三つまたの形を、腕の先が隣の股に入るように組む。腕は中央で2本に分ける / three-armed shapes whose arms reach into the forks of their neighbours; each arm is split down the middle */
        function createKumiKikko() {
            var gap = pitch - size;
            var inner = gap / 2;
            var outer = inner + size;
            var distance = (outer + gap) * 2 * Math.sqrt(3); /* 隣の形までの距離 / to the next shape */
            var armLength = distance * 2 / 3;
            var upper = [[inner, inner / Math.sqrt(3)], [inner, armLength - inner / Math.sqrt(3)], [outer, armLength - outer / Math.sqrt(3)], [outer, outer / Math.sqrt(3)]];
            /* 上の腕の右半分を、右上30°の線で折り返して、右下の腕につなげる / mirrors half of the upper arm across the 30-degree line, onto the lower right arm */
            var band = upper.concat(mapPoints(upper.slice(1, 3).reverse(), function (point) {
                return [point[0] / 2 + point[1] * Math.sqrt(3) / 2, point[0] * Math.sqrt(3) / 2 - point[1] / 2];
            }));
            return makeStaggered(distance * Math.sqrt(3), distance / 2, function (x, y) {
                var bands = [];
                for (var i = 0; i < 3; i++) bands.push(turnPoints(band, i * Math.PI * 2 / 3, x, y));
                return bands;
            });
        }

        /* 原点のまわりに回してから移す / turns points around the origin, then moves them */
        function turnPoints(points, radians, x, y) {
            var cosValue = Math.cos(radians);
            var sinValue = Math.sin(radians);
            return mapPoints(points, function (point) { return [point[0] * cosValue - point[1] * sinValue + x, point[0] * sinValue + point[1] * cosValue + y]; });
        }

        /* 籠目（線）：3方向の線を、3本が1点に集まらないようにずらす / lines in three directions, never three at one point */
        function createKagomeLine() {
            var rowHeight = pitch * 2;
            var side = rowHeight / Math.sqrt(3);
            return makeMotif(side * 2, rowHeight * 2, side * 2, rowHeight, {
                lines: [
                    { x: 0, y: 0, dx: 1, dy: 0, nextX: 0, nextY: rowHeight },
                    { x: 0, y: 0, dx: side, dy: rowHeight, nextX: side * 2, nextY: 0 },
                    { x: side, y: 0, dx: side, dy: -rowHeight, nextX: side * 2, nextY: 0 }
                ]
            });
        }

        /* 工字つなぎ：斜めにした「工」の字を、すき間をそろえて組む。[右上へ, 右下へ] の歩数で書く / slanted I shapes that interlock with even gaps; written in steps [up right, down right] */
        function createKoji() {
            var stepX = pitch * Math.sqrt(1 + SAYAGATA_SLOPE * SAYAGATA_SLOPE) / (SAYAGATA_SLOPE * 2);
            var stepY = stepX * SAYAGATA_SLOPE;
            var half = size / pitch / 2;
            var quarter = [[half, 1.5 - half], [1 + half, 1.5 - half], [1 + half, 1.5 + half]];
            var corners = quarter.concat(mapPoints(quarter, function (point) { return [-point[0], point[1]]; }).reverse());
            corners = corners.concat(mapPoints(corners, function (point) { return [-point[0], -point[1]]; }));
            return makeMotif(stepX * 4, stepY * 4, stepX * 2, stepY * 2, {
                shapes: [mapPoints(corners, function (point) { return [(point[0] + point[1]) * stepX, (point[0] - point[1]) * stepY]; })]
            });
        }

        /* 檜垣（線）：檜垣の板を、輪郭の線で描く。線が重ならないように、板ごとに2辺だけを描く / the boards of the higaki as outlines; only two sides of each, so that no line is drawn twice */
        function createHigakiLine() {
            var board = pitch * 2;
            var paths = [[[0, 1], [0, 0], [2, 0]], [[0, -1], [0, -3], [1, -3]]];
            var strokes = [];
            for (var i = 0; i < paths.length; i++) {
                strokes.push(mapPoints(paths[i], function (point) { return [(point[0] - point[1]) * board * Math.SQRT1_2, (point[0] + point[1]) * board * Math.SQRT1_2]; }));
            }
            return makeMotif(board * 2 * Math.SQRT2, board * Math.SQRT2, board * Math.SQRT2, board * Math.SQRT2, { strokes: strokes });
        }

        /* 釘抜：中を四角く抜いたひし形を縦に連ね、列の間に2本の線を引く / columns of squares with square holes, set on their corners, with two lines between the columns */
        function createKuginuki() {
            var half = size / 2;
            var columnWidth = size * 1.4;
            return makeMotif(columnWidth, size, columnWidth / 2, half, {
                shapes: [
                    makeHollow(makeRhombus(0, half, half, half), makeRhombus(0, half, half * 0.35, half * 0.35)),
                    /* 上下を少し重ねて、境目に筋が見えないようにする / overlaps a little at both ends, so that no seam shows */
                    makeStrip(columnWidth / 2 - size * 0.06, half, size * 0.03, half * 1.02), makeStrip(columnWidth / 2 + size * 0.06, half, size * 0.03, half * 1.02)
                ]
            });
        }

        /* 梅鉢：小さい円のまわりに、円を5つ並べる / five discs around a smaller one */
        function createUmebachi() {
            return makeStaggered(size * 1.5, size * 0.9, function (x, y) {
                var discs = [makeDisc(x, y, size * 0.1)];
                for (var i = 0; i < 5; i++) discs.push(makeDisc(x + Math.sin(i * Math.PI * 0.4) * size * 0.32, y + Math.cos(i * Math.PI * 0.4) * size * 0.32, size * 0.175));
                return discs;
            });
        }

        /* 桜：先の割れた花びらを5枚並べる / five notched petals */
        function createSakura() {
            /* 花びらの右半分。[x, y, 前のハンドル, 次のハンドル]（ハンドルは頂点からの差）/ the right half of a petal; handles are relative to the points */
            var half = [[0, 0.05, null, [0.06, 0.05]], [0.19, 0.3, [0, -0.1], [0, 0.08]], [0.07, 0.5, [0.06, -0.03], null], [0, 0.42, null, null]];
            return makeStaggered(size * 1.5, size * 0.9, function (x, y) { return makeFlower(half, 5, x, y, size); });
        }

        /* 菊：細い花びらを、小さい円のまわりに並べる / slim petals around a small disc */
        function createKiku() {
            var half = [[0, 0.13, null, [0.02, 0.02]], [0.08, 0.42, [-0.01, -0.1], [0.005, 0.05]], [0, 0.5, [0.045, 0], null]];
            return makeStaggered(size * 1.4, size * 0.85, function (x, y) { return [makeDisc(x, y, size * 0.09)].concat(makeFlower(half, 12, x, y, size)); });
        }

        /* 巴：丸い頭から尾が伸びる形を3つ、円の中で回るように並べる / three commas, round heads with tails, turning inside a circle */
        function createTomoe() {
            /* 尾の外側と内側の縁。[頭からの角度（°）, 中心からの距離（半径に対する比率）]。内側の縁は、次の頭との間を空けて先で閉じる
               Outer and inner edges of the tail as [degrees from the head, distance from the center]; the inner edge keeps clear of the next head */
            var outerEdge = [[0, 0.88], [25, 0.925], [50, 0.965], [80, 0.995], [110, 1], [140, 1], [170, 1]];
            var innerEdge = [[170, 1], [145, 0.965], [120, 0.92], [100, 0.86], [80, 0.765], [60, 0.645], [42, 0.55]];
            var radius = size / 2;
            var neck = toPoint(innerEdge[innerEdge.length - 1]);
            var outer = makeSmoothLine(outerEdge);
            var inner = makeSmoothLine(innerEdge);
            var head = makeArc(radius * 0.51, 0, radius * 0.37, Math.atan2(neck[1], neck[0] - radius * 0.51), Math.PI * 2);
            outer[outer.length - 1].right = inner[0].right;
            outer[0].left = head.pop().left;
            outer[0].right = moveAlong(outer[0], Math.PI / 2, getDistance(outer[0], outer[1]) / 3); /* 頭の円からなめらかに続ける / continues the circle of the head */
            head[0].left = inner.pop().left;
            var comma = outer.concat(inner.slice(1), head);
            comma.isCurved = true;
            return makeStaggered(size * 2, size, function (x, y) {
                var commas = [];
                for (var i = 0; i < 3; i++) {
                    commas.push(turnPoints(comma, Math.PI / 2 + i * Math.PI * 2 / 3, x, y));
                    commas[i].isCurved = true;
                }
                return commas;
            });

            function toPoint(polar) { return [Math.cos(polar[0] * Math.PI / 180) * polar[1] * radius, Math.sin(polar[0] * Math.PI / 180) * polar[1] * radius]; }

            /* 点をなめらかにつなぐ。向きは前後の点から、ハンドルの長さは隣の点までの距離から決める
               Joins points smoothly; the direction comes from the points on both sides, the handle length from the distance to the next one */
            function makeSmoothLine(polars) {
                var points = mapPoints(polars, toPoint);
                var last = points.length - 1;
                var angles = [];
                var i;
                for (i = 1; i < last; i++) angles[i] = getDirection(points[i - 1], points[i + 1]);
                /* 両端は、円弧のように曲がり続けるとみなす / both ends keep bending like an arc */
                angles[0] = getDirection(points[0], points[1]) * 2 - angles[1];
                angles[last] = getDirection(points[last - 1], points[last]) * 2 - angles[last - 1];
                for (i = 0; i <= last; i++) {
                    if (i > 0) points[i].left = moveAlong(points[i], angles[i], -getDistance(points[i - 1], points[i]) / 3);
                    if (i < last) points[i].right = moveAlong(points[i], angles[i], getDistance(points[i], points[i + 1]) / 3);
                }
                return points;
            }

            function getDirection(from, to) { return Math.atan2(to[1] - from[1], to[0] - from[0]); }

            function moveAlong(point, radians, distance) { return [point[0] + Math.cos(radians) * distance, point[1] + Math.sin(radians) * distance]; }
        }

        /* 花びらの右半分を左右対称に広げて1枚にし、中心のまわりに並べる / mirrors half a petal into a whole one, and sets copies around the center */
        function makeFlower(half, petalCount, x, y, diameter) {
            var petals = [];
            for (var i = 0; i < petalCount; i++) {
                var cosValue = Math.cos(i * Math.PI * 2 / petalCount);
                var sinValue = Math.sin(i * Math.PI * 2 / petalCount);
                var petal = [];
                var j;
                for (j = 0; j < half.length; j++) petal.push(makePoint(half[j], 1, cosValue, sinValue));
                for (j = half.length - 2; j > 0; j--) petal.push(makePoint(half[j], -1, cosValue, sinValue));
                petal[0].left = turn(-(half[0][3] ? half[0][3][0] : 0), half[0][1] + (half[0][3] ? half[0][3][1] : 0), cosValue, sinValue);
                var tip = half[half.length - 1];
                if (tip[2]) petal[half.length - 1].right = turn(-tip[2][0], tip[1] + tip[2][1], cosValue, sinValue);
                petal.isCurved = true;
                petals.push(petal);
            }
            return petals;

            function turn(px, py, cosValue, sinValue) { return [x + (px * cosValue + py * sinValue) * diameter, y + (py * cosValue - px * sinValue) * diameter]; }

            function makePoint(source, side, cosValue, sinValue) {
                var point = turn(source[0] * side, source[1], cosValue, sinValue);
                var before = side > 0 ? source[2] : source[3];
                var after = side > 0 ? source[3] : source[2];
                if (before) point.left = turn((source[0] + before[0]) * side, source[1] + before[1], cosValue, sinValue);
                if (after) point.right = turn((source[0] + after[0]) * side, source[1] + after[1], cosValue, sinValue);
                return point;
            }
        }

        /* 鹿の子：中に点のある四角い輪を、斜めに並べる / square rings with a dot inside, set diagonally */
        function createKanoko() {
            var half = pitch * Math.SQRT2;
            var side = half * 3;
            var dot = size * Math.SQRT1_2;
            return makeMotif(side, side, side / 2, side / 2, {
                shapes: [makeRhombus(0, 0, dot, dot), makeRhombus(side / 2, side / 2, dot, dot)],
                strokes: [makeRhombusRing(0, 0, half, half), makeRhombusRing(side / 2, side / 2, half, half)]
            });
        }
    }

    /**
     * くり返しの1つ分を縦横に伸び縮みさせ、中心線に太さを付けて、塗る図形にそろえる
     * @param {Object} motif - createMotif() の結果（書き換える）
     * @param {number} size - 線の太さ
     * @param {number} gap - 線の間隔
     * @param {number} scaleX - 横の倍率
     * @param {number} scaleY - 縦の倍率
     * @returns {Object} motif。shapes にすべての図形、lines に倍率を掛けた端のない線が入る
     */
    function finishMotif(motif, size, gap, scaleX, scaleY) {
        function scalePoint(point) { return [point[0] * scaleX, point[1] * scaleY]; }
        var shapes = [];
        var i;
        for (i = 0; i < motif.shapes.length; i++) shapes.push(mapPoints(motif.shapes[i], scalePoint));
        for (i = 0; i < motif.strokes.length; i++) shapes.push(outlineStroke(mapPoints(motif.strokes[i], scalePoint), size));
        for (i = 0; i < motif.curves.length; i++) shapes.push(outlineCurve(motif.curves[i], scalePoint, size));
        for (i = 0; i < motif.strands.length; i++) {
            var strand = motif.strands[i];
            var reach = strand.lineOffset / 2;
            /* 2本の線で描く帯は、上を通る帯の線の中央まで伸ばす / strips drawn as two lines run to the middle of the line they meet */
            if (reach > 0) {
                for (var side = -1; side <= 1; side += 2) shapes.push(outlineStrand(scalePoint(strand.from), scalePoint(strand.to), scalePoint(strand.cut), reach * side - size / 2, reach * side + size / 2, reach));
            } else shapes.push(outlineStrand(scalePoint(strand.from), scalePoint(strand.to), scalePoint(strand.cut), -size / 2, size / 2, size / 2 + Math.min(size, gap) * KAGOME_CLEARANCE_RATIO));
        }
        for (i = 0; i < motif.lines.length; i++) {
            var line = motif.lines[i];
            motif.lines[i] = { x: line.x * scaleX, y: line.y * scaleY, dx: line.dx * scaleX, dy: line.dy * scaleY, nextX: line.nextX * scaleX, nextY: line.nextY * scaleY };
        }
        motif.shapes = shapes;
        motif.strokes = [];
        motif.curves = [];
        motif.strands = [];
        motif.width *= scaleX;
        motif.height *= scaleY;
        motif.stepX *= scaleX;
        motif.stepY *= scaleY;
        return motif;
    }

    /**
     * 折れ線に太さを付けた輪郭を求める（角はとがらせ、端は切りっぱなし）
     * @param {Array<Array<number>>} points - 頂点の [x, y]
     * @param {number} size - 太さ
     * @returns {Array<Array<number>>} 輪郭の頂点
     */
    function outlineStroke(points, size) {
        var leftSide = [];
        var rightSide = [];
        for (var i = 0; i < points.length; i++) {
            var before = i > 0 ? findNormal(points[i - 1], points[i]) : null;
            var after = i < points.length - 1 ? findNormal(points[i], points[i + 1]) : before;
            if (!before) before = after;
            /* 前後の線の縁が交わる点まで伸ばす / reaches to where the edges of both segments meet */
            var ratio = size / 2 / (1 + before[0] * after[0] + before[1] * after[1]);
            var shiftX = (before[0] + after[0]) * ratio;
            var shiftY = (before[1] + after[1]) * ratio;
            leftSide.push([points[i][0] + shiftX, points[i][1] + shiftY]);
            rightSide.unshift([points[i][0] - shiftX, points[i][1] - shiftY]);
        }
        return leftSide.concat(rightSide);
    }

    /**
     * 2点を結ぶ向きの左に垂直な、長さ1の向きを求める
     * @param {Array<number>} start - 始点
     * @param {Array<number>} end - 終点
     * @returns {Array<number>} 向きの [x, y]
     */
    function findNormal(start, end) {
        var length = getDistance(start, end);
        return [(start[1] - end[1]) / length, (end[0] - start[0]) / length];
    }

    /**
     * 曲線に太さを付けた輪郭を求める
     * @param {{at: Function, start: number, end: number, steps: number, isRound: boolean}} curve - createMotif() の curves の1つ
     * @param {Function} convert - 位置を移す関数（伸び縮み）
     * @param {number} size - 太さ
     * @returns {Array<Array<number>>} 輪郭の頂点（left・right がハンドル）
     */
    function outlineCurve(curve, convert, size) {
        var step = (curve.end - curve.start) / curve.steps;
        var delta = step / 1000;
        function offsetAt(t, side) {
            var point = convert(curve.at(t));
            var normal = findNormal(convert(curve.at(t - delta)), convert(curve.at(t + delta)));
            return [point[0] + normal[0] * side * size / 2, point[1] + normal[1] * side * size / 2];
        }

        var points = [];
        for (var side = 1; side >= -1; side -= 2) {
            for (var i = 0; i <= curve.steps; i++) {
                var t = side > 0 ? curve.start + step * i : curve.end - step * i;
                var point = offsetAt(t, side);
                var near = offsetAt(t - delta * 2, side);
                var far = offsetAt(t + delta * 2, side);
                /* 進む向きの傾きから、ハンドルの長さを決める / the handles follow the slope of the curve */
                var handleX = (far[0] - near[0]) / (delta * 4) * step / 3 * side;
                var handleY = (far[1] - near[1]) / (delta * 4) * step / 3 * side;
                if (i > 0) point.left = [point[0] - handleX, point[1] - handleY];
                if (i < curve.steps) point.right = [point[0] + handleX, point[1] + handleY];
                points.push(point);
            }
        }
        if (curve.isRound) {
            roundEnd(points[curve.steps], points[curve.steps + 1]);
            roundEnd(points[points.length - 1], points[0]);
        }
        points.isCurved = true;
        return points;

        /* 端を、ほぼ半円の曲線1つで結ぶ / joins both sides with a single, nearly semicircular curve */
        function roundEnd(first, second) {
            var outward = findNormal(first, second);
            var reach = size * 2 / 3;
            first.right = [first[0] + outward[0] * reach, first[1] + outward[1] * reach];
            second.left = [second[0] + outward[0] * reach, second[1] + outward[1] * reach];
        }
    }

    /**
     * 籠目の帯1本の輪郭を求める。両端は、上を通る帯に沿って斜めに切る
     * @param {Array<number>} from - 始点（上を通る帯の中心）
     * @param {Array<number>} to - 終点（同上）
     * @param {Array<number>} cut - 上を通る帯の向き
     * @param {number} rightEdge - 帯の中心線から、右の縁までの距離（左が正）
     * @param {number} leftEdge - 帯の中心線から、左の縁までの距離（左が正）
     * @param {number} clearance - 上を通る帯の中心線から、切り口までの距離
     * @returns {Array<Array<number>>} 四隅
     */
    function outlineStrand(from, to, cut, rightEdge, leftEdge, clearance) {
        var length = getDistance(from, to);
        var direction = [(to[0] - from[0]) / length, (to[1] - from[1]) / length];
        var normal = findNormal(from, to);
        var cutNormal = findNormal([0, 0], cut);
        var along = cutNormal[0] * direction[0] + cutNormal[1] * direction[1];
        var skew = (cutNormal[0] * normal[0] + cutNormal[1] * normal[1]) / along;
        var inset = clearance / Math.abs(along);
        function pointAt(base, distance, edge) {
            return [base[0] + direction[0] * (distance - skew * edge) + normal[0] * edge, base[1] + direction[1] * (distance - skew * edge) + normal[1] * edge];
        }
        return [pointAt(from, inset, rightEdge), pointAt(to, -inset, rightEdge), pointAt(to, -inset, leftEdge), pointAt(from, inset, leftEdge)];
    }

    /**
     * ヘリンボーン・和柄の並べ方を決める。両端をそろえるときは、縦横の比率がなるべく変わらないように、数と大きさを調整する
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（isMotifPattern() のもの）
     * @param {Object} settings - FillSettings のうち、太さ・間隔・角度・余白・edgeFit
     * @param {{width: number, height: number}} frameSize - オブジェクトの大きさ（pt）
     * @returns {Object} 並べ方。motif は伸び縮みさせた後の createMotif() の結果、shift は起点のずれの [x, y]（回転させる前）
     */
    function computeMotifLayout(basicPattern, settings, frameSize) {
        var size = settings.basicSizePt;
        var pitch = basicPattern.ignoresGap ? size : getPitchX(settings);
        var motif = createMotif(basicPattern, size, pitch);
        var layout = { angle: basicPattern.baseAngle + settings.angle, size: size, pitch: pitch, phase: 0, motif: motif, shift: [0, 0] };
        if (settings.edgeFit === "none" || !canFitEdges(basicPattern, settings.angle)) return finishLayout(1, 1);
        var inset = settings.marginPt;
        var isTurned = settings.angle % 180 !== 0;
        var lengthX = (isTurned ? frameSize.height : frameSize.width) - inset * 2;
        var lengthY = (isTurned ? frameSize.width : frameSize.height) - inset * 2;
        if (lengthX <= 0 || lengthY <= 0) return finishLayout(1, 1);
        var counts = findEvenCounts({ length: lengthX, step: motif.stepX, extra: 0, minCount: 1 }, { length: lengthY, step: motif.stepY, extra: 0, minCount: 1 });
        var scaleX = lengthX / (counts[0] * motif.stepX);
        var scaleY = lengthY / (counts[1] * motif.stepY);
        /* ［ぴったり］では帯や列の境目、［半分］ではその中央が縁に来る。青海波は、どちらでも円の中央か境目が来る
           "full" puts the boundaries of the strips or columns at the edges, "half" their middles; the seigaiha has its circles' middles or boundaries there either way */
        var isBoundary = settings.edgeFit === "full" || basicPattern.shape === "seigaiha";
        layout.shift = [isOdd(counts[0]) === isBoundary ? motif.stepX * scaleX / 2 : 0, isOdd(counts[1]) === isBoundary ? motif.stepY * scaleY / 2 : 0];
        return finishLayout(scaleX, scaleY);

        function finishLayout(scaleX, scaleY) {
            finishMotif(motif, size, pitch - size, scaleX, scaleY);
            return layout;
        }
    }

    /**
     * 図形の頂点とハンドルを、まとめて移す
     * @param {Array<Array<number>>} points - 頂点の [x, y]。曲線では、ハンドルの位置 left・right が付く
     * @param {Function} convert - [x, y] を受け取り、移した先の [x, y] を返す関数
     * @returns {Array<Array<number>>} 新しい頂点
     */
    function mapPoints(points, convert) {
        var mapped = [];
        for (var i = 0; i < points.length; i++) {
            var point = convert(points[i]);
            if (points[i].left) point.left = convert(points[i].left);
            if (points[i].right) point.right = convert(points[i].right);
            mapped.push(point);
        }
        if (points.isCurved) mapped.isCurved = true;
        if (points.tone) mapped.tone = points.tone;
        return mapped;
    }

    /**
     * 曲線の図形を、折れ線にする
     * @param {Array<Array<number>>} points - 頂点の [x, y]。left・right がハンドル
     * @param {number} stepCount - 曲線1区間を分ける数
     * @returns {Array<Array<number>>} 折れ線の頂点
     */
    function flattenCurves(points, stepCount) {
        if (!points.isCurved) return points;
        var flattened = [];
        for (var i = 0; i < points.length; i++) {
            var start = points[i];
            var end = points[(i + 1) % points.length];
            flattened.push([start[0], start[1]]);
            if (!start.right && !end.left) continue;
            var startHandle = start.right || start;
            var endHandle = end.left || end;
            for (var j = 1; j < stepCount; j++) {
                var t = j / stepCount;
                var s = 1 - t;
                var a = s * s * s, b = 3 * s * s * t, c = 3 * s * t * t, d = t * t * t;
                flattened.push([start[0] * a + startHandle[0] * b + endHandle[0] * c + end[0] * d, start[1] * a + startHandle[1] * b + endHandle[1] * c + end[1] * d]);
            }
        }
        if (points.tone) flattened.tone = points.tone;
        return flattened;
    }

    /**
     * 範囲を覆うヘリンボーン・和柄の図形を求める
     * @param {number} width - 範囲の幅
     * @param {number} height - 範囲の高さ
     * @param {Object} layout - computeMotifLayout() の結果
     * @param {boolean} asCurves - 曲線のままにするなら true。画面に描くときは false で、折れ線にする
     * @param {number} [previewScale] - プレビューの倍率。指定すると、頂点を使い回す {points, x, y}（x・y は移動量）を返す
     * @returns {Array<Array<Array<number>>>} 図形ごとの頂点の [x, y]（中心が原点、Y は上が正）
     */
    function coverAreaWithMotif(width, height, layout, asCurves, previewScale) {
        var motif = layout.motif;
        var cosValue = Math.cos(layout.angle * Math.PI / 180);
        var sinValue = Math.sin(layout.angle * Math.PI / 180);
        var reachX = (width * Math.abs(cosValue) + height * Math.abs(sinValue)) / 2;
        var reachY = (width * Math.abs(sinValue) + height * Math.abs(cosValue)) / 2;
        var covered = [];
        for (var n = 0; n < motif.lines.length; n++) covered = covered.concat(computeEndlessBands(motif.lines[n]));

        function turn(point) { return [point[0] * cosValue - point[1] * sinValue, point[0] * sinValue + point[1] * cosValue]; }

        for (var i = 0; i < motif.shapes.length; i++) {
            /* 大きさは折れ線で測り、範囲にかからないものを除く / measured on the flattened outline, to skip those outside the area */
            var flatPoints = flattenCurves(motif.shapes[i], MOTIF_CURVE_STEPS);
            var local = getPointsBounds([flatPoints]);
            if (previewScale) flatPoints = flattenCurves(motif.shapes[i], countCurveSteps(motif.shapes[i], Math.max(local.right - local.left, local.bottom - local.top) * previewScale));
            var turnedFlat = mapPoints(flatPoints, turn);
            var turned = getPointsBounds([turnedFlat]);
            var source = asCurves ? mapPoints(motif.shapes[i], turn) : turnedFlat;
            var firstColumn = Math.ceil((-reachX - layout.shift[0] - local.right) / motif.width);
            var lastColumn = Math.floor((reachX - layout.shift[0] - local.left) / motif.width);
            var firstRow = Math.ceil((-reachY - layout.shift[1] - local.bottom) / motif.height);
            var lastRow = Math.floor((reachY - layout.shift[1] - local.top) / motif.height);
            for (var row = firstRow; row <= lastRow; row++) {
                for (var column = firstColumn; column <= lastColumn; column++) {
                    var offset = turn([column * motif.width + layout.shift[0], row * motif.height + layout.shift[1]]);
                    if (offset[0] + turned.right <= -width / 2 + EDGE_TOLERANCE || offset[0] + turned.left >= width / 2 - EDGE_TOLERANCE) continue;
                    if (offset[1] + turned.bottom <= -height / 2 + EDGE_TOLERANCE || offset[1] + turned.top >= height / 2 - EDGE_TOLERANCE) continue;
                    /* プレビューでは頂点を使い回す。1つずつ作ると、数が多いときに極端に遅くなる / the preview shares the points; making them for every shape gets extremely slow with many shapes */
                    covered.push(previewScale ? { points: source, x: offset[0], y: offset[1] } : movePoints(source, offset));
                }
            }
        }
        return covered;

        /* 端のない線を、範囲の端から端まで描く / lines that run across the whole area */
        function computeEndlessBands(line) {
            var length = Math.sqrt(line.dx * line.dx + line.dy * line.dy);
            var normalX = -line.dy / length;
            var normalY = line.dx / length;
            var linePitch = Math.abs(line.nextX * normalX + line.nextY * normalY);
            var start = ((line.x + layout.shift[0]) * normalX + (line.y + layout.shift[1]) * normalY) / linePitch;
            return computeLineBands(width, height, layout.angle + Math.atan2(line.dy, line.dx) * 180 / Math.PI, layout.size, linePitch, start - Math.floor(start));
        }

        /* 曲線1区間の長さの目安（px）から、折れ線に分ける数を決める / the number of segments per curve, from its rough length in pixels */
        function countCurveSteps(points, sizeOnScreen) {
            return Math.max(2, Math.min(MOTIF_CURVE_STEPS, Math.ceil(Math.sqrt(sizeOnScreen * 3 / points.length))));
        }

        function movePoints(points, offset) {
            return mapPoints(points, function (point) { return [point[0] + offset[0], point[1] + offset[1]]; });
        }
    }

    /**
     * 範囲を覆うヘリンボーン・和柄の図形の、およその数を求める
     * @param {{width: number, height: number}} area - 範囲
     * @param {Object} layout - computeMotifLayout() の結果
     * @returns {number} 数
     */
    function estimateMotifCount(area, layout) {
        return Math.ceil(area.width * area.height / (layout.motif.width * layout.motif.height) * Math.max(1, layout.motif.shapes.length));
    }

    /**
     * 範囲を覆う市松模様かギンガムチェックの、色の付くマスの四隅を求める（中央の濃いマスは中心にそろえる）。
     * ギンガムチェックは、縦横の帯が重なるマスを濃く、片方だけのマスを薄く（isLight）、どちらもないマスを空ける
     * @param {number} width - 範囲の幅
     * @param {number} height - 範囲の高さ
     * @param {number} angle - 角度（°）
     * @param {number} squareSide - マスの一辺
     * @param {boolean} isGingham - ギンガムチェックなら true
     * @returns {Array<PlacedShape>} マスごとの四隅（中心が原点、Y は上が正）
     */
    function computeSquares(width, height, angle, squareSide, isGingham) {
        var cosValue = Math.cos(angle * Math.PI / 180);
        var sinValue = Math.sin(angle * Math.PI / 180);
        var halfSide = squareSide / 2;
        /* 回したマスの外接矩形の半分。範囲にかからないマスを除く / half the bounds of a turned square, to skip those outside the area */
        var reach = halfSide * (Math.abs(cosValue) + Math.abs(sinValue));
        var columnCount = Math.ceil((width * Math.abs(cosValue) + height * Math.abs(sinValue)) / 2 / squareSide);
        var rowCount = Math.ceil((width * Math.abs(sinValue) + height * Math.abs(cosValue)) / 2 / squareSide);
        var corners = [[-halfSide, -halfSide], [halfSide, -halfSide], [halfSide, halfSide], [-halfSide, halfSide]];
        var turnedCorners = [];
        for (var i = 0; i < corners.length; i++) turnedCorners.push([corners[i][0] * cosValue - corners[i][1] * sinValue, corners[i][0] * sinValue + corners[i][1] * cosValue]);
        var squares = [];
        for (var row = -rowCount; row <= rowCount; row++) {
            for (var column = -columnCount; column <= columnCount; column++) {
                if (isGingham ? isOdd(row) && isOdd(column) : isOdd(row + column)) continue;
                var centerX = (column * cosValue - row * sinValue) * squareSide;
                var centerY = (column * sinValue + row * cosValue) * squareSide;
                if (Math.abs(centerX) >= width / 2 + reach || Math.abs(centerY) >= height / 2 + reach) continue;
                var square = { points: turnedCorners, x: centerX, y: centerY };
                if (isGingham) {
                    square.isLight = isOdd(row + column);
                    square.row = row;
                    square.column = column;
                }
                squares.push(square);
            }
        }
        return squares;
    }

    /**
     * 範囲を覆う三角形（上向きの正三角形）、六角形（左右が縦の辺の正六角形）、ダイヤの頂点を求める。
     * 1行ごとに半分ずらして並べる。中央の1つは中心にそろえる
     * @param {string} shapeName - "triangle"・"hexagon"・"diamond"
     * @param {number} width - 範囲の幅
     * @param {number} height - 範囲の高さ
     * @param {number} angle - 角度（°）
     * @param {number} size - 三角形の一辺、または六角形の向かい合う辺の間
     * @param {number} pitch - 列の間隔（隣の中心までの距離）
     * @param {number} rowPitch - 行の間隔
     * @returns {Array<PlacedShape>} 1つごとの頂点（中心が原点、Y は上が正）。varyPolygons() 用の latticeRow・latticeColumn 付き
     */
    function computeTiles(shapeName, width, height, angle, size, pitch, rowPitch) {
        var cosValue = Math.cos(angle * Math.PI / 180);
        var sinValue = Math.sin(angle * Math.PI / 180);
        var isTriangle = (shapeName === "triangle");
        /* 三角形は外接矩形の中心、六角形は中心を原点にする / the origin is the center of the triangle's bounds, or of the hexagon */
        var halfHeight = isTriangle ? size * Math.sqrt(3) / 4 : size / Math.sqrt(3);
        var points = isTriangle ? [[-size / 2, -halfHeight], [size / 2, -halfHeight], [0, halfHeight]] :
            [[size / 2, -halfHeight / 2], [size / 2, halfHeight / 2], [0, halfHeight], [-size / 2, halfHeight / 2], [-size / 2, -halfHeight / 2], [0, -halfHeight]];
        if (shapeName === "diamond") points = [[size / 2, 0], [0, size * DIAMOND_HEIGHT_RATIO / 2], [-size / 2, 0], [0, -size * DIAMOND_HEIGHT_RATIO / 2]];
        var turnedPoints = [];
        var reachX = 0;
        var reachY = 0;
        for (var i = 0; i < points.length; i++) {
            turnedPoints.push([points[i][0] * cosValue - points[i][1] * sinValue, points[i][0] * sinValue + points[i][1] * cosValue]);
            reachX = Math.max(reachX, Math.abs(turnedPoints[i][0]));
            reachY = Math.max(reachY, Math.abs(turnedPoints[i][1]));
        }
        /* 範囲に図形の届く幅を足して、回した格子の行と列の数を決める / rows and columns of the turned lattice, for the area plus the reach of a shape */
        var halfWidth = width / 2 + reachX;
        var halfAreaHeight = height / 2 + reachY;
        var columnCount = Math.ceil((halfWidth * Math.abs(cosValue) + halfAreaHeight * Math.abs(sinValue)) / pitch) + 1;
        var rowCount = Math.ceil((halfWidth * Math.abs(sinValue) + halfAreaHeight * Math.abs(cosValue)) / rowPitch);
        var tiles = [];
        for (var row = -rowCount; row <= rowCount; row++) {
            for (var column = -columnCount; column <= columnCount; column++) {
                var latticeX = (column + (isOdd(row) ? 0.5 : 0)) * pitch;
                var latticeY = row * rowPitch;
                var centerX = latticeX * cosValue - latticeY * sinValue;
                var centerY = latticeX * sinValue + latticeY * cosValue;
                if (Math.abs(centerX) >= halfWidth || Math.abs(centerY) >= halfAreaHeight) continue;
                tiles.push({ points: turnedPoints, x: centerX, y: centerY, latticeRow: row, latticeColumn: column });
            }
        }
        return tiles;
    }

    /**
     * マスを並べる柄か（間隔は使わず、マスの一辺だけで決まる）
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @returns {boolean} 市松模様かギンガムチェックなら true
     */
    function isSquarePattern(basicPattern) {
        return basicPattern.shape === "checker" || basicPattern.shape === "gingham";
    }

    /**
     * ギンガムチェックの薄いマスを、隣の濃いマスの下へ少し伸ばし、薄いマスから先に塗る順に並べる。
     * 境目に白い筋が見えないようにするため。ほかの柄はそのまま返す
     * @param {Array<PlacedShape>} polygons - マス
     * @returns {Array<PlacedShape>} 塗る順に並べたマス
     */
    function connectGinghamSquares(polygons) {
        if (polygons.length === 0 || typeof polygons[0].row !== "number") return polygons;
        var overlapRatio = 0.1;
        var lightSquares = [];
        var solidSquares = [];
        var solidKeys = {};
        for (var i = 0; i < polygons.length; i++) {
            if (polygons[i].isLight) continue;
            solidSquares.push(polygons[i]);
            solidKeys[polygons[i].row + "," + polygons[i].column] = true;
        }

        /* 薄いマスの頂点。伸ばし方が同じものは使い回す / corners of the light squares, shared by those extended in the same way */
        var lightCorners = {};
        function getLightCorners(points, isBesideColumns, hasBefore, hasAfter) {
            var key = (isBesideColumns ? 4 : 0) + (hasBefore ? 2 : 0) + (hasAfter ? 1 : 0);
            if (!lightCorners[key]) {
                var corners = [];
                for (var i = 0; i < points.length; i++) corners.push([points[i][0], points[i][1]]);
                /* 四隅は左下・右下・右上・左上の順 / corners run lower left, lower right, upper right, upper left */
                extendSide(corners[0], corners[isBesideColumns ? 1 : 3], hasBefore, hasAfter);
                extendSide(corners[isBesideColumns ? 3 : 1], corners[2], hasBefore, hasAfter);
                corners.isLight = true;
                lightCorners[key] = corners;
            }
            return lightCorners[key];
        }

        /* before と after を結ぶ辺を、濃いマスのある側へ伸ばす / extends the side between two corners toward the solid squares */
        function extendSide(before, after, hasBefore, hasAfter) {
            var shiftX = (after[0] - before[0]) * overlapRatio;
            var shiftY = (after[1] - before[1]) * overlapRatio;
            if (hasBefore) {
                before[0] -= shiftX;
                before[1] -= shiftY;
            }
            if (hasAfter) {
                after[0] += shiftX;
                after[1] += shiftY;
            }
        }

        for (var j = 0; j < polygons.length; j++) {
            var square = polygons[j];
            if (!square.isLight) continue;
            var isBesideColumns = isOdd(square.column); /* 濃いマスが左右にあるか、上下にあるか / solid squares are left and right, or below and above */
            var hasBefore = solidKeys[isBesideColumns ? square.row + "," + (square.column - 1) : (square.row - 1) + "," + square.column];
            var hasAfter = solidKeys[isBesideColumns ? square.row + "," + (square.column + 1) : (square.row + 1) + "," + square.column];
            square.points = getLightCorners(square.points, isBesideColumns, hasBefore, hasAfter);
            lightSquares.push(square);
        }
        return lightSquares.concat(solidSquares);
    }

    /**
     * 範囲を覆う多角形の柄（市松模様・ギンガムチェック・三角形・六角形・ダイヤ）の頂点を求める
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @param {number} width - 範囲の幅
     * @param {number} height - 範囲の高さ
     * @param {number} angle - 角度（°）
     * @param {number} size - マス・三角形の一辺、または六角形の幅
     * @param {number} pitch - 列の間隔（市松模様・ギンガムチェックでは使わない）
     * @param {number} rowPitch - 行の間隔（同上）
     * @returns {Array<PlacedShape>} 1つごとの頂点（中心が原点、Y は上が正）
     */
    function computePolygons(basicPattern, width, height, angle, size, pitch, rowPitch) {
        if (isSquarePattern(basicPattern)) return computeSquares(width, height, angle, size, basicPattern.shape === "gingham");
        return computeTiles(basicPattern.shape, width, height, angle, size, pitch, rowPitch);
    }

    /**
     * コンフェッティを1つずつ置くマスの一辺を求める
     * @param {number} size - 太さ
     * @param {number} gap - 間隔
     * @param {boolean} isDetailed - コンフェッティ（詳細）なら true
     * @returns {number} 一辺
     */
    function getConfettiCellSide(size, gap, isDetailed) {
        var lengthRatio = isDetailed ? DETAILED_CONFETTI_LENGTH_RATIO : CONFETTI_LENGTH_RATIO;
        return Math.sqrt((size * lengthRatio + gap) * (size + gap)) * (isDetailed ? DETAILED_CONFETTI_SPREAD_RATIO : CONFETTI_SPREAD_RATIO);
    }

    /**
     * 2つの線分の間の距離の2乗を求める
     * @param {{x1: number, y1: number, x2: number, y2: number}} first - 線分
     * @param {{x1: number, y1: number, x2: number, y2: number}} second - もう1つの線分
     * @returns {number} 距離の2乗。交わっていれば 0
     */
    function measureSegmentGap(first, second) {
        /* 何度も呼ぶので、関数に分けずに計算する / kept inline, because this runs many times */
        var firstX = first.x2 - first.x1;
        var firstY = first.y2 - first.y1;
        if ((firstX * (second.y1 - first.y1) - firstY * (second.x1 - first.x1)) * (firstX * (second.y2 - first.y1) - firstY * (second.x2 - first.x1)) < 0) {
            var secondX = second.x2 - second.x1;
            var secondY = second.y2 - second.y1;
            if ((secondX * (first.y1 - second.y1) - secondY * (first.x1 - second.x1)) * (secondX * (first.y2 - second.y1) - secondY * (first.x2 - second.x1)) < 0) return 0;
        }
        /* 交わらない2つの線分は、どちらかの端で最も近づく / two segments that do not cross are closest at one of their ends */
        return Math.min(
            measureSquaredDistance(first.x1, first.y1, second.x1, second.y1, second.x2, second.y2),
            measureSquaredDistance(first.x2, first.y2, second.x1, second.y1, second.x2, second.y2),
            measureSquaredDistance(second.x1, second.y1, first.x1, first.y1, first.x2, first.y2),
            measureSquaredDistance(second.x2, second.y2, first.x1, first.y1, first.x2, first.y2)
        );
    }

    /**
     * コンフェッティ（角度の異なる短い帯）を散らす。範囲をマスに分け、マスごとに1つ、ほかの帯と間隔以上離れる位置を探す。
     * そのあと、まわりの帯や縁と近すぎるものを少しずつ離して、アキをならす（evenOut()）。
     * ［大きさのゆらぎ］は、置いた位置のまま長さだけを短くする（太さより短くはしない）。
     * 乱数はマスの位置から決めるので、範囲が変わっても、ほぼ同じ並びになる
     * @param {{width: number, height: number}} area - 散らす範囲（中心が原点）
     * @param {Object} settings - FillSettings のうち、太さ・間隔・余白・sizeJitter・randomSeed
     * @param {number} itemIndex - 何番目のオブジェクトか
     * @param {DotShape|null} fittingShape - この形に丸ごと収まるものだけを置く。null なら縁にかかるものも置く
     * @param {boolean} isDetailed - コンフェッティ（詳細）なら true。帯を短くして、同じ範囲に置く数を増やす
     * @returns {Array<Array<Array<number>>>} 帯ごとの四隅の [x, y]（varyPolygons() 用の latticeRow・latticeColumn 付き）
     */
    function computeConfetti(area, settings, itemIndex, fittingShape, isDetailed) {
        var size = settings.basicSizePt;
        var gap = settings.basicGapPt;
        var cellSide = getConfettiCellSide(size, gap, isDetailed);
        var lengthRatio = isDetailed ? DETAILED_CONFETTI_LENGTH_RATIO : CONFETTI_LENGTH_RATIO;
        var length = size * lengthRatio;
        var clearance = size + gap;
        var seedOffset = deriveSeed(settings.randomSeed, itemIndex * 3) % 10007;
        var columnCount = Math.ceil((area.width / 2 + length / 2) / cellSide + 0.5);
        var rowCount = Math.ceil((area.height / 2 + length / 2) / cellSide + 0.5);
        var reach = Math.ceil((length + clearance) / cellSide + 1);
        var stripRows = []; /* 置いた帯。行・列とも 0 から数える / placed strips, with rows and columns counted from 0 */
        var edges = fittingShape ? measureEdges(fittingShape.edges) : [];
        var polygons = [];
        /* 何度も計算するので、途中の入れ物は使い回す / these are reused, because the steps below run many times */
        var trialStrip = {};
        var push = { x: 0, y: 0 };
        for (var row = -rowCount; row <= rowCount; row++) {
            stripRows.push([]);
            for (var column = -columnCount; column <= columnCount; column++) stripRows[row + rowCount].push(placeStrip(row, column, 0));
        }
        for (var pass = 1; pass <= CONFETTI_EVEN_PASSES; pass++) evenOut(pass);
        for (row = -rowCount; row <= rowCount; row++) {
            for (column = -columnCount; column <= columnCount; column++) {
                var strip = stripRows[row + rowCount][column + columnCount];
                if (!strip) continue;
                if (Math.abs(strip.x) - length / 2 > area.width / 2 || Math.abs(strip.y) - length / 2 > area.height / 2) continue;
                polygons.push(toPolygon(strip, row, column));
            }
        }
        return polygons;

        /* マスと用途から決まる 0〜1 の値。1・2 は varyPolygons() が使う / a value from 0 to 1 for a cell and a purpose; varyPolygons() uses 1 and 2 */
        function getRandomAt(row, column, kind) {
            var hash = Math.sin(row * 12.9898 + column * 78.233 + (seedOffset + kind * 31) * 0.61803) * 43758.5453;
            return hash - Math.floor(hash);
        }

        /* 帯を、指定の位置と向きに置く（strip を書き換えて返す）/ puts the strip at a position and angle, in place */
        function setStrip(strip, x, y, radians) {
            var halfX = Math.cos(radians) * length / 2;
            var halfY = Math.sin(radians) * length / 2;
            strip.x = x;
            strip.y = y;
            strip.x1 = x - halfX;
            strip.y1 = y - halfY;
            strip.x2 = x + halfX;
            strip.y2 = y + halfY;
            strip.radians = radians;
            return strip;
        }

        /* pass は、ならす前なら 0。ならす途中で空いているマスに置くときは、回ごとに別の位置を試す / pass 0 is the first placement; later passes try other spots for the empty cells */
        function placeStrip(row, column, pass) {
            var neighbors = null;
            var rowShift = isOdd(row) ? 0.5 : 0; /* 1行おきに半マスずらす / every other row is shifted by half a cell */
            var spread = pass === 0 ? CONFETTI_SCATTER : 1.2;
            for (var i = 0; i < CONFETTI_MAX_TRIES; i++) {
                var kind = 3 + (pass * CONFETTI_MAX_TRIES + i) * 3;
                var x = (column + rowShift + (getRandomAt(row, column, kind) - 0.5) * spread) * cellSide;
                var y = (row + (getRandomAt(row, column, kind + 1) - 0.5) * spread) * cellSide;
                /* 中心が範囲の外なら、収まらない / it cannot fit when its center is outside */
                if (fittingShape && (Math.abs(x) > area.width / 2 || Math.abs(y) > area.height / 2)) continue;
                setStrip(trialStrip, x, y, getRandomAt(row, column, kind + 2) * Math.PI);
                if (!neighbors) neighbors = findNeighbors(row, column);
                if (isClear(trialStrip, neighbors) && (!fittingShape || isStripFitting(trialStrip))) return setStrip({}, x, y, trialStrip.radians);
            }
            return null;
        }

        /* 帯を1つずつ、まわりの帯や縁から離れる向きに動かす。空いているマスには、置けるようになっていれば置く。
           数が多いと時間がかかるので、離れる向きは中心どうしの距離だけで決める
           Pushes each strip away from nearby strips and edges, and fills empty cells that have room by now.
           Only the centers are compared, because this runs many times */
        function evenOut(pass) {
            for (var row = -rowCount; row <= rowCount; row++) {
                var stripRow = stripRows[row + rowCount];
                for (var column = -columnCount; column <= columnCount; column++) {
                    var strip = stripRow[column + columnCount];
                    if (!strip) {
                        stripRow[column + columnCount] = placeStrip(row, column, pass);
                        continue;
                    }
                    var neighbors = findNeighbors(row, column);
                    measurePush(strip, neighbors);
                    if (Math.abs(push.x) + Math.abs(push.y) < cellSide * 0.04) continue; /* ほぼつり合っている / already balanced */
                    setStrip(trialStrip, strip.x + push.x, strip.y + push.y, strip.radians);
                    if (isClear(trialStrip, neighbors) && (!fittingShape || isStripFitting(trialStrip))) setStrip(strip, trialStrip.x, trialStrip.y, strip.radians);
                }
            }
        }

        /* 近いものほど強く押される。1回に動く幅は、マスの一辺の CONFETTI_MAX_PUSH まで。結果は push に入れる / closer things push harder, up to CONFETTI_MAX_PUSH of a cell at a time; the result goes to push */
        function measurePush(strip, neighbors) {
            var pushX = 0;
            var pushY = 0;
            var unit = cellSide * cellSide;
            var dx;
            var dy;
            var squaredDistance;
            var i;
            for (i = 0; i < neighbors.length; i++) {
                dx = strip.x - neighbors[i].x;
                dy = strip.y - neighbors[i].y;
                squaredDistance = (dx * dx + dy * dy) / unit;
                if (squaredDistance > 3 || squaredDistance === 0) continue;
                var strength = 1 / (squaredDistance * squaredDistance);
                pushX += dx * strength;
                pushY += dy * strength;
            }
            for (i = 0; i < edges.length; i++) {
                /* 縁は、2倍の距離にある帯と同じ強さで押す / an edge pushes like a strip twice as far away */
                var edge = edges[i];
                var ratio = ((strip.x - edge.x1) * (edge.x2 - edge.x1) + (strip.y - edge.y1) * (edge.y2 - edge.y1)) / (edge.halfLength * edge.halfLength * 4);
                if (!(ratio >= 0 && ratio <= 1)) continue;
                dx = (strip.x - edge.x1 - ratio * (edge.x2 - edge.x1)) * 2;
                dy = (strip.y - edge.y1 - ratio * (edge.y2 - edge.y1)) * 2;
                squaredDistance = (dx * dx + dy * dy) / unit;
                if (squaredDistance > 3 || squaredDistance === 0) continue;
                pushX += dx / (squaredDistance * squaredDistance);
                pushY += dy / (squaredDistance * squaredDistance);
            }
            var limit = CONFETTI_MAX_PUSH * cellSide;
            var scale = Math.min(CONFETTI_PUSH_RATIO, limit / Math.max(Math.sqrt(pushX * pushX + pushY * pushY), limit / 1000));
            push.x = pushX * scale;
            push.y = pushY * scale;
        }

        /* 置いてある、近くの帯（自分は除く）/ strips placed nearby, except the one in this cell */
        function findNeighbors(row, column) {
            var nearStrips = []; /* 配列は使い回さない。空にして入れ直すと、作り直すより何倍も遅い / made anew each time: emptying and refilling one array is several times slower */
            var firstColumn = Math.max(0, column + columnCount - reach);
            var lastRow = Math.min(stripRows.length - 1, row + rowCount + reach);
            for (var i = Math.max(0, row + rowCount - reach); i <= lastRow; i++) {
                var stripRow = stripRows[i];
                var lastColumn = Math.min(stripRow.length - 1, column + columnCount + reach);
                for (var j = firstColumn; j <= lastColumn; j++) if (stripRow[j] && !(i === row + rowCount && j === column + columnCount)) nearStrips.push(stripRow[j]);
            }
            return nearStrips;
        }

        function isClear(strip, neighbors) {
            var farSquare = (length + clearance) * (length + clearance);
            var clearSquare = clearance * clearance;
            for (var i = 0; i < neighbors.length; i++) {
                var dx = strip.x - neighbors[i].x;
                var dy = strip.y - neighbors[i].y;
                var centerSquare = dx * dx + dy * dy;
                if (centerSquare < farSquare && (centerSquare < clearSquare || measureSegmentGap(strip, neighbors[i]) < clearSquare)) return false;
            }
            return true;
        }

        /* 辺に、中心と長さの半分を付ける / adds the center and half the length to each edge */
        function measureEdges(shapeEdges) {
            var measuredEdges = [];
            for (var i = 0; i < shapeEdges.length; i++) {
                var edge = shapeEdges[i];
                measuredEdges.push({
                    x1: edge.x1, y1: edge.y1, x2: edge.x2, y2: edge.y2, x: (edge.x1 + edge.x2) / 2, y: (edge.y1 + edge.y2) / 2,
                    halfLength: getDistance([edge.x1, edge.y1], [edge.x2, edge.y2]) / 2
                });
            }
            return measuredEdges;
        }

        /* 帯の四隅は、中心線から太さの半分までにある / the corners lie within half a width of the center line */
        function isStripFitting(strip) {
            var distance = settings.marginPt + size / 2;
            var square = distance * distance;
            var i;
            if (distance >= 0) {
                if (!isPointInside(fittingShape, strip.x1, strip.y1)) return false;
                for (i = 0; i < edges.length; i++) {
                    /* 遠い辺は、中心どうしの距離だけで除く / far edges are ruled out by their centers */
                    var dx = strip.x - edges[i].x;
                    var dy = strip.y - edges[i].y;
                    var limit = edges[i].halfLength + length / 2 + distance;
                    if (dx * dx + dy * dy < limit * limit && measureSegmentGap(strip, edges[i]) < square) return false;
                }
                return true;
            }
            /* 負のマージンでは、縁からその幅まで外に出てよい / a negative margin lets the strip reach that far outside */
            return isNearShape(strip.x1, strip.y1) && isNearShape(strip.x2, strip.y2);

            function isNearShape(x, y) {
                if (isPointInside(fittingShape, x, y)) return true;
                for (var j = 0; j < fittingShape.edges.length; j++) {
                    var edge = fittingShape.edges[j];
                    if (measureSquaredDistance(x, y, edge.x1, edge.y1, edge.x2, edge.y2) < square) return true;
                }
                return false;
            }
        }

        function toPolygon(strip, row, column) {
            var sideX = -(strip.y2 - strip.y1) / length * size / 2;
            var sideY = (strip.x2 - strip.x1) / length * size / 2;
            var ratio = Math.max(1 - settings.sizeJitter / 100 * getRandomAt(row, column, 2), 1 / lengthRatio);
            var endX = (strip.x2 - strip.x) * ratio;
            var endY = (strip.y2 - strip.y) * ratio;
            var polygon = [
                [strip.x - endX - sideX, strip.y - endY - sideY], [strip.x + endX - sideX, strip.y + endY - sideY],
                [strip.x + endX + sideX, strip.y + endY + sideY], [strip.x - endX + sideX, strip.y - endY + sideY]
            ];
            polygon.latticeRow = row;
            polygon.latticeColumn = column;
            return polygon;
        }
    }

    /**
     * コンフェッティ（丸型線端）の、帯の両端を丸くする。長さと太さは変えない。ほかの柄はそのまま返す
     * @param {Array<Array<Array<number>>>} strips - 帯ごとの四隅の [x, y]（computeConfetti() の順）
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @param {boolean} asCurves - 曲線（頂点の left・right がハンドル）にするなら true。画面に描くときは false で、折れ線にする
     * @returns {Array<Object>} 帯ごとの頂点。曲線では、両端の円 ends を付ける。太さと同じ長さの帯は、ドット {x, y, radius} にする
     */
    function roundStripEnds(strips, basicPattern, asCurves) {
        if (!basicPattern.isRound) return strips;
        var roundStrips = [];
        for (var i = 0; i < strips.length; i++) roundStrips.push(roundStrip(strips[i]));
        return roundStrips;

        function roundStrip(corners) {
            var points = [];
            if (!asCurves) {
                traceRoundStrip(corners, function (x, y) { points.push([x, y]); });
                return points;
            }
            var radius = getDistance(corners[1], corners[2]) / 2;
            var length = getDistance(corners[0], corners[1]);
            /* 帯に沿った向きと、それに垂直な向き / along the strip, and across it */
            var alongX = (corners[1][0] - corners[0][0]) / length;
            var alongY = (corners[1][1] - corners[0][1]) / length;
            var acrossX = (corners[2][0] - corners[1][0]) / (radius * 2);
            var acrossY = (corners[2][1] - corners[1][1]) / (radius * 2);
            var centerX = (corners[0][0] + corners[2][0]) / 2;
            var centerY = (corners[0][1] + corners[2][1]) / 2;
            var reach = Math.max(length / 2 - radius, 0); /* 中央から、端の円の中心まで / from the middle to the center of an end circle */
            function pointAt(along, across) { return [centerX + alongX * along + acrossX * across, centerY + alongY * along + acrossY * across]; }
            if (reach < EDGE_TOLERANCE) return { x: centerX, y: centerY, radius: radius };
            var handle = radius * CIRCLE_HANDLE_RATIO;
            var tip = reach + radius;
            addNode(-reach, -radius, -reach - handle, -radius, -reach, -radius);
            addNode(reach, -radius, reach, -radius, reach + handle, -radius);
            addNode(tip, 0, tip, -handle, tip, handle);
            addNode(reach, radius, reach + handle, radius, reach, radius);
            addNode(-reach, radius, -reach, radius, -reach - handle, radius);
            addNode(-tip, 0, -tip, handle, -tip, -handle);
            var startCenter = pointAt(-reach, 0);
            var endCenter = pointAt(reach, 0);
            points.ends = [{ x: startCenter[0], y: startCenter[1], radius: radius }, { x: endCenter[0], y: endCenter[1], radius: radius }];
            return points;

            function addNode(along, across, leftAlong, leftAcross, rightAlong, rightAcross) {
                var point = pointAt(along, across);
                point.left = pointAt(leftAlong, leftAcross);
                point.right = pointAt(rightAlong, rightAcross);
                points.push(point);
            }
        }
    }

    /**
     * 帯の端を丸めた輪郭を、折れ線でたどる
     * @param {Array<Array<number>>} corners - 帯の四隅の [x, y]
     * @param {function(number, number): void} addPoint - 点ごとに x・y を渡して呼ぶ
     * @returns {void}
     */
    function traceRoundStrip(corners, addPoint) {
        /* 長さの半分と太さの半分を、向き付きで / half the length and half the width, with their directions */
        var halfLengthX = (corners[1][0] - corners[0][0]) / 2;
        var halfLengthY = (corners[1][1] - corners[0][1]) / 2;
        var radiusX = (corners[2][0] - corners[1][0]) / 2;
        var radiusY = (corners[2][1] - corners[1][1]) / 2;
        var centerX = (corners[0][0] + corners[2][0]) / 2;
        var centerY = (corners[0][1] + corners[2][1]) / 2;
        var halfLength = Math.sqrt(halfLengthX * halfLengthX + halfLengthY * halfLengthY);
        var radius = Math.sqrt(radiusX * radiusX + radiusY * radiusY);
        var reach = Math.max(halfLength - radius, 0); /* 中央から、端の円の中心まで / from the middle to the center of an end circle */
        for (var i = 0; i <= ROUND_END_STEPS * 2 + 1; i++) {
            var isStart = (i > ROUND_END_STEPS);
            var radians = ((isStart ? i - 1 : i) / ROUND_END_STEPS - 0.5) * Math.PI;
            var along = ((isStart ? -reach : reach) + Math.cos(radians) * radius) / halfLength;
            var across = Math.sin(radians);
            addPoint(centerX + halfLengthX * along + radiusX * across, centerY + halfLengthY * along + radiusY * across);
        }
    }

    /**
     * 多角形の大きさをばらつかせ、密度に合わせて間引く。並びの中の位置から決めるので、描く範囲が異なっても（プレビューと実行結果でも）同じになる
     * @param {Array<PlacedShape|Array<Array<number>>>} polygons - 多角形（コンフェッティは頂点の [x, y]）
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（多角形とコンフェッティ以外では、何もしない）
     * @param {Object} settings - FillSettings のうち、sizeJitter・density・randomSeed
     * @param {number} itemIndex - 何番目のオブジェクトか
     * @returns {Array<PlacedShape|Array<Array<number>>>} 残った多角形
     */
    function varyPolygons(polygons, basicPattern, settings, itemIndex) {
        if ((basicPattern.group !== "polygon" && basicPattern.shape !== "confetti") || (settings.sizeJitter === 0 && settings.density >= 100)) return polygons;
        var seedOffset = deriveSeed(settings.randomSeed, itemIndex * 3) % 10007;

        /* 行・列から決まる 0〜1 の値。kind ごとに別の値になる / a value from 0 to 1 for a row and column, different for each kind */
        function getRandomAt(polygon, kind) {
            var hash = Math.sin(polygon.latticeRow * 12.9898 + polygon.latticeColumn * 78.233 + (seedOffset + kind * 31) * 0.61803) * 43758.5453;
            return hash - Math.floor(hash);
        }

        var variedPolygons = [];
        for (var i = 0; i < polygons.length; i++) {
            var polygon = polygons[i];
            if (getRandomAt(polygon, 1) * 100 >= settings.density) continue;
            variedPolygons.push(polygon);
            if (!polygon.points) continue; /* コンフェッティの長さは computeConfetti() で変えてある / the confetti is already shortened */
            /* 頂点の中央を動かさずに縮める / shrink around the middle of the points */
            var center = getPointsCenter(polygon.points);
            polygon.scale = 1 - settings.sizeJitter / 100 * getRandomAt(polygon, 2);
            polygon.x += center[0] * (1 - polygon.scale);
            polygon.y += center[1] * (1 - polygon.scale);
        }
        return variedPolygons;
    }

    /**
     * 頂点の平均の位置を求める
     * @param {Array<Array<number>>} points - 頂点の [x, y]
     * @returns {Array<number>} [x, y]
     */
    function getPointsCenter(points) {
        var sumX = 0;
        var sumY = 0;
        for (var i = 0; i < points.length; i++) {
            sumX += points[i][0];
            sumY += points[i][1];
        }
        return [sumX / points.length, sumY / points.length];
    }

    /**
     * 形に丸ごと収まる多角形だけを並べる。両端をそろえないときは、起点を変えて試し、いちばん多く収まる並びにする
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（市松模様・ギンガムチェック・三角形・六角形・ダイヤ）
     * @param {Object} settings - FillSettings のうち、大きさ・間隔・角度・余白
     * @param {DotShape} shape - 形
     * @param {Object|null} polygonFit - computePolygonFit() の結果
     * @returns {Array<PlacedShape>} 1つごとの頂点
     */
    function computeFittingPolygons(basicPattern, settings, shape, polygonFit) {
        var angle = basicPattern.baseAngle + settings.angle;
        var size = settings.basicSizePt;
        var pitch = getPitchX(settings);
        var margin = settings.marginPt;
        var filledSize = getFilledSize(shape, margin);
        if (polygonFit) return keepFittingPolygons(coverAreaWithPolygons(basicPattern, settings, filledSize, polygonFit), shape, margin, 0, 0, {});
        var isSquare = isSquarePattern(basicPattern);
        var stepX = isSquare ? size : pitch;
        var stepY = (isSquare ? size : pitch) * getRowRatio(basicPattern);
        /* 起点をずらしても端が足りるように、1つ分ずつ広く並べる / one extra step on each side, so shifting the origin leaves no gap */
        var extra = Math.max(stepX, stepY) * 2;
        var polygons = computePolygons(basicPattern, filledSize.width + extra, filledSize.height + extra, angle, size, pitch, pitch * getRowRatio(basicPattern));
        if (polygons.length > MAX_CENTERING_DOT_COUNT) return keepFittingPolygons(polygons, shape, margin, 0, 0, {});
        var centerPhases = [[0, 0], [0.5, 0], [0, 0.5], [0.5, 0.5]];
        /* マスの柄では、中央に来るマスの種類も変えて試す / square patterns also try the other kinds of squares at the center */
        if (isSquare) centerPhases.push([1, 0]);
        if (basicPattern.shape === "gingham") centerPhases.push([0, 1], [1, 1]);
        var cosValue = Math.cos(angle * Math.PI / 180);
        var sinValue = Math.sin(angle * Math.PI / 180);
        var bestPolygons = [];
        var bestShift = [0, 0];
        var cells = {};
        for (var i = 0; i < centerPhases.length; i++) {
            var localX = centerPhases[i][0] * stepX;
            var localY = centerPhases[i][1] * stepY;
            var candidates = keepFittingPolygons(polygons, shape, margin, localX * cosValue - localY * sinValue, localX * sinValue + localY * cosValue, cells);
            if (candidates.length <= bestPolygons.length) continue;
            bestPolygons = candidates;
            bestShift = [localX * cosValue - localY * sinValue, localX * sinValue + localY * cosValue];
        }
        for (var j = 0; j < bestPolygons.length; j++) {
            bestPolygons[j].x += bestShift[0];
            bestPolygons[j].y += bestShift[1];
        }
        return bestPolygons;
    }

    /**
     * ずらしたときに、縁から余白以上内側に丸ごと収まる多角形だけを選ぶ（ずらすのは呼び出し元）
     * @param {Array<PlacedShape>} polygons - 同じ形と向きの凸多角形
     * @param {DotShape} shape - 形
     * @param {number} margin - 縁から空ける距離
     * @param {number} shiftX - 横にずらす量
     * @param {number} shiftY - 縦にずらす量
     * @param {Object} cells - 近くの辺の控え。初回は空のオブジェクトで、形・余白・図形の大きさが同じあいだ使い回す
     * @returns {Array<PlacedShape>} 収まる多角形（位置は元のまま）
     */
    function keepFittingPolygons(polygons, shape, margin, shiftX, shiftY, cells) {
        if (polygons.length === 0) return [];
        /* どれも同じ形なので、中心から見た頂点と辺、すべての頂点を含む円と辺に収まる円の半径を一度だけ求める
           All have the same shape, so its points and sides from the center, and the circles around and inside it, are found once */
        var sharedPoints = polygons[0].points;
        var pointCount = sharedPoints.length;
        var pointsCenter = getPointsCenter(sharedPoints);
        var localPoints = [];
        for (var i = 0; i < pointCount; i++) localPoints.push([sharedPoints[i][0] - pointsCenter[0], sharedPoints[i][1] - pointsCenter[1]]);
        var outerRadius = 0;
        var innerRadius = Infinity;
        var sides = [];
        for (var n = 0; n < localPoints.length; n++) {
            var point = localPoints[n];
            var nextPoint = localPoints[(n + 1) % localPoints.length];
            var sideLength = Math.sqrt(Math.pow(nextPoint[0] - point[0], 2) + Math.pow(nextPoint[1] - point[1], 2));
            var side = { x: (nextPoint[1] - point[1]) / sideLength, y: (point[0] - nextPoint[0]) / sideLength }; /* 辺に垂直な向き / perpendicular to the side */
            side.distance = point[0] * side.x + point[1] * side.y;
            if (side.distance < 0) side = { x: -side.x, y: -side.y, distance: -side.distance };
            sides.push(side);
            outerRadius = Math.max(outerRadius, Math.sqrt(point[0] * point[0] + point[1] * point[1]));
            innerRadius = Math.min(innerRadius, side.distance);
        }
        /* 形を粗いマスに分け、マスごとに近くの辺を控える。輪郭から遠い多角形は、辺を調べずに決まる
           The shape is split into coarse cells that remember their nearby edges, so polygons far from the outline need no edge tests */
        var cellSide = Math.max(shape.width, shape.height) / FIT_CELL_COUNT;
        var cellReach = cellSide * Math.SQRT1_2 + outerRadius + Math.abs(margin);

        /**
         * 点のあるマスを返す（初めてのマスなら作る）
         * @param {number} x - X 座標
         * @param {number} y - Y 座標
         * @returns {{edges: Array<Object>, isInside: boolean}} 近くの辺と、マスの中心が形の内側か
         */
        function findCell(x, y) {
            var column = Math.floor(x / cellSide);
            var row = Math.floor(y / cellSide);
            var key = column + "," + row;
            if (!cells[key]) {
                var cellX = (column + 0.5) * cellSide;
                var cellY = (row + 0.5) * cellSide;
                cells[key] = { edges: [], isInside: isPointInside(shape, cellX, cellY) };
                for (var i = 0; i < shape.edges.length; i++) {
                    var edge = shape.edges[i];
                    if (measureSquaredDistance(cellX, cellY, edge.x1, edge.y1, edge.x2, edge.y2) < cellReach * cellReach) cells[key].edges.push(edge);
                }
            }
            return cells[key];
        }

        /**
         * 多角形が、縁から余白以上内側に丸ごと収まるか判定する
         * @param {number} centerX - 中心の X 座標
         * @param {number} centerY - 中心の Y 座標
         * @returns {boolean} 収まれば true
         */
        function isPolygonFitting(centerX, centerY) {
            var cell = findCell(centerX, centerY);
            if (cell.edges.length === 0) return cell.isInside;
            if (margin < 0) return isPolygonNearShape(cell.edges, centerX, centerY);
            var closeEdges = [];
            var clearSquare = (outerRadius + margin) * (outerRadius + margin);
            var blockedSquare = Math.pow(innerRadius + margin - EDGE_TOLERANCE, 2);
            for (var i = 0; i < cell.edges.length; i++) {
                var edge = cell.edges[i];
                var centerSquare = measureSquaredDistance(centerX, centerY, edge.x1, edge.y1, edge.x2, edge.y2);
                if (centerSquare < blockedSquare) return false;
                if (centerSquare < clearSquare) closeEdges.push(edge);
            }
            if (!isPointInside(shape, centerX, centerY)) return false;
            for (var j = 0; j < closeEdges.length; j++) {
                if (isTouchingEdge(closeEdges[j], centerX, centerY)) return false;
            }
            return true;
        }

        /**
         * 多角形の頂点がすべて、形の内側か、縁から負のマージンの幅までの外側にあるか判定する
         * @param {Array<Object>} nearEdges - 近くの辺
         * @param {number} centerX - 多角形の中心の X 座標
         * @param {number} centerY - 多角形の中心の Y 座標
         * @returns {boolean} あれば true
         */
        function isPolygonNearShape(nearEdges, centerX, centerY) {
            var reachSquare = (EDGE_TOLERANCE - margin) * (EDGE_TOLERANCE - margin);
            for (var i = 0; i < pointCount; i++) {
                var x = centerX + localPoints[i][0];
                var y = centerY + localPoints[i][1];
                var isNear = false;
                for (var j = 0; j < nearEdges.length && !isNear; j++) {
                    isNear = measureSquaredDistance(x, y, nearEdges[j].x1, nearEdges[j].y1, nearEdges[j].x2, nearEdges[j].y2) < reachSquare;
                }
                if (!isNear && !isPointInside(shape, x, y)) return false;
            }
            return true;
        }

        /**
         * 多角形と辺の間が、余白より狭いか判定する（円だけでは決められないもの用）
         * @param {{x1: number, y1: number, x2: number, y2: number}} edge - 形の辺
         * @param {number} centerX - 多角形の中心の X 座標
         * @param {number} centerY - 多角形の中心の Y 座標
         * @returns {boolean} 狭ければ true
         */
        function isTouchingEdge(edge, centerX, centerY) {
            var x1 = edge.x1 - centerX;
            var y1 = edge.y1 - centerY;
            var x2 = edge.x2 - centerX;
            var y2 = edge.y2 - centerY;
            if (isCrossingPolygon(sides, x1, y1, x2, y2)) return true;
            if (margin <= EDGE_TOLERANCE) return false;
            /* 交わらない2つの線分は、どちらかの端で最も近づく / two segments that do not cross are closest at one of their ends */
            var limitSquare = (margin - EDGE_TOLERANCE) * (margin - EDGE_TOLERANCE);
            for (var i = 0; i < localPoints.length; i++) {
                var point = localPoints[i];
                var nextPoint = localPoints[(i + 1) % localPoints.length];
                if (measureSquaredDistance(point[0], point[1], x1, y1, x2, y2) < limitSquare) return true;
                if (measureSquaredDistance(x1, y1, point[0], point[1], nextPoint[0], nextPoint[1]) < limitSquare) return true;
                if (measureSquaredDistance(x2, y2, point[0], point[1], nextPoint[0], nextPoint[1]) < limitSquare) return true;
            }
            return false;
        }

        var fittingPolygons = [];
        for (var k = 0; k < polygons.length; k++) {
            if (isPolygonFitting(polygons[k].x + pointsCenter[0] + shiftX, polygons[k].y + pointsCenter[1] + shiftY)) fittingPolygons.push(polygons[k]);
        }
        return fittingPolygons;
    }

    /**
     * 点が形の内側にあるか判定する
     * @param {DotShape} shape - 形
     * @param {number} x - X 座標
     * @param {number} y - Y 座標
     * @returns {boolean} 内側なら true
     */
    function isPointInside(shape, x, y) {
        var isInside = false;
        for (var i = 0; i < shape.edges.length; i++) {
            var edge = shape.edges[i];
            if ((edge.y1 > y) !== (edge.y2 > y) && x < edge.x1 + (edge.x2 - edge.x1) * (y - edge.y1) / (edge.y2 - edge.y1)) isInside = !isInside;
        }
        return isInside;
    }

    /**
     * 点から線分までの最短距離の2乗を返す
     * @param {number} x - 点の X 座標
     * @param {number} y - 点の Y 座標
     * @param {number} x1 - 始点の X 座標
     * @param {number} y1 - 始点の Y 座標
     * @param {number} x2 - 終点の X 座標
     * @param {number} y2 - 終点の Y 座標
     * @returns {number} 距離の2乗
     */
    function measureSquaredDistance(x, y, x1, y1, x2, y2) {
        var dx = x2 - x1;
        var dy = y2 - y1;
        var position = ((x - x1) * dx + (y - y1) * dy) / (dx * dx + dy * dy);
        if (position < 0) position = 0;
        else if (position > 1) position = 1;
        var gapX = x - x1 - dx * position;
        var gapY = y - y1 - dy * position;
        return gapX * gapX + gapY * gapY;
    }

    /**
     * 線分が、中心が原点の凸多角形の内側を通るか（接するだけなら通らない）判定する
     * @param {Array<{x: number, y: number, distance: number}>} sides - 辺ごとの、外向きの向きと中心からの距離
     * @param {number} x1 - 始点の X 座標
     * @param {number} y1 - 始点の Y 座標
     * @param {number} x2 - 終点の X 座標
     * @param {number} y2 - 終点の Y 座標
     * @returns {boolean} 通れば true
     */
    function isCrossingPolygon(sides, x1, y1, x2, y2) {
        var start = 0;
        var end = 1;
        for (var i = 0; i < sides.length; i++) {
            /* 辺より内側に入る範囲に狭める / narrow to the part inside each side */
            var startDepth = sides[i].distance - EDGE_TOLERANCE - (x1 * sides[i].x + y1 * sides[i].y);
            var endDepth = sides[i].distance - EDGE_TOLERANCE - (x2 * sides[i].x + y2 * sides[i].y);
            if (startDepth <= 0 && endDepth <= 0) return false;
            if (startDepth < 0) start = Math.max(start, startDepth / (startDepth - endDepth));
            else if (endDepth < 0) end = Math.min(end, startDepth / (startDepth - endDepth));
            if (start >= end) return false;
        }
        return true;
    }

    /**
     * プレビューを描く
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {number} canvasWidth - 幅（px）
     * @param {number} canvasHeight - 高さ（px）
     * @param {DotShape} frameShape - オブジェクトの形（pt）
     * @param {Object} preview - computePreview() の結果
     * @param {Array<number>} color - 色
     * @param {Array<number>|null} chosenBackground - 背景色。なければ null
     * @param {{color: Array<number>, outline: Array<number>}} backdrop - プレビューの背景（PREVIEW_BACKDROPS の1つ）
     * @param {boolean} stopsAtMargin - 背景色を、オブジェクト全体ではなくマージンの内側だけに付けるなら true（透過部分を図形にするとき）
     * @returns {void}
     */
    function drawPreview(canvasGraphics, canvasWidth, canvasHeight, frameShape, preview, color, chosenBackground, backdrop, stopsAtMargin) {
        var scale = preview.scale;
        function toCanvasX(x) { return canvasWidth / 2 + x * scale; }
        function toCanvasY(y) { return canvasHeight / 2 - y * scale; }
        var paperColor = backdrop.color;
        var hasBackground = !!chosenBackground && !stopsAtMargin;
        var backgroundColor = chosenBackground || paperColor;
        var patternBrush = canvasGraphics.newBrush(canvasGraphics.BrushType.SOLID_COLOR, color);
        var getToneBrush = createToneBrushes(canvasGraphics, color);
        fillThumbnailRect(canvasGraphics, 0, 0, canvasWidth, canvasHeight, backgroundColor);
        /* 負のマージンでは柄が形の外にも出るので、背景色の範囲を先に決める / with a negative margin the art leaves the shape, so settle the background first */
        var goesOutside = preview.margin < 0;
        if (hasBackground && goesOutside) paintOutsideShape();
        if (preview.image) {
            var imageWidth = preview.imageSize[0] * scale;
            var imageHeight = preview.imageSize[1] * scale;
            canvasGraphics.drawImage(preview.image, (canvasWidth - imageWidth) / 2, (canvasHeight - imageHeight) / 2, imageWidth, imageHeight);
        }
        var isPathStarted;
        /* 輪と丸い端は、頂点の配列を作らずに描く / rings and round ends are drawn without building arrays of points */
        function addPathPoint(x, y) {
            if (isPathStarted) canvasGraphics.lineTo(toCanvasX(x), toCanvasY(y));
            else canvasGraphics.moveTo(toCanvasX(x), toCanvasY(y));
            isPathStarted = true;
        }

        for (var i = 0; i < preview.bands.length; i++) {
            var band = preview.bands[i];
            var corners = band.points || band;
            canvasGraphics.newPath();
            isPathStarted = false;
            if (band.radius) {
                traceRing(band, scale, addPathPoint);
            } else if (preview.hasRoundEnds) {
                traceRoundStrip(corners, addPathPoint);
            } else {
                var shiftX = band.points ? band.x : 0;
                var shiftY = band.points ? band.y : 0;
                var ratio = band.scale || 1;
                for (var j = 0; j < corners.length; j++) addPathPoint(corners[j][0] * ratio + shiftX, corners[j][1] * ratio + shiftY);
            }
            canvasGraphics.closePath();
            canvasGraphics.fillPath(getToneBrush(getShapeTone(corners)));
        }
        for (var k = 0; k < preview.dots.length; k++) {
            var radius = preview.dots[k].radius * scale;
            if (preview.symbolImage) {
                canvasGraphics.drawImage(preview.symbolImage, toCanvasX(preview.dots[k].x) - radius, toCanvasY(preview.dots[k].y) - radius, radius * 2, radius * 2);
                continue;
            }
            canvasGraphics.newPath();
            canvasGraphics.ellipsePath(toCanvasX(preview.dots[k].x) - radius, toCanvasY(preview.dots[k].y) - radius, radius * 2, radius * 2);
            canvasGraphics.fillPath(patternBrush);
        }

        if (preview.needsMask || stopsAtMargin) {
            /* 再描画のたびに計算しないよう控える / kept so that repainting does not recompute it */
            if (!preview.maskRows) preview.maskRows = findRows(preview.margin);
            paintOutside(preview.maskRows, goesOutside || stopsAtMargin ? paperColor : backgroundColor);
        }
        if (hasBackground && !goesOutside) paintOutsideShape();

        /* 形の外側をプレビューの背景に戻す / turn the outside of the shape back to the backdrop */
        function paintOutsideShape() {
            if (!preview.shapeRows) preview.shapeRows = findRows(0);
            paintOutside(preview.shapeRows, paperColor);
        }

        /* 縁から余白以上内側に入る範囲を、1行ごとに求める / the ranges inside the margin, for every row */
        function findRows(margin) {
            var rows = [];
            for (var row = 0; row < canvasHeight; row++) rows.push(findInsideRanges(frameShape, (canvasHeight / 2 - row - 0.5) / scale, margin));
            return rows;
        }

        /* ScriptUI には切り抜きがないので、範囲の外側を1行ずつ塗りつぶす / ScriptUI cannot clip, so paint over the outside row by row */
        function paintOutside(rows, outsideColor) {
            for (var row = 0; row < rows.length; row++) {
                var ranges = rows[row];
                var outsideStart = 0;
                for (var n = 0; n + 1 < ranges.length; n += 2) {
                    var outsideEnd = toCanvasX(ranges[n]);
                    if (outsideEnd > outsideStart) fillThumbnailRect(canvasGraphics, outsideStart, row, outsideEnd - outsideStart, 1, outsideColor);
                    outsideStart = Math.max(0, toCanvasX(ranges[n + 1]));
                }
                if (outsideStart < canvasWidth) fillThumbnailRect(canvasGraphics, outsideStart, row, canvasWidth - outsideStart, 1, outsideColor);
            }
        }

        var outlinePen = canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, backdrop.outline, 1);
        for (var m = 0; m < frameShape.edges.length; m++) {
            var edge = frameShape.edges[m];
            canvasGraphics.newPath();
            canvasGraphics.moveTo(toCanvasX(edge.x1), toCanvasY(edge.y1));
            canvasGraphics.lineTo(toCanvasX(edge.x2), toCanvasY(edge.y2));
            canvasGraphics.strokePath(outlinePen);
        }
    }

    /**
     * 水平な線のうち、形の縁から余白以上内側に入る範囲を、左から順に返す
     * @param {DotShape} shape - 形
     * @param {number} y - 線の Y 座標
     * @param {number} margin - 縁から空ける距離
     * @returns {Array<number>} X 座標（偶数個。0番目から1番目、2番目から3番目…が範囲の内側）
     */
    function findInsideRanges(shape, y, margin) {
        var crossings = [];
        var blockedRanges = [];
        for (var i = 0; i < shape.edges.length; i++) {
            var edge = shape.edges[i];
            if ((edge.y1 > y) !== (edge.y2 > y)) crossings.push(edge.x1 + (edge.x2 - edge.x1) * (y - edge.y1) / (edge.y2 - edge.y1));
            var blockedRange = margin !== 0 ? findNearRange(edge, y, Math.abs(margin)) : null;
            if (blockedRange) blockedRanges.push(blockedRange);
        }
        crossings.sort(function (a, b) { return a - b; });
        if (margin === 0) return crossings;
        if (margin < 0) {
            /* 外側へ広げるときは、縁の近くの範囲も足してつなぐ / moving outward adds the ranges near the edges */
            for (var n = 0; n + 1 < crossings.length; n += 2) blockedRanges.push([crossings[n], crossings[n + 1]]);
            return joinRanges(blockedRanges);
        }
        blockedRanges.sort(function (a, b) { return a[0] - b[0]; });
        var insideRanges = [];
        for (var j = 0; j + 1 < crossings.length; j += 2) {
            var start = crossings[j];
            var end = crossings[j + 1];
            for (var k = 0; k < blockedRanges.length && start < end; k++) {
                if (blockedRanges[k][1] <= start) continue;
                if (blockedRanges[k][0] >= end) break;
                if (blockedRanges[k][0] > start) insideRanges.push(start, blockedRanges[k][0]);
                start = blockedRanges[k][1];
            }
            if (start < end) insideRanges.push(start, end);
        }
        return insideRanges;
    }

    /**
     * 重なる範囲をつなぐ
     * @param {Array<Array<number>>} ranges - [左, 右] の一覧（並べ替える）
     * @returns {Array<number>} X 座標（findInsideRanges() と同じ形）
     */
    function joinRanges(ranges) {
        ranges.sort(function (a, b) { return a[0] - b[0]; });
        var joined = [];
        for (var i = 0; i < ranges.length; i++) {
            var last = joined.length - 1;
            if (last < 0 || ranges[i][0] > joined[last]) joined.push(ranges[i][0], ranges[i][1]);
            else if (ranges[i][1] > joined[last]) joined[last] = ranges[i][1];
        }
        return joined;
    }

    /**
     * 水平な線のうち、辺からの距離が distance 未満になる範囲を返す（両端の円と、辺を太らせた長方形を合わせたもの）
     * @param {{x1: number, y1: number, x2: number, y2: number}} edge - 辺
     * @param {number} y - 線の Y 座標
     * @param {number} distance - 距離
     * @returns {Array<number>|null} [左, 右]。なければ null
     */
    function findNearRange(edge, y, distance) {
        /* プレビューの1行ごと・辺ごとに呼ぶので、届かない辺を先に除く / called per row and edge, so rule out far edges first */
        if ((y >= edge.y1 + distance && y >= edge.y2 + distance) || (y <= edge.y1 - distance && y <= edge.y2 - distance)) return null;
        var left = Infinity;
        var right = -Infinity;
        var gapY = y - edge.y1;
        var halfWidth;
        if (gapY < distance && gapY > -distance) {
            halfWidth = Math.sqrt(distance * distance - gapY * gapY);
            left = edge.x1 - halfWidth;
            right = edge.x1 + halfWidth;
        }
        gapY = y - edge.y2;
        if (gapY < distance && gapY > -distance) {
            halfWidth = Math.sqrt(distance * distance - gapY * gapY);
            if (edge.x2 - halfWidth < left) left = edge.x2 - halfWidth;
            if (edge.x2 + halfWidth > right) right = edge.x2 + halfWidth;
        }
        /* 辺を両側へ distance だけずらした線との交点。残りの2辺は両端の円に含まれる
           Crossings with the edge shifted by distance to either side; the other two sides lie inside the end circles */
        var dx = edge.x2 - edge.x1;
        var dy = edge.y2 - edge.y1;
        if (dy !== 0) {
            var ratio = distance / Math.sqrt(dx * dx + dy * dy);
            for (var side = -1; side <= 1; side += 2) {
                var position = (y - edge.y1 - dx * ratio * side) / dy;
                if (position < 0 || position > 1) continue;
                var x = edge.x1 - dy * ratio * side + dx * position;
                if (x < left) left = x;
                if (x > right) right = x;
            }
        }
        return left < right ? [left, right] : null;
    }

    /**
     * 縁から余白を空けても、柄を入れる場所が残るか
     * @param {DotShape} shape - 形
     * @param {number} margin - 縁から空ける距離
     * @returns {boolean} 残れば true
     */
    function hasRoomInside(shape, margin) {
        var sampleCount = 201;
        for (var i = 0; i < sampleCount; i++) {
            if (findInsideRanges(shape, ((i + 0.5) / sampleCount - 0.5) * shape.height, margin).length > 0) return true;
        }
        return false;
    }

    /**
     * ドット以外の見本を模式的に描く。間隔・マスを一定の大きさに合わせ、市松模様・ギンガムチェック以外では大きさとの比率、すべてでカラーを反映する
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {number} offset - 見本の左上の位置（px）
     * @param {number} side - 見本の一辺（px）
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @param {{sizeRatio: number, color: Array<number>, backgroundColor: Array<number>, settings: Object}} basicStyle - 中心から中心までの距離に対する太さ・一辺・幅の比率と、色、背景色、FillSettings のうち sizeJitter・density・randomSeed
     * @returns {void}
     */
    function drawLineSample(canvasGraphics, offset, side, basicPattern, basicStyle) {
        fillThumbnailRect(canvasGraphics, offset, offset, side, side, basicStyle.backgroundColor);
        var getToneBrush = createToneBrushes(canvasGraphics, basicStyle.color);
        var pitch = side / 4;
        var shapeSize = pitch * Math.min(1, basicStyle.sizeRatio);
        var i, j;
        if (basicPattern.shape === "checker") {
            var squareSide = side / 6;
            for (i = 0; i < 6; i++) {
                for (j = i % 2; j < 6; j += 2) {
                    fillThumbnailRect(canvasGraphics, offset + j * squareSide, offset + i * squareSide, squareSide, squareSide, basicStyle.color);
                }
            }
            return;
        }
        var sampleSlope = basicPattern.shape === "line" ? getGradientSlope({ sizeGradient: basicStyle.settings.sizeGradient, marginPt: 0 }, { width: side, height: side }) : null;
        if (!isLinePattern(basicPattern) || isWavePattern(basicPattern) || basicPattern.shape === "honeycomb" || basicPattern.shape === "weave" || basicPattern.shape === "concentric" || isMotifPattern(basicPattern) || sampleSlope) {
            var isGingham = (basicPattern.shape === "gingham");
            /* ジグザグも、隣の線までの縦の距離を見本の4分の1にそろえる / keeps the vertical pitch of the zigzag at a quarter of the sample, too */
            var waveScale = basicPattern.shape === "zigzag" ? Math.SQRT1_2 : 1;
            var sampleSettings = basicStyle.settings;
            /* コンフェッティの見本は、太さと間隔の比率を反映しない（スライダーを動かす間、計算し続けないように）/ the confetti sample ignores the size-to-gap ratio, so that dragging the slider does not compute it over and over */
            var cacheKey = [side, basicPattern.shape === "confetti" ? "" : shapeSize, sampleSettings.sizeJitter, sampleSettings.density, sampleSettings.randomSeed, sampleSettings.sizeGradient].join(",");
            var cached = sampleShapeCache[basicPattern.key];
            if (!cached || cached.key !== cacheKey) {
                cached = { key: cacheKey, polygons: [] };
                var tiles;
                if (basicPattern.shape === "confetti") {
                    tiles = computeConfettiSample();
                } else if (sampleSlope) {
                    tiles = computeGradientLineBands(side, side, {
                        angle: basicPattern.baseAngle, size: shapeSize, pitch: pitch, phase: basicPattern.baseAngle % 90 === 0 ? 0.5 : 0, slope: sampleSlope
                    });
                } else if (basicPattern.shape === "honeycomb") {
                    tiles = computeHoneycombSample();
                } else if (basicPattern.shape === "concentric") {
                    tiles = flattenRings(computeRings(side, side, { size: shapeSize, pitch: pitch }), 1);
                } else if (basicPattern.shape === "weave") {
                    tiles = expandPlacedShapes(computeWeaveShapes(side, side, [{ angle: 0, size: shapeSize, pitch: pitch, phase: 0.5 }, { angle: 90, size: shapeSize, pitch: pitch, phase: 0.5 }]));
                } else if (isMotifPattern(basicPattern)) {
                    tiles = computeMotifSample();
                } else if (isWavePattern(basicPattern)) {
                    tiles = computeWaveBands(side, side, createWaveLayout(basicPattern, shapeSize * waveScale, pitch * waveScale, 0));
                } else {
                    tiles = expandPlacedShapes(varyPolygons(connectGinghamSquares(computePolygons(basicPattern, side, side, 0, isGingham ? side / 7 : shapeSize, pitch, pitch * getRowRatio(basicPattern))), basicPattern, basicStyle.settings, 0));
                }
                for (i = 0; i < tiles.length; i++) {
                    var clippedPoints = clipPolygonToSquare(tiles[i], side);
                    if (clippedPoints.length >= 3) cached.polygons.push({ points: clippedPoints, tone: getShapeTone(tiles[i]) });
                }
                sampleShapeCache[basicPattern.key] = cached;
            }
            for (i = 0; i < cached.polygons.length; i++) {
                var tilePoints = cached.polygons[i].points;
                canvasGraphics.newPath();
                canvasGraphics.moveTo(offset + side / 2 + tilePoints[0][0], offset + side / 2 - tilePoints[0][1]);
                for (j = 1; j < tilePoints.length; j++) canvasGraphics.lineTo(offset + side / 2 + tilePoints[j][0], offset + side / 2 - tilePoints[j][1]);
                canvasGraphics.closePath();
                canvasGraphics.fillPath(getToneBrush(cached.polygons[i].tone));
            }
            return;
        }

        /* くり返しが見えるように、線の間隔をほかの見本より狭くする / the lines are closer than in the other samples, so that the repeat can be seen */
        function computeMotifSample() {
            var sizeRatio = basicPattern.ignoresGap ? 1 : shapeSize / pitch;
            var unitMotif = createMotif(basicPattern, sizeRatio, 1);
            var motifPitch = side * Math.min(1 / 6, Math.max(1 / 15, 0.75 / Math.max(unitMotif.width, unitMotif.height)));
            if (basicPattern.ignoresGap) motifPitch = side / 4;
            var motif = finishMotif(createMotif(basicPattern, sizeRatio * motifPitch, motifPitch), sizeRatio * motifPitch, (1 - sizeRatio) * motifPitch, 1, 1);
            return coverAreaWithMotif(side, side, { angle: 0, size: sizeRatio * motifPitch, motif: motif, shift: [0, 0] }, false);
        }

        /* 六角形を、横に3つ並べる / three hexagons across the sample */
        function computeHoneycombSample() {
            var cellWidth = side / 3;
            var layouts = createHoneycombLayouts(shapeSize / pitch * cellWidth, cellWidth, cellWidth / Math.sqrt(3), 0, 0.25);
            var sampleBands = [];
            for (var n = 0; n < layouts.length; n++) sampleBands = sampleBands.concat(layouts[n].segment ? expandPlacedShapes(computeSegmentBands(side, side, layouts[n])) : computeWaveBands(side, side, layouts[n]));
            return sampleBands;
        }

        /* 1つずつ置くマスを、見本の4分の1にそろえる。［詳細］も同じ倍率にして、数の違いを見せる / the cell for each strip becomes a quarter of the sample; the detailed one uses the same scale, to show that it has more strips */
        function computeConfettiSample() {
            var sampleScale = pitch / getConfettiCellSide(CONFETTI_SAMPLE_RATIO, 1 - CONFETTI_SAMPLE_RATIO, false);
            var confettiSettings = { basicSizePt: CONFETTI_SAMPLE_RATIO * sampleScale, basicGapPt: (1 - CONFETTI_SAMPLE_RATIO) * sampleScale, marginPt: 0, sizeJitter: basicStyle.settings.sizeJitter, randomSeed: basicStyle.settings.randomSeed };
            return roundStripEnds(varyPolygons(computeConfetti({ width: side, height: side }, confettiSettings, 0, null, basicPattern.isDetailed === true), basicPattern, basicStyle.settings, 0), basicPattern, false);
        }
        if (basicPattern.baseAngle % 90 === 0) {
            var segmentLength = getOpenSegmentLength(shapeSize, pitch);
            for (i = 0; i < 4; i++) {
                var lineStart = offset + (i + 0.5) * pitch - shapeSize / 2;
                if (basicPattern.isOpen && segmentLength > 0) {
                    for (j = 0; j <= 4; j++) {
                        /* 見本の端にかかる線は、端で切る / cut the segments at the edges of the sample */
                        var segmentStart = Math.max(0, j * pitch - segmentLength / 2);
                        var visibleLength = Math.min(side, j * pitch + segmentLength / 2) - segmentStart;
                        fillThumbnailRect(canvasGraphics, offset + segmentStart, lineStart, visibleLength, shapeSize, basicStyle.color);
                        fillThumbnailRect(canvasGraphics, lineStart, offset + segmentStart, shapeSize, visibleLength, basicStyle.color);
                    }
                    continue;
                }
                if (basicPattern.baseAngle === 0) fillThumbnailRect(canvasGraphics, offset, lineStart, side, shapeSize, basicStyle.color);
                if (basicPattern.baseAngle !== 0 || basicPattern.shape === "gridLines") fillThumbnailRect(canvasGraphics, lineStart, offset, shapeSize, side, basicStyle.color);
            }
            return;
        }
        var isRising = (basicPattern.baseAngle > 0);
        for (i = 0; i <= 8; i++) {
            /* 斜線は x＋y（右上がり）か x−y（右下がり）が一定の帯 / a line is a band of constant x+y (rising) or x-y (falling) */
            var bandCenter = i * pitch * Math.SQRT2 - (isRising ? 0 : side);
            var halfBand = shapeSize * Math.SQRT1_2;
            var bandPoints = clipSquareToBand(side, isRising ? 1 : -1, bandCenter - halfBand, bandCenter + halfBand);
            if (bandPoints.length < 3) continue;
            canvasGraphics.newPath();
            canvasGraphics.moveTo(offset + bandPoints[0][0], offset + bandPoints[0][1]);
            for (j = 1; j < bandPoints.length; j++) canvasGraphics.lineTo(offset + bandPoints[j][0], offset + bandPoints[j][1]);
            canvasGraphics.closePath();
            canvasGraphics.fillPath(getToneBrush(1));
        }
    }

    /**
     * 正方形のうち、x＋ySign×y が下限〜上限の部分を多角形で返す（ScriptUI には切り抜きがないため）
     * @param {number} side - 正方形の一辺
     * @param {number} ySign - 1 か -1
     * @param {number} lowerLimit - 下限
     * @param {number} upperLimit - 上限
     * @returns {Array<Array<number>>} 多角形の頂点 [x, y]。重ならなければ空
     */
    function clipSquareToBand(side, ySign, lowerLimit, upperLimit) {
        var squarePoints = [[0, 0], [side, 0], [side, side], [0, side]];
        var pointsAboveLower = clipPolygon(squarePoints, function (point) { return point[0] + ySign * point[1] - lowerLimit; });
        return clipPolygon(pointsAboveLower, function (point) { return upperLimit - (point[0] + ySign * point[1]); });
    }

    /**
     * 多角形のうち、中心が原点の正方形に入る部分を返す
     * @param {Array<Array<number>>} points - 頂点の [x, y]
     * @param {number} side - 正方形の一辺
     * @returns {Array<Array<number>>} 頂点の [x, y]。重ならなければ空
     */
    function clipPolygonToSquare(points, side) {
        points = clipPolygon(points, function (point) { return side / 2 - point[0]; });
        points = clipPolygon(points, function (point) { return side / 2 + point[0]; });
        points = clipPolygon(points, function (point) { return side / 2 - point[1]; });
        return clipPolygon(points, function (point) { return side / 2 + point[1]; });
    }

    /**
     * 多角形を1本の直線で切り、内側だけを返す
     * @param {Array<Array<number>>} points - 頂点の [x, y]
     * @param {Function} getInsideDistance - 点から直線までの距離を返す関数（内側が正）
     * @returns {Array<Array<number>>} 頂点の [x, y]
     */
    function clipPolygon(points, getInsideDistance) {
        var clippedPoints = [];
        for (var i = 0; i < points.length; i++) {
            var currentPoint = points[i];
            var nextPoint = points[(i + 1) % points.length];
            var currentDistance = getInsideDistance(currentPoint);
            var nextDistance = getInsideDistance(nextPoint);
            if (currentDistance >= 0) clippedPoints.push(currentPoint);
            if ((currentDistance >= 0) !== (nextDistance >= 0)) {
                var ratio = currentDistance / (currentDistance - nextDistance);
                clippedPoints.push([currentPoint[0] + (nextPoint[0] - currentPoint[0]) * ratio, currentPoint[1] + (nextPoint[1] - currentPoint[1]) * ratio]);
            }
        }
        return clippedPoints;
    }

    // =========================================
    // 参照元 / Pattern sources
    // =========================================

    /**
     * @typedef {Object} PatternSource
     * @property {string} kind - "basic"・"symbols"（作業中のドキュメントのシンボル）・"library"・"openDocuments"（まだ読んでいない）・"document"
     * @property {string} key - 設定に保存するキー
     * @property {string} name - 一覧に出す名前
     * @property {boolean} startsGroup - 一覧でこの前に区切り線を入れるなら true
     * @property {boolean} [isClassic] - ［クラシック］の見出しの下に並べるなら true
     * @property {Array<string>|null} patterns - パターン名（基本パターンでは key。見本の空のマスは ""）。まだ読んでいなければ null
     * @property {number} [sampleCount] - 見本を出すパターンの数（基本パターンだけ。空のマスも含む）。これより後ろは［並べ方］［向き］［形］で選ぶ
     * @property {Array<string>} [samples] - 見本の画像のパス
     * @property {File} [libraryFile] - ライブラリのファイル
     * @property {Array<Array<number>>} [boxRatios] - シンボルの、長いほうの辺に対する [幅, 高さ] の割合
     * @property {Array<string>} [previews] - プレビュー用の画像のパス
     * @property {number} [documentIndex] - 開いているドキュメントの中での番号
     * @property {{key: string, paths: Object, size: Array<number>}} [rendered] - ［更新］で作ったプレビューの画像
     */

    /**
     * 参照元の一覧を作る（基本パターン、シンボル、付属のライブラリ、開いているドキュメント）
     * @returns {Array<PatternSource>} 参照元
     */
    function createPatternSources() {
        /* 見本に出さないものは、見本の番号がずれないように最後に置く / patterns without a sample go last, after all the samples */
        var basicKeys = [];
        var hiddenKeys = [];
        var japaneseKeys = [];
        for (var i = 0; i < BASIC_PATTERNS.length; i++) {
            if (BASIC_PATTERNS[i].category === "japanese") {
                japaneseKeys.push(BASIC_PATTERNS[i].key);
                continue;
            }
            /* 行の残りは、空のマスで埋める / fill the rest of the row with blank cells */
            while (BASIC_PATTERNS[i].startsRow && basicKeys.length % SAMPLE_COLUMNS !== 0) basicKeys.push("");
            (BASIC_PATTERNS[i].hidesSample ? hiddenKeys : basicKeys).push(BASIC_PATTERNS[i].key);
        }
        var patternSources = [
            { kind: "basic", key: "basic", name: getLabel("source.basic"), startsGroup: false, patterns: basicKeys.concat(hiddenKeys), sampleCount: basicKeys.length },
            { kind: "basic", key: "japanese", name: getLabel("source.japanese"), startsGroup: false, patterns: japaneseKeys, sampleCount: japaneseKeys.length }
        ];

        var libraryFiles = findLibraryFiles();
        /* 直下のライブラリより深い階層にあるものがクラシック。直下にライブラリがない旧バージョンでは、どれも該当しない */
        var topFolderPath = libraryFiles.length > 0 ? libraryFiles[0].parent.fullName + "/" : "";
        var startsGroup = true;
        var hasClassic = false;
        for (var j = 0; j < libraryFiles.length; j++) {
            if (!libraryFiles[j]) {
                startsGroup = true;
                continue;
            }
            var libraryName = getLibraryDisplayName(libraryFiles[j]);
            var isClassic = libraryFiles[j].parent.fullName.indexOf(topFolderPath) === 0;
            patternSources.push({
                kind: "library", key: "library:" + libraryName, name: libraryName,
                startsGroup: startsGroup && !(isClassic && hasClassic), isClassic: isClassic,
                patterns: null, libraryFile: libraryFiles[j]
            });
            if (isClassic) hasClassic = true;
            startsGroup = false;
        }
        /* ドキュメントの中のものを、最後にまとめる / what comes from documents goes together at the end */
        patternSources.push({ kind: "symbols", key: "symbols", name: getLabel("source.symbols"), startsGroup: true, patterns: null });
        patternSources.push({ kind: "openDocuments", key: "openDocuments", name: getLabel("source.openDocuments"), startsGroup: false, patterns: null });
        return patternSources;
    }

    /**
     * Illustrator 付属のパターンライブラリを探す（Illustrator と同じ言語のフォルダーを優先）
     * @returns {Array<File|null>} ライブラリのファイル（サブフォルダーの切れ目は null）。見つからなければ空
     */
    function findLibraryFiles() {
        var illustratorFolder = app.path;
        var presetsNames = ["Presets.localized", "Presets"];
        for (var i = 0; i < presetsNames.length; i++) {
            var presetsFolder = new Folder(illustratorFolder.fsName + "/" + presetsNames[i]);
            if (!presetsFolder.exists) continue;
            var languageFolders = [new Folder(presetsFolder.fsName + "/" + $.locale)].concat(presetsFolder.getFiles(function (entry) { return entry instanceof Folder; }));
            for (var j = 0; j < languageFolders.length; j++) {
                for (var k = 0; k < LIBRARY_SUBPATHS.length; k++) {
                    var libraryFolder = new Folder(languageFolders[j].fsName + "/" + LIBRARY_SUBPATHS[k]);
                    if (libraryFolder.exists) return collectLibraryFiles(libraryFolder, true);
                }
            }
        }
        return [];
    }

    /**
     * フォルダー内の .ai ファイルを名前順に集める。
     * サブフォルダーも探すときは、直下のファイルを先に、サブフォルダーの中身をあとに並べ（［パターン (クラシック)］が下になる）、
     * グループの切れ目に null を挟む
     * @param {Folder} libraryFolder - 探すフォルダー
     * @param {boolean} includesSubfolders - サブフォルダーも探すなら true
     * @returns {Array<File|null>} ライブラリのファイル（切れ目は null）
     */
    function collectLibraryFiles(libraryFolder, includesSubfolders) {
        var fileGroups = [];
        var ownFiles = [];
        var folderEntries = libraryFolder.getFiles();
        folderEntries.sort(compareByComposedName);
        for (var i = 0; i < folderEntries.length; i++) {
            var folderEntry = folderEntries[i];
            if (folderEntry instanceof Folder) {
                if (!includesSubfolders) continue;
                var subfolderFiles = collectLibraryFiles(folderEntry, true);
                if (subfolderFiles.length > 0) fileGroups.push(subfolderFiles);
            } else if (/\.ai$/i.test(folderEntry.name)) {
                ownFiles.push(folderEntry);
            }
        }
        if (ownFiles.length > 0) fileGroups.unshift(ownFiles);

        var libraryFiles = [];
        for (var j = 0; j < fileGroups.length; j++) {
            if (j > 0) libraryFiles.push(null);
            libraryFiles = libraryFiles.concat(fileGroups[j]);
        }
        return libraryFiles;
    }

    /**
     * ファイル・フォルダーの名前を、濁点・半濁点を合成して返す
     * @param {File|Folder} fileEntry - ファイルまたはフォルダー
     * @returns {string} 合成した名前
     */
    function getComposedName(fileEntry) {
        return composeKanaMarks(decodeURI(fileEntry.name));
    }

    /**
     * ファイル・フォルダーを、濁点・半濁点を合成した名前で比べる
     * （NFD のままだと「パ」が「ハ＋゜」になり、「ハッチング」より前に来てしまう）
     * @param {File|Folder} entryA - 比べるもの
     * @param {File|Folder} entryB - 比べるもの
     * @returns {number} 並び順（負・0・正）
     */
    function compareByComposedName(entryA, entryB) {
        var nameA = getComposedName(entryA);
        var nameB = getComposedName(entryB);
        return (nameA < nameB) ? -1 : ((nameA > nameB) ? 1 : 0);
    }

    /**
     * ライブラリのファイル名から拡張子を外した表示名を返す
     * @param {File} libraryFile - ライブラリのファイル
     * @returns {string} 表示名
     */
    function getLibraryDisplayName(libraryFile) {
        return getComposedName(libraryFile).replace(/\.ai$/i, "");
    }

    /* 濁点・半濁点を合成する前と後の仮名 / Kana before and after composing the voiced marks */
    var DAKUTEN_BASE_KANA    = "かきくけこさしすせそたちつてとはひふへほうカキクケコサシスセソタチツテトハヒフヘホウ";
    var DAKUTEN_KANA         = "がぎぐげござじずぜぞだぢづでどばびぶべぼゔガギグゲゴザジズゼゾダヂヅデドバビブベボヴ";
    var HANDAKUTEN_BASE_KANA = "はひふへほハヒフヘホ";
    var HANDAKUTEN_KANA      = "ぱぴぷぺぽパピプペポ";

    /**
     * 結合文字の濁点（U+3099）・半濁点（U+309A）を前の仮名と合成する。
     * Illustrator 付属のファイル名は NFD で、そのままでは一覧の文字が空白になる
     * @param {string} sourceText - 元の文字列
     * @returns {string} 合成した文字列
     */
    function composeKanaMarks(sourceText) {
        return sourceText.replace(/([\u3040-\u30ff])([\u3099\u309a])/g, function (matched, baseKana, combiningMark) {
            var isDakuten = (combiningMark === "\u3099");
            var markIndex = (isDakuten ? DAKUTEN_BASE_KANA : HANDAKUTEN_BASE_KANA).indexOf(baseKana);
            if (markIndex < 0) return matched;
            return (isDakuten ? DAKUTEN_KANA : HANDAKUTEN_KANA).charAt(markIndex);
        });
    }

    /**
     * キーが一致する参照元を返す
     * @param {Array<PatternSource>} patternSources - 参照元
     * @param {string} sourceKey - キー
     * @returns {PatternSource|null} 参照元。なければ null
     */
    function findSourceByKey(patternSources, sourceKey) {
        for (var i = 0; i < patternSources.length; i++) if (patternSources[i].key === sourceKey) return patternSources[i];
        return null;
    }

    /**
     * 参照元を読み込み、使える状態にした一覧を返す。
     * ライブラリは中身を書き込み、「開いているドキュメント」は実際のドキュメントに置き換える。失敗したら知らせて null
     * @param {Array<PatternSource>} patternSources - 参照元
     * @param {PatternSource} source - 読み込む参照元
     * @param {Folder} sampleFolder - ドキュメントの見本の画像を置くフォルダー
     * @returns {{sources: Array<PatternSource>, source: PatternSource}|null} 新しい一覧と、選ぶ参照元
     */
    function loadPatternSource(patternSources, source, sampleFolder) {
        if (source.kind === "library") {
            var libraryContent = readLibraryContent(source.libraryFile);
            if (!libraryContent) return null;
            source.patterns = libraryContent.patterns;
            source.samples = libraryContent.samples;
            source.previews = libraryContent.previews;
            return { sources: patternSources, source: source };
        }
        if (source.kind === "symbols") {
            if (app.activeDocument.symbols.length === 0) {
                alert(getLabel("alert.noSymbol"));
                return null;
            }
            var symbolListing = readSymbols(app.activeDocument, sampleFolder);
            if (!symbolListing) return null;
            if (symbolListing.patterns.length === 0) {
                alert(getLabel("alert.noSymbol"));
                return null;
            }
            source.patterns = symbolListing.patterns;
            source.samples = symbolListing.samples;
            source.boxRatios = symbolListing.boxRatios;
            return { sources: patternSources, source: source };
        }
        var listing = readPatterns(sampleFolder, "");
        if (!listing) return null;
        if (listing.length === 0) {
            alert(getLabel("alert.noPattern"));
            return null;
        }
        var newSources = [];
        for (var i = 0; i < patternSources.length; i++) if (patternSources[i] !== source) newSources.push(patternSources[i]);
        for (var j = 0; j < listing.length; j++) {
            newSources.push({
                kind: "document", key: "document:" + listing[j].name, name: listing[j].name, startsGroup: false,
                patterns: listing[j].patterns, samples: listing[j].samples, previews: listing[j].previews, documentIndex: listing[j].index
            });
        }
        return { sources: newSources, source: newSources[newSources.length - listing.length] };
    }

    /**
     * ライブラリのパターン名と見本を返す。一度読んだものはファイルに残し、次からはライブラリを開かない
     * （ライブラリが更新されたら読み直す）
     * @param {File} libraryFile - ライブラリのファイル
     * @returns {{patterns: Array<string>, samples: Array<string>}|null} 中身。失敗したら知らせて null
     */
    function readLibraryContent(libraryFile) {
        var cacheKey = getChecksum([libraryFile.fsName, libraryFile.modified.getTime(), SAMPLE_SIDE_PT, SAMPLE_RESOLUTION, PREVIEW_AREA_PT, PREVIEW_RESOLUTION, "transparent samples"].join("|"));
        var cacheFolder = new Folder(Folder.userData.fsName + "/" + SCRIPT_NAME + "/samples/" + cacheKey);
        var cacheFile = new File(cacheFolder.fsName + "/list.txt");
        var cachedContent = readCachedContent(cacheFile);
        if (cachedContent) return cachedContent;

        createFolderPath(cacheFolder);
        var listing = readPatterns(cacheFolder, libraryFile.fsName);
        if (!listing) return null;
        if (listing.length === 0) {
            alert(getLabel("alert.emptyLibrary"));
            return null;
        }
        var libraryContent = { patterns: listing[0].patterns, samples: listing[0].samples, previews: listing[0].previews };
        /* 見本を作れなかったときは残さず、次にもう一度試す / do not cache a listing whose samples failed */
        if (!listing[0].sampleError && cacheFile.open("w")) {
            cacheFile.write(serializeToSource(libraryContent));
            cacheFile.close();
        }
        return libraryContent;
    }

    /**
     * 残しておいたライブラリの中身を読む
     * @param {File} cacheFile - 一覧のファイル（serializeToSource() の結果。ASCII だけ）
     * @returns {{patterns: Array<string>, samples: Array<string>}|null} 中身。なければ、または見本が消えていれば null
     */
    function readCachedContent(cacheFile) {
        if (!cacheFile.exists || !cacheFile.open("r")) return null;
        var cachedText = cacheFile.read();
        cacheFile.close();
        var cachedContent = null;
        try {
            cachedContent = eval("(" + cachedText + ")");
        } catch (e) {
            return null; /* 書きかけのファイル。読み直す / a half-written file; read the library again */
        }
        if (!cachedContent || !cachedContent.patterns || !cachedContent.samples.length) return null;
        return new File(cachedContent.samples[0]).exists ? cachedContent : null;
    }

    /**
     * 文字列から、フォルダー名に使う短い値を作る
     * @param {string} text - 文字列
     * @returns {string} 16進の文字列
     */
    function getChecksum(text) {
        var first = 5381;
        var second = 52711;
        for (var i = 0; i < text.length; i++) {
            var code = text.charCodeAt(i);
            first = (first * 33 + code) % 4294967296;
            second = (second * 31 + code) % 4294967296;
        }
        return first.toString(16) + second.toString(16);
    }

    /**
     * 途中のフォルダーも含めて作る
     * @param {Folder} folder - 作るフォルダー
     * @returns {void}
     */
    function createFolderPath(folder) {
        if (folder.exists) return;
        createFolderPath(folder.parent);
        folder.create();
    }

    // =========================================
    // ダイアログ / Dialog
    // =========================================

    /**
     * プルダウンメニューに区切りの罫線を入れる。ScriptUI の "separator" は空白の行になるので、罫線の文字を並べた、選べない項目にする
     * @param {DropDownList} dropdown - プルダウンメニュー
     * @param {number} menuWidth - メニューの幅（px）
     * @returns {void}
     */
    function addMenuRule(dropdown, menuWidth) {
        var ruleCharacter = "\u2500";
        var characterWidth = dropdown.graphics.measureString(ruleCharacter, dropdown.graphics.font)[0];
        var ruleText = ruleCharacter;
        for (var ruleWidth = characterWidth * 2; ruleWidth <= menuWidth - MENU_RULE_INSET; ruleWidth += characterWidth) ruleText += ruleCharacter;
        dropdown.add("item", ruleText).enabled = false;
    }

    /**
     * プルダウンメニューにカラーを並べる。スウォッチのグループに入っているものは、罫線とグループ名の見出し（選べない項目）の下にまとめる
     * @param {DropDownList} dropdown - プルダウンメニュー
     * @param {Array<Object>} colorChoices - カラー（グループの順。groupIndex はグループの外なら 0）
     * @param {number} menuWidth - メニューの幅（px）
     * @returns {void}
     */
    function addColorItems(dropdown, colorChoices, menuWidth) {
        var groupIndex = 0;
        for (var i = 0; i < colorChoices.length; i++) {
            if (colorChoices[i].groupIndex !== groupIndex) {
                groupIndex = colorChoices[i].groupIndex;
                if (i > 0) addMenuRule(dropdown, menuWidth);
                if (colorChoices[i].groupName) dropdown.add("item", colorChoices[i].groupName).enabled = false;
            }
            var colorItem = dropdown.add("item", colorChoices[i].name);
            colorItem.colorChoice = colorChoices[i];
            colorItem.backgroundName = colorChoices[i].name;
        }
    }

    /**
     * プルダウンメニューで、カラーの項目を選ぶ（罫線と見出しがあるので、カラーの番号と項目の番号は一致しない）
     * @param {DropDownList} dropdown - プルダウンメニュー
     * @param {Object} colorChoice - 選ぶカラー
     * @returns {void}
     */
    function selectColorItem(dropdown, colorChoice) {
        for (var i = 0; i < dropdown.items.length; i++) {
            if (dropdown.items[i].colorChoice && dropdown.items[i].colorChoice === colorChoice) {
                dropdown.selection = i;
                return;
            }
        }
    }

    /**
     * パターンとオプションを選ぶダイアログを表示する。入力した値は settings に書き戻す
     * @param {Array<PatternSource>} patternSources - 参照元
     * @param {PatternSource} initialSource - 最初に選んでおく参照元（読み込み済みのもの）
     * @param {FillSettings} settings - 設定
     * @param {Array<Object>} colorChoices - 基本パターンに使えるカラー
     * @param {DotShape} frameShape - プレビューに使うオブジェクトの形
     * @returns {{result: number, source: PatternSource}} 1なら確定、RELOAD_RESULT なら source を読み込んで、
     *     RENDER_RESULT ならプレビューを作って開き直す、ほかはキャンセル
     */
    function showOptionsDialog(patternSources, initialSource, settings, colorChoices, frameShape) {
        var optionsDialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(optionsDialog);
        var currentSource = initialSource;
        var pendingSource = null;
        var loadedImage = { path: "", image: null };
        var rulerUnit = getUnitInfo();
        var defaultSettings = createDefaultSettings();
        var lengthUnit = " " + rulerUnit.label;

        /* 左にパターン、右に設定 / patterns on the left, settings on the right */
        var columnsGroup = optionsDialog.add("group");
        columnsGroup.orientation = "row";
        columnsGroup.alignChildren = ["left", "top"];
        columnsGroup.spacing = COLUMN_SPACING;
        var patternPanel = columnsGroup.add("panel", undefined, getLabel("panel.pattern"));
        setupPanel(patternPanel);
        var sourceRowGroup = patternPanel.add("group");
        /* 縦を "center" にすると、パネルが右の列に合わせて伸びたとき、余りが上にも付く（見本とプレビューの行も同じ）
           With "center", the spare height of the stretched panel would also go above the row */
        setupRow(sourceRowGroup, ["left", "top"], 6);
        sourceRowGroup.add("statictext", undefined, labelText("fieldLabel.source"));
        var sourceDropdown = sourceRowGroup.add("dropdownlist", undefined, []);
        sourceDropdown.preferredSize.width = SOURCE_LIST_WIDTH;
        sourceDropdown.helpTip = getLabel("tooltip.source");
        var patternCountGroup = sourceRowGroup.add("group");
        patternCountGroup.margins = [PATTERN_COUNT_INDENT, 0, 0, 0];
        var patternCountText = patternCountGroup.add("statictext", undefined, "");
        patternCountText.preferredSize.width = PATTERN_COUNT_WIDTH;
        for (var i = 0; i < patternSources.length; i++) {
            if (patternSources[i].startsGroup) addMenuRule(sourceDropdown, SOURCE_LIST_WIDTH);
            if (patternSources[i].startsGroup && patternSources[i].isClassic) sourceDropdown.add("item", getLabel("source.classic")).enabled = false;
            var sourceItem = sourceDropdown.add("item", patternSources[i].name);
            sourceItem.patternSource = patternSources[i];
            if (patternSources[i] === initialSource) sourceDropdown.selection = sourceItem;
        }
        var samplePicker = addSamplePicker(patternPanel, updateAvailability, function () { optionsDialog.close(1); }, settings.previewBackdrop, {
            canSwitch: function (patternIndex) { return getSampleGroup(patternIndex) !== ""; },
            switchNext: function (patternIndex) { return switchToNextVariant(patternIndex); }
        }, {
            compute: function (canvasSize) {
                var basicPattern = getSelectedPattern();
                if (!basicPattern) return computeSourcePreview(canvasSize);
                var preview = computeCachedPreview(basicPattern, readBasicInputs(), canvasSize);
                if (basicPattern.isSymbol) {
                    preview.symbolImage = loadPreviewImage(currentSource.samples[samplePicker.getSelectedIndex()]);
                    if (readNumber(angleInput.text, DEFAULT_ANGLE) % 360 !== 0) preview.statusKey = "previewNoTurn";
                }
                return preview;
            },
            render: function () {
                storeInputs();
                optionsDialog.close(RENDER_RESULT);
            },
            draw: function (canvasGraphics, canvasWidth, canvasHeight, preview) {
                drawPreview(canvasGraphics, canvasWidth, canvasHeight, frameShape, preview, toPreviewColor(getSelectedColor()),
                    getSelectedPattern() ? getBackgroundColor() : null, samplePicker.getBackdrop(), makesClearParts());
            }
        });

        var settingsColumn = columnsGroup.add("group");
        settingsColumn.orientation = "column";
        settingsColumn.alignChildren = ["fill", "top"];
        settingsColumn.spacing = WINDOW_SPACING;
        /* 左の列のほうが高いときは、［オプション］パネルを伸ばして下端をそろえる / stretch the Options panel to line up the bottoms */
        settingsColumn.alignment = ["left", "fill"];
        var basicPanel = settingsColumn.add("panel", undefined, getLabel("panel.basic"));
        setupPanel(basicPanel, SETTINGS_SPACING);
        var sizeInput = addSteppedField(basicPanel, {
            label: labelText("fieldLabel.basicSize"), labelWidth: FIELD_LABEL_WIDTH,
            text: formatLength(settings.basicSizePt), characters: FIELD_CHARACTERS, step: getLengthStep(rulerUnit), min: toLengthLimit(0.05), max: toLengthLimit(100), unit: lengthUnit,
            onStep: applySizeInput
        });
        sizeInput.helpTip = getLabel("tooltip.basicSize");
        /* 入力欄の下に、∧∨と左をそろえて置く。刻みは∧∨の5分の1（mm なら 0.1）/ below the field; it moves in a fifth of the stepper's step (0.1 for mm) */
        var needsSizeRedraw = false;
        var lastRedrawMs = 0;
        var lastPreview = null; /* computeCachedPreview() の前の結果 / the last result of computeCachedPreview() */
        var sizeSliderStep = getLengthStep(rulerUnit) / 5;
        var sizeSliderGroup = basicPanel.add("group");
        setupRow(sizeSliderGroup, "left", 6);
        sizeSliderGroup.margins = [FIELD_LABEL_WIDTH + 6, 0, 0, 0];
        var sizeSlider = sizeSliderGroup.add("slider", undefined, sizeSliderStep, sizeSliderStep, toLengthLimit(SIZE_SLIDER_MAX_MM));
        sizeSlider.preferredSize.width = COLOR_LIST_WIDTH;
        sizeSlider.helpTip = getLabel("tooltip.basicSize");
        syncSizeSlider();
        var gapInput = addSteppedField(basicPanel, {
            label: labelText("fieldLabel.basicGap"), labelWidth: FIELD_LABEL_WIDTH,
            text: formatLength(settings.basicGapPt), characters: FIELD_CHARACTERS, step: getLengthStep(rulerUnit), min: 0, max: toLengthLimit(200), unit: lengthUnit,
            onStep: syncGap
        });
        gapInput.helpTip = getLabel("tooltip.basicGap");
        var matchGroup = gapInput.parent.add("group");
        matchGroup.margins = [8, 0, 0, 0];
        matchGroup.alignment = ["left", "center"];
        /* 項目名は柄に合わせて変わるので、いちばん長いもので幅を決める / the label follows the pattern, so size it for the longest one */
        var matchCheckbox = matchGroup.add("checkbox", undefined, getLabel("checkbox.dotMatchesGap"));
        matchCheckbox.value = settings.matchesGap;
        matchCheckbox.helpTip = getLabel("tooltip.matchesGap");
        var gapYInput = addSteppedField(basicPanel, {
            label: labelText("fieldLabel.basicGapY"), labelWidth: FIELD_LABEL_WIDTH,
            text: formatLength(settings.linksPitch ? settings.basicGapPt : settings.basicGapYPt),
            characters: FIELD_CHARACTERS, step: getLengthStep(rulerUnit), min: 0, max: toLengthLimit(200), unit: lengthUnit,
            onStep: function () { samplePicker.redraw(); }
        });
        gapYInput.helpTip = getLabel("tooltip.basicGapY");
        var linkGroup = gapYInput.parent.add("group");
        linkGroup.margins = [8, 0, 0, 0];
        linkGroup.alignment = ["left", "center"];
        var linkCheckbox = linkGroup.add("checkbox", undefined, getLabel("checkbox.linksPitch"));
        linkCheckbox.value = settings.linksPitch;
        linkCheckbox.helpTip = getLabel("tooltip.linksPitch");
        var fitRowGroup = basicPanel.add("group");
        setupRow(fitRowGroup, "left", 6);
        var fitLabel = fitRowGroup.add("statictext", undefined, labelText("fieldLabel.edgeFit"));
        fitLabel.preferredSize.width = FIELD_LABEL_WIDTH;
        fitLabel.justify = "right";
        var fitRadios = [];
        for (var fitIndex = 0; fitIndex < EDGE_FITS.length; fitIndex++) {
            var fitRadio = fitRowGroup.add("radiobutton", undefined, getLabel("edgeFit." + EDGE_FITS[fitIndex]));
            fitRadio.helpTip = getLabel("tooltip.edgeFit");
            fitRadio.onClick = refreshDots;
            fitRadios.push(fitRadio);
        }
        selectEdgeFit(settings.edgeFit);
        /* ［両端のフィット］のラジオボタンと左をそろえる / line up with the radio buttons above */
        var removeRowGroup = basicPanel.add("group");
        setupRow(removeRowGroup, "left", 6);
        removeRowGroup.margins = [FIELD_LABEL_WIDTH + 6, 0, 0, 0];
        var fitCheckbox = removeRowGroup.add("checkbox", undefined, getLabel("checkbox.removesCutShapes"));
        fitCheckbox.value = !settings.keepsOverflow;
        fitCheckbox.helpTip = getLabel("tooltip.removesCutShapes");
        var colorRowGroup = basicPanel.add("group");
        setupRow(colorRowGroup, "left", 6);
        var colorLabel = colorRowGroup.add("statictext", undefined, labelText("fieldLabel.basicColor"));
        colorLabel.preferredSize.width = FIELD_LABEL_WIDTH;
        colorLabel.justify = "right";
        var colorDropdown = colorRowGroup.add("dropdownlist", undefined, []);
        colorDropdown.preferredSize.width = COLOR_LIST_WIDTH;
        colorDropdown.helpTip = getLabel("tooltip.basicColor");
        addColorItems(colorDropdown, colorChoices, COLOR_LIST_WIDTH);
        selectColorItem(colorDropdown, colorChoices[findColorIndex(colorChoices, settings.colorName)]);

        var backgroundRowGroup = basicPanel.add("group");
        setupRow(backgroundRowGroup, "left", 6);
        var backgroundLabel = backgroundRowGroup.add("statictext", undefined, labelText("fieldLabel.background"));
        backgroundLabel.preferredSize.width = FIELD_LABEL_WIDTH;
        backgroundLabel.justify = "right";
        var backgroundDropdown = backgroundRowGroup.add("dropdownlist", undefined, []);
        backgroundDropdown.preferredSize.width = COLOR_LIST_WIDTH;
        backgroundDropdown.helpTip = getLabel("tooltip.background");
        addBackgroundItem(getLabel("background.unchanged"), "");
        addBackgroundItem(getLabel("background.none"), NO_BACKGROUND);
        if (colorChoices.length > 0) addMenuRule(backgroundDropdown, COLOR_LIST_WIDTH);
        addColorItems(backgroundDropdown, colorChoices, COLOR_LIST_WIDTH);
        selectBackground(settings.backgroundName);
        /* ［背景色］のメニューと左をそろえる / line up with the Background menu above */
        var clearPartsRowGroup = basicPanel.add("group");
        setupRow(clearPartsRowGroup, "left", 6);
        clearPartsRowGroup.margins = [FIELD_LABEL_WIDTH + 6, 0, 0, 0];
        var clearPartsCheckbox = clearPartsRowGroup.add("checkbox", undefined, getLabel("checkbox.fillsClearParts"));
        clearPartsCheckbox.value = settings.fillsClearParts;
        clearPartsCheckbox.helpTip = getLabel("tooltip.fillsClearParts");

        var dotPanel = settingsColumn.add("panel", undefined, getLabel("panel.dots"));
        setupPanel(dotPanel, SETTINGS_SPACING);
        var layoutRowGroup = dotPanel.add("group");
        setupRow(layoutRowGroup, "left", 6);
        var layoutLabel = layoutRowGroup.add("statictext", undefined, labelText("fieldLabel.symbolLayout"));
        layoutLabel.preferredSize.width = FIELD_LABEL_WIDTH;
        layoutLabel.justify = "right";
        /* ドットの［並べ方］、斜線の［向き］、波線・方眼・ギンガムチェック・多角形の［形］は同じ場所に重ね、選んでいるパターンに合わせて切り替える / the Layout, Direction and Shape menus share one place and switch with the pattern */
        var layoutMenuGroup = layoutRowGroup.add("group");
        layoutMenuGroup.orientation = "stack";
        var layoutDropdown = layoutMenuGroup.add("dropdownlist", undefined, []);
        layoutDropdown.preferredSize.width = COLOR_LIST_WIDTH;
        layoutDropdown.helpTip = getLabel("tooltip.symbolLayout");
        for (var layoutIndex = 0; layoutIndex < BASIC_PATTERNS.length; layoutIndex++) {
            if (BASIC_PATTERNS[layoutIndex].shape !== "dot") continue;
            layoutDropdown.add("item", getLabel("symbolLayout." + BASIC_PATTERNS[layoutIndex].key)).layoutKey = BASIC_PATTERNS[layoutIndex].key;
        }
        selectSymbolLayout(settings.symbolLayout);
        var isSwitchingVariant = false; /* option＋クリックでメニューを切り替えている間だけ true / true only while Option-click changes a menu */
        var variantDropdowns = {
            line: addVariantMenu("line", "lineDirection.", getLabel("tooltip.lineDirection"), settings.lineKey),
            wave: addVariantMenu("wave", "basicPattern.", getLabel("tooltip.wave"), settings.waveKey),
            grid: addVariantMenu("grid", "basicPattern.", getLabel("tooltip.grid"), settings.gridKey),
            gingham: addVariantMenu("gingham", "basicPattern.", getLabel("tooltip.gingham"), settings.ginghamKey),
            confetti: addVariantMenu("confetti", "basicPattern.", getLabel("tooltip.confetti"), settings.confettiKey),
            polygon: addVariantMenu("polygon", "basicPattern.", getLabel("tooltip.polygon"), settings.polygonShapeKey)
        };
        var gradientRowGroup = dotPanel.add("group");
        setupRow(gradientRowGroup, "left", 6);
        var gradientLabel = gradientRowGroup.add("statictext", undefined, labelText("fieldLabel.sizeGradient"));
        gradientLabel.preferredSize.width = FIELD_LABEL_WIDTH;
        gradientLabel.justify = "right";
        var gradientDropdown = gradientRowGroup.add("dropdownlist", undefined, []);
        gradientDropdown.preferredSize.width = COLOR_LIST_WIDTH;
        gradientDropdown.helpTip = getLabel("tooltip.sizeGradient");
        for (var gradientIndex = 0; gradientIndex < SIZE_GRADIENTS.length; gradientIndex++) gradientDropdown.add("item", getLabel("sizeGradient." + SIZE_GRADIENTS[gradientIndex].key));
        gradientDropdown.selection = findGradientIndex(settings.sizeGradient);
        var jitterInput = addSteppedField(dotPanel, {
            label: labelText("fieldLabel.sizeJitter"), labelWidth: FIELD_LABEL_WIDTH,
            text: settings.sizeJitter + "%", characters: FIELD_CHARACTERS, step: 5, min: 0, max: MAX_SIZE_JITTER, unit: "%",
            onStep: refreshDots
        });
        jitterInput.helpTip = getLabel("tooltip.sizeJitter");
        var reshuffleGroup = jitterInput.parent.add("group");
        reshuffleGroup.margins = [8, 0, 0, 0];
        reshuffleGroup.alignment = ["left", "center"];
        var reshuffleButton = reshuffleGroup.add("button", undefined, getLabel("button.reshuffle"));
        reshuffleButton.helpTip = getLabel("tooltip.reshuffle");
        var densityInput = addSteppedField(dotPanel, {
            label: labelText("fieldLabel.density"), labelWidth: FIELD_LABEL_WIDTH,
            text: settings.density + "%", characters: FIELD_CHARACTERS, step: 5, min: 1, max: 100, unit: "%",
            onStep: refreshDots
        });
        densityInput.helpTip = getLabel("tooltip.density");

        var optionsPanel = settingsColumn.add("panel", undefined, getLabel("panel.options"));
        setupPanel(optionsPanel, SETTINGS_SPACING);
        optionsPanel.alignment = ["fill", "fill"];
        var scaleInput = addSteppedField(optionsPanel, {
            label: labelText("fieldLabel.scale"), labelWidth: FIELD_LABEL_WIDTH,
            text: settings.scale + "%", characters: FIELD_CHARACTERS, step: 1, min: 1, max: 1000, unit: "%",
            onStep: function () { samplePicker.redraw(); }
        });
        var scaleDropdown = addPresetMenu(scaleInput, SCALE_PRESETS, "%", "tooltip.scalePreset", function () { samplePicker.redraw(); });
        var angleInput = addSteppedField(optionsPanel, {
            label: labelText("fieldLabel.angle"), labelWidth: FIELD_LABEL_WIDTH,
            text: settings.angle + "°", characters: FIELD_CHARACTERS, step: 1, min: -360, max: 360, unit: "°",
            onStep: refreshDots
        });
        var angleDropdown = addPresetMenu(angleInput, ANGLE_PRESETS, "°", "tooltip.anglePreset", refreshDots);
        var marginInput = addSteppedField(optionsPanel, {
            label: labelText("fieldLabel.margin"), labelWidth: FIELD_LABEL_WIDTH,
            text: formatLength(settings.marginPt), characters: FIELD_CHARACTERS, step: getLengthStep(rulerUnit), min: toLengthLimit(-100), max: toLengthLimit(100), unit: lengthUnit,
            onStep: refreshDots
        });
        marginInput.helpTip = getLabel("tooltip.margin");
        var conversionRowGroup = optionsPanel.add("group");
        setupRow(conversionRowGroup, ["left", "top"], 6); /* "left" だけだと、パネルが伸びたときに上にアキができる / plain "left" leaves a space above when the panel is stretched */
        var conversionLabel = conversionRowGroup.add("statictext", undefined, labelText("fieldLabel.conversion"));
        conversionLabel.preferredSize.width = FIELD_LABEL_WIDTH;
        conversionLabel.justify = "right";
        /* どれか1つだけを選ぶ（同じ親に続けて置いたラジオボタンは排他になる）/ sibling radio buttons exclude each other */
        var noConversionRadio = conversionRowGroup.add("radiobutton", undefined, getLabel("conversion.none"));
        noConversionRadio.helpTip = getLabel("tooltip.keepsPattern");
        var expandRadio = conversionRowGroup.add("radiobutton", undefined, getLabel("conversion.expand"));
        expandRadio.helpTip = getLabel("tooltip.expandsPattern");
        var swatchRadio = conversionRowGroup.add("radiobutton", undefined, getLabel("conversion.swatch"));
        swatchRadio.helpTip = getLabel("tooltip.makesSwatch");
        /* 選んだ変換（"none"・"expand"・"swatch"）。スウォッチにできないパターンの間も "swatch" を覚えておき、できるパターンに戻ったら選び直す
           The chosen conversion; "swatch" is remembered while the selected pattern cannot become one */
        var chosenConversion = toConversion(settings.expandsPattern, settings.makesSwatch);

        var applyRowGroup = optionsPanel.add("group");
        setupRow(applyRowGroup, ["left", "top"], 6);
        var applyLabel = applyRowGroup.add("statictext", undefined, labelText("fieldLabel.applyTo"));
        applyLabel.preferredSize.width = FIELD_LABEL_WIDTH;
        applyLabel.justify = "right";
        var originalRadio = applyRowGroup.add("radiobutton", undefined, getLabel("applyTo.original"));
        var copyRadio = applyRowGroup.add("radiobutton", undefined, getLabel("applyTo.copy"));
        selectApplyTarget(settings.appliesToOriginal);
        originalRadio.helpTip = copyRadio.helpTip = getLabel("tooltip.applyTo");

        var buttonRow = addButtonRow(optionsDialog);
        var resetButton = buttonRow.leftGroup.add("button", undefined, getLabel("button.reset"));
        resetButton.helpTip = getLabel("tooltip.reset");
        buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });

        /**
         * mm で決めた上限・下限を、ルーラーの単位にする
         * @param {number} millimeters - 上限・下限（mm）
         * @returns {number} ルーラーの単位での値
         */
        function toLengthLimit(millimeters) {
            return ptToUnit(unitToPt(millimeters, UNITS[1]), rulerUnit);
        }

        /**
         * 長さを、ルーラーの単位の文字列にする
         * @param {number} lengthPt - 長さ（pt）
         * @returns {string} 「1 mm」など
         */
        function formatLength(lengthPt) {
            return formatSteppedValue(ptToUnit(lengthPt, rulerUnit), { unit: lengthUnit });
        }

        /**
         * 長さの入力欄に値を入れる
         * @param {EditText} numberInput - addSteppedField() で作った入力欄
         * @param {number} lengthPt - 長さ（pt）
         * @returns {void}
         */
        function writeLength(numberInput, lengthPt) {
            writeSteppedValue(numberInput, ptToUnit(lengthPt, rulerUnit), { unit: lengthUnit });
        }

        /**
         * 長さの入力欄の値を読む
         * @param {EditText} numberInput - addSteppedField() で作った入力欄
         * @param {number} defaultPt - 読めないときの値（pt）
         * @returns {number} 長さ（pt）
         */
        function readLength(numberInput, defaultPt) {
            return unitToPt(readNumber(numberInput.text, ptToUnit(defaultPt, rulerUnit)), rulerUnit);
        }

        /**
         * 両端の扱いを選ぶ
         * @param {string} edgeFit - EDGE_FITS の1つ
         * @returns {void}
         */
        function selectEdgeFit(edgeFit) {
            for (var i = 0; i < fitRadios.length; i++) fitRadios[i].value = (EDGE_FITS[i] === edgeFit);
        }

        /**
         * 選んでいる、両端の扱いを返す
         * @returns {string} EDGE_FITS の1つ
         */
        function getEdgeFit() {
            for (var i = 0; i < fitRadios.length; i++) if (fitRadios[i].value) return EDGE_FITS[i];
            return DEFAULT_EDGE_FIT;
        }

        /**
         * 背景色に、カラー以外の候補（［変更しない］［なし］）を1つ足す
         * @param {string} itemText - 表示する名前
         * @param {string} backgroundName - settings の backgroundName に入れる値
         * @returns {void}
         */
        function addBackgroundItem(itemText, backgroundName) {
            var backgroundItem = backgroundDropdown.add("item", itemText);
            backgroundItem.backgroundName = backgroundName;
            backgroundItem.colorChoice = null;
        }

        /**
         * 背景色を選ぶ。スウォッチがなければ［変更しない］にする
         * @param {string} backgroundName - settings の backgroundName
         * @returns {void}
         */
        function selectBackground(backgroundName) {
            backgroundDropdown.selection = 0;
            for (var i = 0; i < backgroundDropdown.items.length; i++) {
                if (backgroundDropdown.items[i].backgroundName === backgroundName) {
                    backgroundDropdown.selection = i;
                    return;
                }
            }
        }

        /**
         * ［並べ方］のメニューを選ぶ。なければ最初のもの。
         * selection に入れると onChange が呼ばれるので、変わるときだけ入れる
         * @param {string} symbolLayout - BASIC_PATTERNS のドットの key
         * @returns {void}
         */
        function selectSymbolLayout(symbolLayout) {
            var layoutItemIndex = 0;
            for (var i = 0; i < layoutDropdown.items.length; i++) if (layoutDropdown.items[i].layoutKey === symbolLayout) layoutItemIndex = i;
            if (!layoutDropdown.selection || layoutDropdown.selection.index !== layoutItemIndex) layoutDropdown.selection = layoutItemIndex;
        }

        /**
         * 選んでいるグラデーションを返す
         * @returns {string} SIZE_GRADIENTS の key
         */
        function getSizeGradient() {
            return SIZE_GRADIENTS[gradientDropdown.selection ? gradientDropdown.selection.index : 0].key;
        }

        /**
         * 基本パターンのドットを選んでいるか判定する（シンボルは含まない）
         * @returns {boolean} 選んでいれば true
         */
        function isBasicDotSelected() {
            return currentSource.kind === "basic" && getSelectedPattern().shape === "dot";
        }

        /**
         * ［並べ方］を変えたあとに、ドットでは同じ並べ方の見本を選び、シンボルでは並べ直す
         * @returns {void}
         */
        function applyLayoutChoice() {
            if (!isBasicDotSelected()) {
                refreshDots();
                return;
            }
            var patternIndex = findPatternIndex(currentSource, getSymbolLayout());
            /* 見本を選んでメニューが追従したとき / the menu has just followed the sample */
            if (patternIndex === samplePicker.getSelectedIndex()) return;
            samplePicker.selectPattern(patternIndex);
            updateAvailability();
        }

        /**
         * ［並べ方］で選んでいるものを返す
         * @returns {string} BASIC_PATTERNS のドットの key
         */
        function getSymbolLayout() {
            return layoutDropdown.selection ? layoutDropdown.selection.layoutKey : DEFAULT_SYMBOL_LAYOUT;
        }

        /**
         * 選んでいるものを、基本パターンの形で返す。斜線・波線・方眼・多角形の見本を選んでいるときは、［向き］［形］で選んだもの
         * @returns {Object|null} getBasicPattern() の結果
         */
        function getSelectedPattern() {
            return resolveVariant(getBasicPattern(currentSource, samplePicker.getSelectedIndex(), getSymbolLayout()));
        }

        /**
         * 1つの見本にまとめたパターン（斜線・波線・方眼・多角形）から選ぶメニューを追加する。選んでいるパターンがその中にあれば、それに合わせる
         * @param {string} groupName - BASIC_PATTERNS の group
         * @param {string} labelPrefix - 項目名の LABELS のキー（後ろに BASIC_PATTERNS の key を付ける）
         * @param {string} helpText - tooltip
         * @param {string} storedKey - 前回選んだもの（BASIC_PATTERNS の key）
         * @returns {DropDownList} メニュー
         */
        function addVariantMenu(groupName, labelPrefix, helpText, storedKey) {
            var variantDropdown = layoutMenuGroup.add("dropdownlist", undefined, []);
            variantDropdown.preferredSize.width = COLOR_LIST_WIDTH;
            variantDropdown.helpTip = helpText;
            var initialKey = findBasicPattern(settings.patternName).group === groupName ? settings.patternName : storedKey;
            for (var i = 0; i < BASIC_PATTERNS.length; i++) {
                if (BASIC_PATTERNS[i].group !== groupName) continue;
                var variantItem = variantDropdown.add("item", getLabel(labelPrefix + BASIC_PATTERNS[i].key));
                variantItem.variantKey = BASIC_PATTERNS[i].key;
                if (variantItem.variantKey === initialKey) variantDropdown.selection = variantItem;
            }
            if (!variantDropdown.selection) variantDropdown.selection = 0;
            return variantDropdown;
        }

        /**
         * 1つの見本にまとめたパターンなら、メニューで選んでいるものに置き換える
         * @param {Object|null} basicPattern - 基本パターン
         * @returns {Object|null} まとめていないものは、そのまま
         */
        function resolveVariant(basicPattern) {
            return basicPattern && basicPattern.group ? findBasicPattern(getVariantKey(basicPattern.group)) : basicPattern;
        }

        /**
         * ［向き］か［形］で選んでいるものを返す
         * @param {string} groupName - BASIC_PATTERNS の group
         * @returns {string} BASIC_PATTERNS の key
         */
        function getVariantKey(groupName) {
            return variantDropdowns[groupName].selection.variantKey;
        }

        /**
         * 見本にまとめたパターンの group を返す
         * @param {number} patternIndex - パターンの番号
         * @returns {string} まとめていないパターンと、基本パターン以外では空
         */
        function getSampleGroup(patternIndex) {
            var patternKey = currentSource.kind === "basic" ? currentSource.patterns[patternIndex] : "";
            return (patternKey && findBasicPattern(patternKey).group) || "";
        }

        /**
         * 見本にまとめたパターンを、メニューの次のものに切り替える（最後の次は最初）。描き直しは呼び出し側で行う
         * @param {number} patternIndex - パターンの番号（getSampleGroup() が空でないもの）
         * @returns {string} 切り替えたあとの名前
         */
        function switchToNextVariant(patternIndex) {
            var groupName = getSampleGroup(patternIndex);
            var variantDropdown = variantDropdowns[groupName];
            /* selection への代入で onChange が動いても、二重に描き直さない / avoids a second redraw if the assignment fires onChange */
            isSwitchingVariant = true;
            variantDropdown.selection = (variantDropdown.selection.index + 1) % variantDropdown.items.length;
            isSwitchingVariant = false;
            return getLabel("basicPattern." + getVariantKey(groupName));
        }

        /**
         * ［向き］か［形］を変えたあとに、見本の名前と絵を切り替える
         * @returns {void}
         */
        function applyVariantChoice() {
            if (isSwitchingVariant) return;
            samplePicker.renamePattern(samplePicker.getSelectedIndex(), getPatternDisplayName(getSelectedPattern().key));
            refreshDots();
        }

        /**
         * 適用先を選ぶ
         * @param {boolean} appliesToOriginal - 元のオブジェクトなら true
         * @returns {void}
         */
        function selectApplyTarget(appliesToOriginal) {
            originalRadio.value = appliesToOriginal;
            copyRadio.value = !appliesToOriginal;
        }

        /**
         * 設定の値を、変換の選択肢にする。以前の版で両方オンのまま保存した設定では、スウォッチを優先する
         * @param {boolean} expandsPattern - 通常のパスに変換するなら true
         * @param {boolean} makesSwatch - パターンスウォッチにするなら true
         * @returns {string} "none"・"expand"・"swatch" のどれか
         */
        function toConversion(expandsPattern, makesSwatch) {
            if (makesSwatch) return "swatch";
            return expandsPattern ? "expand" : "none";
        }

        /**
         * 変換の選択肢をクリックしたときの処理を作る
         * @param {string} conversion - "none"・"expand"・"swatch" のどれか
         * @returns {Function} onClick に入れる関数
         */
        function createConversionHandler(conversion) {
            return function () {
                chosenConversion = conversion;
                refreshDots();
            };
        }

        /**
         * 透過部分を図形にするか（基本パターンと和柄だけ。シンボルでは使わない）
         * @returns {boolean} 図形にするなら true
         */
        function makesClearParts() {
            return currentSource.kind === "basic" && clearPartsCheckbox.value;
        }

        /**
         * 選んでいる背景色を、見本とプレビュー用の色で返す
         * @returns {Array<number>|null} 色。［変更しない］［なし］では null。透過部分を図形にするときは、その図形の色
         */
        function getBackgroundColor() {
            var backgroundItem = backgroundDropdown.selection;
            if (backgroundItem && backgroundItem.colorChoice) return toPreviewColor(backgroundItem.colorChoice);
            return makesClearParts() ? lightenColor(toPreviewColor(getSelectedColor()), CLEAR_PART_TONE).slice(0, 3) : null;
        }

        /**
         * 入力欄の値を settings に書き戻す
         * @returns {void}
         */
        function storeInputs() {
            settings.sourceKey = currentSource.key;
            settings.patternName = currentSource.kind === "basic" ? getSelectedPattern().key : currentSource.patterns[samplePicker.getSelectedIndex()];
            settings.lineKey = getVariantKey("line");
            settings.waveKey = getVariantKey("wave");
            settings.gridKey = getVariantKey("grid");
            settings.ginghamKey = getVariantKey("gingham");
            settings.confettiKey = getVariantKey("confetti");
            settings.polygonShapeKey = getVariantKey("polygon");
            settings.basicSizePt = readLength(sizeInput, defaultSettings.basicSizePt);
            settings.basicGapPt = readLength(gapInput, defaultSettings.basicGapPt);
            settings.matchesGap = matchCheckbox.value;
            settings.linksPitch = linkCheckbox.value;
            settings.basicGapYPt = settings.linksPitch && !settings.matchesGap ? settings.basicGapPt : readLength(gapYInput, defaultSettings.basicGapPt);
            settings.sizeJitter = readNumber(jitterInput.text, DEFAULT_SIZE_JITTER);
            settings.sizeGradient = getSizeGradient();
            settings.density = readNumber(densityInput.text, DEFAULT_DENSITY);
            settings.symbolLayout = getSymbolLayout();
            settings.keepsOverflow = !fitCheckbox.value;
            settings.edgeFit = getEdgeFit();
            if (backgroundDropdown.selection) settings.backgroundName = backgroundDropdown.selection.backgroundName;
            settings.fillsClearParts = clearPartsCheckbox.value;
            if (colorDropdown.selection) settings.colorName = colorDropdown.selection.colorChoice.name;
            settings.scale = readNumber(scaleInput.text, DEFAULT_SCALE);
            settings.angle = readNumber(angleInput.text, DEFAULT_ANGLE);
            settings.marginPt = readLength(marginInput, defaultSettings.marginPt);
            settings.expandsPattern = (chosenConversion === "expand");
            settings.previewBackdrop = samplePicker.getBackdrop().key;
            settings.makesSwatch = (chosenConversion === "swatch");
            settings.appliesToOriginal = originalRadio.value;
        }

        /**
         * ライブラリ・ドキュメントの柄のプレビューを計算する。［更新］で作った画像が今の設定に合えばそれを、なければ、
         * 読み込んだときの画像に拡大・縮小率だけを反映して使う
         * @param {Array<number>} canvasSize - 描く範囲の [幅, 高さ]（px）
         * @returns {Object} computeImagePreview() の結果
         */
        function computeSourcePreview(canvasSize) {
            var patternName = currentSource.patterns[samplePicker.getSelectedIndex()];
            var scale = readNumber(scaleInput.text, DEFAULT_SCALE);
            var angle = readNumber(angleInput.text, DEFAULT_ANGLE);
            var marginPt = readLength(marginInput, defaultSettings.marginPt);
            var margin = marginPt;
            var preview;
            var rendered = currentSource.rendered;
            if (rendered && rendered.key === getRenderKey(patternName, scale, angle, marginPt)) {
                preview = computeImagePreview(frameShape, loadPreviewImage(rendered.paths[samplePicker.getBackdrop().key]), rendered.size, margin, canvasSize);
                if (preview.image) preview.statusKey = "previewExact";
                return preview;
            }
            preview = computeImagePreview(frameShape, loadPreviewImage(currentSource.previews[samplePicker.getSelectedIndex()]),
                [PREVIEW_AREA_PT[0] * scale / 100, PREVIEW_AREA_PT[1] * scale / 100], margin, canvasSize);
            preview.canRender = true;
            if (preview.image && angle !== 0) preview.statusKey = "previewNoAngle";
            return preview;
        }

        /**
         * プレビューの画像を読む（同じ画像は読み直さない）
         * @param {string} imagePath - 画像のパス
         * @returns {Image|null} 画像。なければ null
         */
        function loadPreviewImage(imagePath) {
            if (!imagePath) return null;
            if (loadedImage.path !== imagePath) {
                var imageFile = new File(imagePath);
                loadedImage = { path: imagePath, image: imageFile.exists ? ScriptUI.newImage(imageFile) : null };
            }
            return loadedImage.image;
        }

        /**
         * 選んでいるカラーを返す
         * @returns {{space: string, values: Array<number>}} カラー
         */
        function getSelectedColor() {
            return colorDropdown.selection ? colorDropdown.selection.colorChoice : { space: "RGB", values: [0, 0, 0] };
        }

        /**
         * 見本とプレビューのために、基本パターンの入力欄の今の値を読む
         * @returns {Object} FillSettings のうち、基本パターンで使う項目
         */
        function readBasicInputs() {
            return {
                basicSizePt: readLength(sizeInput, defaultSettings.basicSizePt),
                basicGapPt: readLength(gapInput, defaultSettings.basicGapPt),
                basicGapYPt: readLength(gapYInput, defaultSettings.basicGapPt),
                sizeJitter: readNumber(jitterInput.text, DEFAULT_SIZE_JITTER),
                sizeGradient: getSizeGradient(),
                density: readNumber(densityInput.text, DEFAULT_DENSITY),
                angle: readNumber(angleInput.text, DEFAULT_ANGLE),
                marginPt: readLength(marginInput, defaultSettings.marginPt),
                matchesGap: matchCheckbox.value, edgeFit: getEdgeFit(), keepsOverflow: !fitCheckbox.value, makesSwatch: chosenConversion === "swatch",
                randomSeed: settings.randomSeed
            };
        }

        /**
         * 見本の背景の色を返す。［背景色］でカラーを選んでいなければ、プレビューの背景に合わせる
         * @returns {Array<number>} 色
         */
        function getSampleBackground() {
            return getBackgroundColor() || samplePicker.getBackdrop().color;
        }

        /**
         * プレビューを計算する。カラーや背景だけを変えたときは、前の結果を使う
         * @param {Object} basicPattern - 基本パターン（シンボルは、毎回計算する）
         * @param {Object} inputs - readBasicInputs() の結果
         * @param {Array<number>} canvasSize - 描画先の幅と高さ（px）
         * @returns {Object} computePreview() の結果
         */
        function computeCachedPreview(basicPattern, inputs, canvasSize) {
            if (basicPattern.isSymbol) return computePreview(frameShape, basicPattern, inputs, canvasSize);
            var keyParts = [basicPattern.key, canvasSize[0], canvasSize[1]];
            for (var inputName in inputs) keyParts.push(inputName + "=" + inputs[inputName]);
            var cacheKey = keyParts.join(",");
            if (!lastPreview || lastPreview.key !== cacheKey) lastPreview = { key: cacheKey, preview: computePreview(frameShape, basicPattern, inputs, canvasSize) };
            return lastPreview.preview;
        }

        /**
         * 今の設定で基本パターンの見本を描く関数を返す
         * @param {Object} basicPattern - BASIC_PATTERNS の1つ
         * @returns {Function} 描く関数
         */
        function createBasicSampleDrawer(basicPattern) {
            return function (canvasGraphics, offset, side) {
                basicPattern = resolveVariant(basicPattern);
                var colorChoice = getSelectedColor();
                var sampleSettings = readBasicInputs();
                if (basicPattern.shape === "dot") {
                    drawDotSample(canvasGraphics, offset, side, createDotLayout(basicPattern, sampleSettings, 0), basicPattern, sampleSettings.sizeGradient, toPreviewColor(colorChoice), getSampleBackground());
                    return;
                }
                drawLineSample(canvasGraphics, offset, side, basicPattern, {
                    sizeRatio: sampleSettings.basicSizePt / getPitchX(sampleSettings),
                    color: toPreviewColor(colorChoice), backgroundColor: getSampleBackground(), settings: sampleSettings
                });
            };
        }

        /**
         * シンボルの見本を描く関数を返す
         * @param {string} imagePath - 画像のパス。なければ空
         * @returns {Function|string} 描く関数。画像がなければ空の文字列
         */
        function createSymbolSampleDrawer(imagePath) {
            var imageFile = imagePath ? new File(imagePath) : null;
            if (!imageFile || !imageFile.exists) return "";
            var symbolImage = ScriptUI.newImage(imageFile);
            return function (canvasGraphics, offset, side) {
                fillThumbnailRect(canvasGraphics, offset, offset, side, side, getSampleBackground());
                canvasGraphics.drawImage(symbolImage, offset + SYMBOL_SAMPLE_INSET, offset + SYMBOL_SAMPLE_INSET, side - SYMBOL_SAMPLE_INSET * 2, side - SYMBOL_SAMPLE_INSET * 2);
            };
        }

        /**
         * 直接入力した値が確定し、入力欄が値をそろえたあとに呼ぶ関数を足す
         * @param {EditText} numberInput - addSteppedField() で作った入力欄
         * @param {Function} onCommit - 呼ぶ関数
         * @returns {void}
         */
        function afterCommit(numberInput, onCommit) {
            var normalizeText = numberInput.onChange;
            numberInput.onChange = function () {
                normalizeText();
                onCommit();
            };
        }

        /**
         * 参照元とパターンの選択を除き、すべての設定を初期値に戻して見本を描き直す
         * @returns {void}
         */
        function resetInputs() {
            writeLength(sizeInput, defaultSettings.basicSizePt);
            syncSizeSlider();
            writeLength(gapInput, defaultSettings.basicGapPt);
            writeLength(gapYInput, defaultSettings.basicGapPt);
            matchCheckbox.value = DEFAULT_MATCHES_GAP;
            linkCheckbox.value = DEFAULT_LINKS_PITCH;
            selectColorItem(colorDropdown, colorChoices[findColorIndex(colorChoices, "")]);
            selectEdgeFit(DEFAULT_EDGE_FIT);
            selectBackground(DEFAULT_BACKGROUND_NAME);
            clearPartsCheckbox.value = DEFAULT_FILLS_CLEAR_PARTS;
            /* ドットの並べ方は、選んでいるパターンそのものなので変えない / for dots, the layout is the selected pattern itself */
            if (!isBasicDotSelected()) selectSymbolLayout(DEFAULT_SYMBOL_LAYOUT);
            gradientDropdown.selection = findGradientIndex(DEFAULT_SIZE_GRADIENT);
            writeSteppedValue(jitterInput, DEFAULT_SIZE_JITTER, { unit: "%" });
            writeSteppedValue(densityInput, DEFAULT_DENSITY, { unit: "%" });
            writeSteppedValue(scaleInput, DEFAULT_SCALE, { unit: "%" });
            writeSteppedValue(angleInput, DEFAULT_ANGLE, { unit: "°" });
            writeLength(marginInput, defaultSettings.marginPt);
            fitCheckbox.value = !DEFAULT_KEEPS_OVERFLOW;
            chosenConversion = toConversion(DEFAULT_EXPANDS_PATTERN, DEFAULT_MAKES_SWATCH);
            samplePicker.selectBackdrop(DEFAULT_PREVIEW_BACKDROP);
            selectApplyTarget(DEFAULT_APPLIES_TO_ORIGINAL);
            refreshDots();
        }

        /**
         * 直径・太さなどのスライダーを、入力欄の値に合わせる（範囲の外の値では端に寄せる）
         * @returns {void}
         */
        function syncSizeSlider() {
            var size = ptToUnit(readLength(sizeInput, defaultSettings.basicSizePt), rulerUnit);
            sizeSlider.value = clampSteppedValue(size, { min: sizeSlider.minvalue, max: sizeSlider.maxvalue });
        }

        /**
         * 直径・太さなどを入力欄で変えたあとに、スライダー・間隔・見本を合わせる
         * @returns {void}
         */
        function applySizeInput() {
            syncSizeSlider();
            syncGap();
        }

        /**
         * スライダーの値を刻みにそろえて入力欄に入れ、間隔と見本を合わせる。値が変わらなければ描き直さない。
         * 描き直しに時間がかかるときは、ドラッグ中は入力欄だけを変え、離したときに描き直す
         * @param {boolean} isDragging - ドラッグ中なら true
         * @returns {void}
         */
        function applySizeSlider(isDragging) {
            var size = Math.max(1, Math.round(sizeSlider.value / sizeSliderStep)) * sizeSliderStep;
            var previousText = sizeInput.text;
            writeSteppedValue(sizeInput, size, sizeInput.stepperGroup.stepOptions);
            if (sizeInput.text !== previousText) needsSizeRedraw = true;
            if (!needsSizeRedraw || (isDragging && lastRedrawMs > SLOW_REDRAW_MS)) return;
            needsSizeRedraw = false;
            var startTime = new Date().getTime();
            syncGap();
            lastRedrawMs = new Date().getTime() - startTime;
        }

        /**
         * 間隔を太さなどと同じにするときは両方の間隔を、［連動］がオンなら縦の間隔を横に合わせ、見本を描き直す
         * @returns {void}
         */
        function syncGap() {
            if (matchCheckbox.value) {
                var size = readLength(sizeInput, defaultSettings.basicSizePt);
                writeLength(gapInput, size);
                writeLength(gapYInput, size);
            } else if (linkCheckbox.value) {
                gapYInput.text = gapInput.text;
                gapYInput.lastValidText = gapInput.text;
            }
            samplePicker.redraw();
        }

        /* 入力欄の右に、よく使う値のメニューを付ける。∧∨と同じく、入力欄に隙間0で突き合わせる / a menu of common values, butted against the field like the stepper */
        function addPresetMenu(field, presets, unit, tooltipKey, onPick) {
            var presetDropdown = field.parent.add("dropdownlist", undefined, []);
            presetDropdown.preferredSize.width = PRESET_LIST_WIDTH;
            presetDropdown.helpTip = getLabel(tooltipKey);
            for (var i = 0; i < presets.length; i++) presetDropdown.add("item", presets[i] + unit);
            presetDropdown.onChange = function () {
                if (!presetDropdown.selection) return;
                var value = presets[presetDropdown.selection.index];
                presetDropdown.selection = null; /* 値は左の欄に出るので、メニューには残さない。同じ値もまた選べる / the field shows the value, and the same item can be chosen again */
                if (readNumber(field.text, NaN) === value) return;
                writeSteppedValue(field, value, { unit: unit });
                onPick();
            };
            return presetDropdown;
        }

        /**
         * ドットの設定・角度・両端のフィット・パターンスウォッチにするかを変えたあとに、使える項目と見本を更新する
         * @returns {void}
         */
        function refreshDots() {
            updateAvailability();
            samplePicker.redraw();
        }

        /**
         * 選んでいるパターンで使わない設定をディム表示にする
         * @returns {void}
         */
        function updateAvailability() {
            var basicPattern = getSelectedPattern();
            var isBasic = (basicPattern !== null); /* シンボルを含む / symbols included */
            var isSymbol = isBasic && basicPattern.isSymbol === true;
            var shapeName = isSymbol ? "symbol" : (isBasic ? basicPattern.shape : "");
            var isDot = isBasic && basicPattern.shape === "dot";
            var isLine = isBasic && isLinePattern(basicPattern);
            var isRandom = isDot && basicPattern.layout === "random";
            var canSwatch = isBasic && canMakeSwatch(basicPattern, readNumber(jitterInput.text, DEFAULT_SIZE_JITTER), getSizeGradient());
            var isSwatch = canSwatch && chosenConversion === "swatch";
            var isConfetti = isBasic && basicPattern.shape === "confetti";
            var isStraightLine = isBasic && basicPattern.shape === "line";
            var usesAngle = !isConfetti && !(isBasic && basicPattern.shape === "concentric") && (!isRandom || isSymbol);
            basicPanel.enabled = isBasic;
            basicPanel.text = getLabel(isSymbol ? "panel.symbol" : "panel.basic");
            var groupName = (isBasic && basicPattern.group) || ""; /* 見本を1つにまとめたパターンなら、その group / set for patterns that share a sample */
            /* 三項演算子を続けると、ExtendScript では正しく分岐しない / ExtendScript misreads chained conditional operators */
            var dotPanelKey = "dots";
            if (isSymbol) dotPanelKey = "symbolLayout";
            else if (groupName) dotPanelKey = groupName;
            else if (isStraightLine) dotPanelKey = "straightLine";
            dotPanel.text = getLabel("panel." + dotPanelKey);
            layoutLabel.text = labelText(groupName ? "fieldLabel." + groupName : "fieldLabel.symbolLayout");
            layoutDropdown.visible = !groupName;
            layoutRowGroup.enabled = !isStraightLine || groupName !== "";
            for (var menuGroup in variantDropdowns) variantDropdowns[menuGroup].visible = (menuGroup === groupName);
            if (isBasicDotSelected()) selectSymbolLayout(basicPattern.key);
            colorRowGroup.enabled = !isSymbol;
            sizeInput.fieldLabel.text = labelText("fieldLabel." + (isBasic ? shapeName + "Size" : "basicSize"));
            var usesGap = isBasic && !isSquarePattern(basicPattern) && !basicPattern.ignoresGap;
            setSteppedFieldEnabled(gapInput, !isBasic || (usesGap && !matchCheckbox.value));
            matchCheckbox.enabled = !isBasic || usesGap;
            if (usesGap) matchCheckbox.text = getLabel("checkbox." + shapeName + "MatchesGap");
            dotPanel.enabled = isDot || isStraightLine || groupName !== "";
            var isPolygon = (groupName === "polygon" && !isLine) || isConfetti; /* ゆらぎと密度の扱いは、コンフェッティも同じ / confetti takes size jitter and density in the same way */
            var sizeJitter = readNumber(jitterInput.text, DEFAULT_SIZE_JITTER);
            gradientRowGroup.enabled = (isDot && !isSymbol) || isStraightLine;
            setSteppedFieldEnabled(jitterInput, isDot || isPolygon);
            linkCheckbox.enabled = isDot && !matchCheckbox.value;
            setSteppedFieldEnabled(gapYInput, isDot && !linkCheckbox.value && !matchCheckbox.value);
            setSteppedFieldEnabled(densityInput, isRandom || isPolygon);
            reshuffleButton.enabled = isRandom || isConfetti || ((isDot || isPolygon) && sizeJitter > 0) || (isPolygon && readNumber(densityInput.text, DEFAULT_DENSITY) < 100);
            setSteppedFieldEnabled(scaleInput, !isBasic);
            scaleDropdown.enabled = !isBasic;
            setSteppedFieldEnabled(angleInput, usesAngle);
            angleDropdown.enabled = usesAngle;
            var angle = readNumber(angleInput.text, DEFAULT_ANGLE);
            var cutsShapes = isBasic && cutsShapesAtEdges(basicPattern, getEdgeFit(), angle);
            fitRowGroup.enabled = isBasic && canFitEdges(basicPattern, angle);
            fitCheckbox.enabled = isBasic && !isLine && !cutsShapes && !isSwatch;
            var isExpanded = (chosenConversion === "expand");
            noConversionRadio.value = !isExpanded && !isSwatch;
            expandRadio.value = isExpanded;
            swatchRadio.value = isSwatch;
            swatchRadio.enabled = canSwatch;
            var marginPt = readLength(marginInput, defaultSettings.marginPt);
            applyRowGroup.enabled = !isExpanded && !(marginPt < 0);
            /* 元のオブジェクトの塗りがパターンになるときは、背景色を付けるところがない / no room for a background when the fill itself becomes the pattern */
            backgroundRowGroup.enabled = makesClearParts() || !(isSwatch && originalRadio.value && marginPt === 0);
            clearPartsRowGroup.enabled = isBasic && !isSymbol;
            redrawSteppersIn(basicPanel);
            redrawSteppersIn(dotPanel);
        }

        /**
         * 選んだ参照元の見本を並べ、使わない設定をディム表示にする（前回のパターンがあれば選ぶ）
         * @returns {void}
         */
        function showCurrentSource() {
            var isBasic = (currentSource.kind === "basic");
            var isSymbol = (currentSource.kind === "symbols");
            var displayNames = [];
            var samples = [];
            var selectedIndex = 0;
            var blankCount = 0;
            for (var i = 0; i < currentSource.patterns.length; i++) {
                if (isBasic && !currentSource.patterns[i]) {
                    displayNames.push("");
                    samples.push("");
                    blankCount++;
                    continue;
                }
                if (currentSource.patterns[i] === settings.patternName) selectedIndex = i;
                displayNames.push(isBasic ? getPatternDisplayName(resolveVariant(findBasicPattern(currentSource.patterns[i])).key) : currentSource.patterns[i]);
                if (isBasic) samples.push(createBasicSampleDrawer(findBasicPattern(currentSource.patterns[i])));
                else samples.push(isSymbol ? createSymbolSampleDrawer(currentSource.samples[i]) : currentSource.samples[i]);
            }
            /* 1つの見本にまとめたパターンでは、その見本を選ぶ / a pattern of a group selects the sample they share */
            var storedGroup = isBasic ? findBasicPattern(settings.patternName).group : "";
            for (var j = 0; storedGroup && j < currentSource.sampleCount; j++) {
                if (currentSource.patterns[j] && findBasicPattern(currentSource.patterns[j]).group === storedGroup) selectedIndex = j;
            }
            var sampleCount = isBasic ? currentSource.sampleCount : currentSource.patterns.length;
            samplePicker.setPatterns(displayNames, samples, selectedIndex, sampleCount);
            patternCountText.text = getLabel("statusText.patternCount", { count: sampleCount - blankCount });
            updateAvailability();
        }

        sourceDropdown.onChange = function () {
            if (!sourceDropdown.selection || !sourceDropdown.selection.patternSource) return;
            var chosenSource = sourceDropdown.selection.patternSource;
            if (chosenSource === currentSource) return;
            storeInputs();
            if (!chosenSource.patterns) {
                /* モーダルのままドキュメントを開かず、いったん閉じて読み込んでから開き直す
                   Close, load and reopen instead of opening documents from inside a modal dialog */
                pendingSource = chosenSource;
                optionsDialog.close(RELOAD_RESULT);
                return;
            }
            currentSource = chosenSource;
            showCurrentSource();
        };
        colorDropdown.onChange = function () { samplePicker.redraw(); };
        layoutDropdown.onChange = applyLayoutChoice;
        gradientDropdown.onChange = refreshDots;
        for (var groupKey in variantDropdowns) variantDropdowns[groupKey].onChange = applyVariantChoice;
        backgroundDropdown.onChange = function () { samplePicker.redraw(); };
        afterCommit(sizeInput, applySizeInput);
        sizeSlider.onChanging = function () { applySizeSlider(true); };
        sizeSlider.onChange = function () {
            applySizeSlider(false);
            lastRedrawMs = 0; /* 次のドラッグでは測り直す / measure again on the next drag */
        };
        afterCommit(gapInput, syncGap);
        afterCommit(gapYInput, samplePicker.redraw);
        afterCommit(angleInput, refreshDots);
        afterCommit(scaleInput, samplePicker.redraw);
        afterCommit(jitterInput, refreshDots);
        afterCommit(densityInput, refreshDots);
        matchCheckbox.onClick = function () {
            updateAvailability();
            syncGap();
        };
        linkCheckbox.onClick = function () {
            updateAvailability();
            syncGap();
        };
        fitCheckbox.onClick = refreshDots;
        clearPartsCheckbox.onClick = refreshDots;
        noConversionRadio.onClick = createConversionHandler("none");
        expandRadio.onClick = createConversionHandler("expand");
        swatchRadio.onClick = createConversionHandler("swatch");
        originalRadio.onClick = refreshDots;
        copyRadio.onClick = refreshDots;
        afterCommit(marginInput, refreshDots);
        resetButton.onClick = resetInputs;
        reshuffleButton.onClick = function () {
            settings.randomSeed = createRandomSeed();
            samplePicker.redraw();
        };
        showCurrentSource();

        alignRightOnlyButtonRow(buttonRow);
        addVersionFooter(optionsDialog);
        prepareDialogWindow(optionsDialog, SCRIPT_NAME);
        var dialogResult = optionsDialog.show();
        if (dialogResult === 1) storeInputs();
        return { result: dialogResult, source: pendingSource || currentSource };
    }

    /**
     * パターンの見本を格子状に並べ、クリックで選ぶ欄を追加する（下に選んだパターンの名前を出す）。
     * 見えている分のマスだけを作り、スクロールすると中身を差し替える
     * @param {Panel} parent - 追加先
     * @param {Function} onSelect - 見本を選んだときに呼ぶ関数
     * @param {Function} onDoubleClick - 見本をダブルクリックしたときに呼ぶ関数
     * @param {string} backdropKey - 最初に選んでおくプレビューの背景（PREVIEW_BACKDROPS の key）
     * @param {{canSwitch: Function, switchNext: Function}} variants - option＋クリックで切り替えられる見本かを返す関数と、次のものに切り替えて名前を返す関数（どちらもパターンの番号を渡す）
     * @param {{compute: Function, draw: Function}} previewer - プレビューを計算する関数（描く範囲の [幅, 高さ] を渡す）と、その結果を描く関数
     * @returns {{setPatterns: Function, redraw: Function, selectPattern: Function, renamePattern: Function, selectBackdrop: Function, getBackdrop: Function, getSelectedIndex: Function}} 見本を入れ替える関数、描き直す関数、パターンを選ぶ関数、名前を変える関数、プレビューの背景を選ぶ関数・返す関数、選んでいる番号を返す関数
     */
    function addSamplePicker(parent, onSelect, onDoubleClick, backdropKey, variants, previewer) {
        var isDark = isDarkUI();
        var selectionColor = isDark ? [0.35, 0.62, 1, 1] : [0.08, 0.45, 0.9, 1];
        var frameColor = isDark ? [1, 1, 1, 0.25] : [0, 0, 0, 0.25];
        var emptyColor = isDark ? [1, 1, 1, 0.08] : [0, 0, 0, 0.06];
        var gridHeight = SAMPLE_CELL_SIZE * SAMPLE_ROWS + SAMPLE_CELL_SPACING * (SAMPLE_ROWS - 1);
        var patternNames = [];
        var sampleCount = 0; /* 見本を出す数。これより後ろのパターンは、selectPattern() でだけ選べる / patterns after these are chosen only through selectPattern() */
        var sampleImages = [];
        var sampleCells = [];
        var firstRow = 0;
        var selectedIndex = 0;

        var pickerRowGroup = parent.add("group");
        setupRow(pickerRowGroup, ["left", "top"], SAMPLE_CELL_SPACING);
        var gridGroup = pickerRowGroup.add("group");
        gridGroup.orientation = "column";
        gridGroup.spacing = SAMPLE_CELL_SPACING;
        /* 縦向きになるのは、作るときに縦長の大きさを渡したときだけ / it is vertical only when created with tall bounds */
        var sampleScrollbar = pickerRowGroup.add("scrollbar", [0, 0, SAMPLE_SCROLLBAR_WIDTH, gridHeight], 0, 0, 1);
        sampleScrollbar.preferredSize = [SAMPLE_SCROLLBAR_WIDTH, gridHeight];
        var preview = null;
        for (var rowIndex = 0; rowIndex < SAMPLE_ROWS; rowIndex++) {
            var cellRowGroup = gridGroup.add("group");
            cellRowGroup.spacing = SAMPLE_CELL_SPACING;
            for (var columnIndex = 0; columnIndex < SAMPLE_COLUMNS; columnIndex++) {
                sampleCells.push(addSampleCell(cellRowGroup, rowIndex * SAMPLE_COLUMNS + columnIndex));
            }
        }
        var nameText = parent.add("statictext", undefined, "", { truncate: "middle" });
        /* 見本の列とスクロールバーを合わせた幅にする / as wide as the sample columns plus their scrollbar */
        var previewSize = [(SAMPLE_CELL_SIZE + SAMPLE_CELL_SPACING) * SAMPLE_COLUMNS + SAMPLE_SCROLLBAR_WIDTH, PREVIEW_HEIGHT];
        var previewGroup = parent.add("group");
        previewGroup.alignment = "left";
        previewGroup.margins = [0, PREVIEW_TOP_MARGIN, 0, 0];
        var previewCanvas = addThumbnailCanvas(previewGroup, previewSize, function (canvasGraphics, canvasWidth, canvasHeight) {
            if (!preview) return;
            previewer.draw(canvasGraphics, canvasWidth, canvasHeight, preview);
            strokeThumbnailRect(canvasGraphics, 0, 0, canvasWidth, canvasHeight, frameColor);
        });
        /* 背景のラジオボタンと［更新］を1行に置き、状態の文言は長いので下の行にする / backdrop and Update share a row; the long status text goes below */
        var previewRowGroup = parent.add("group");
        setupRow(previewRowGroup, ["fill", "top"], 6);
        var backdropRowGroup = previewRowGroup.add("group");
        setupRow(backdropRowGroup, ["fill", "center"], 6);
        backdropRowGroup.add("statictext", undefined, labelText("fieldLabel.previewBackdrop"));
        var currentBackdrop = null;
        var backdropRadios = [];
        for (var backdropIndex = 0; backdropIndex < PREVIEW_BACKDROPS.length; backdropIndex++) addBackdropRadio(PREVIEW_BACKDROPS[backdropIndex]);
        selectBackdrop(backdropKey);
        var renderButton = previewRowGroup.add("button", undefined, getLabel("button.renderPreview"));
        renderButton.alignment = ["right", "center"];
        renderButton.preferredSize.width = 80;
        renderButton.helpTip = getLabel("tooltip.renderPreview");
        renderButton.onClick = function () { previewer.render(); };
        var previewText = parent.add("statictext", undefined, "");
        previewText.alignment = ["fill", "top"];

        /**
         * プレビューの背景を選ぶラジオボタンを1つ作る
         * @param {Object} backdrop - PREVIEW_BACKDROPS の1つ
         * @returns {void}
         */
        function addBackdropRadio(backdrop) {
            var backdropRadio = backdropRowGroup.add("radiobutton", undefined, getLabel("previewBackdrop." + backdrop.key));
            backdropRadio.helpTip = getLabel("tooltip.previewBackdrop");
            backdropRadio.onClick = function () {
                currentBackdrop = backdrop;
                redrawCells();
            };
            backdropRadios.push(backdropRadio);
        }

        /**
         * プレビューの背景を選んだ状態にする（描き直しはしない）。知らないキーなら白
         * @param {string} key - PREVIEW_BACKDROPS の key
         * @returns {void}
         */
        function selectBackdrop(key) {
            currentBackdrop = PREVIEW_BACKDROPS[0];
            for (var i = 0; i < PREVIEW_BACKDROPS.length; i++) {
                if (PREVIEW_BACKDROPS[i].key === key) currentBackdrop = PREVIEW_BACKDROPS[i];
            }
            for (var j = 0; j < backdropRadios.length; j++) backdropRadios[j].value = (PREVIEW_BACKDROPS[j] === currentBackdrop);
        }

        /**
         * プレビューを今の設定で計算し直して描く
         * @returns {void}
         */
        function updatePreview() {
            preview = previewer.compute(previewSize);
            /* オブジェクト全体が見えているときは、知らせることがないので空にする / nothing to say when the whole object is shown */
            previewText.text = preview.statusKey ? getLabel("statusText." + preview.statusKey) : "";
            renderButton.enabled = preview.canRender;
            redrawThumbnailCanvas(previewCanvas);
        }

        /**
         * 見本のあるマスか（行の残りの空のマスと、見本に出さないパターンでは false）
         * @param {number} patternIndex - パターンの番号
         * @returns {boolean} あれば true
         */
        function hasSample(patternIndex) {
            return patternIndex < sampleCount && patternNames[patternIndex] !== "";
        }

        /**
         * 見本のマスを1つ作る
         * @param {Group} rowGroup - 追加先の行
         * @param {number} cellIndex - 見えているマスの中での番号
         * @returns {Group} マス
         */
        function addSampleCell(rowGroup, cellIndex) {
            function getPatternIndex() { return firstRow * SAMPLE_COLUMNS + cellIndex; }
            var sampleCell = addThumbnailCanvas(rowGroup, [SAMPLE_CELL_SIZE, SAMPLE_CELL_SIZE], function (canvasGraphics, canvasWidth, canvasHeight) {
                var patternIndex = getPatternIndex();
                if (!hasSample(patternIndex)) return;
                var imageSide = canvasWidth - SAMPLE_CELL_INSET * 2;
                if (typeof sampleImages[patternIndex] === "function") {
                    sampleImages[patternIndex](canvasGraphics, SAMPLE_CELL_INSET, imageSide);
                } else if (sampleImages[patternIndex]) {
                    fillThumbnailRect(canvasGraphics, SAMPLE_CELL_INSET, SAMPLE_CELL_INSET, imageSide, imageSide, currentBackdrop.color);
                    canvasGraphics.drawImage(sampleImages[patternIndex], SAMPLE_CELL_INSET, SAMPLE_CELL_INSET, imageSide, imageSide);
                } else {
                    fillThumbnailRect(canvasGraphics, SAMPLE_CELL_INSET, SAMPLE_CELL_INSET, imageSide, imageSide, emptyColor);
                }
                strokeThumbnailRect(canvasGraphics, SAMPLE_CELL_INSET, SAMPLE_CELL_INSET, imageSide, imageSide, frameColor);
                if (patternIndex === selectedIndex) {
                    strokeThumbnailRect(canvasGraphics, 0, 0, canvasWidth, canvasHeight, selectionColor);
                    strokeThumbnailRect(canvasGraphics, 1, 1, canvasWidth - 2, canvasHeight - 2, selectionColor);
                }
            });
            sampleCell.addEventListener("mousedown", function (mouseEvent) {
                var patternIndex = getPatternIndex();
                if (!hasSample(patternIndex)) return;
                /* option＋クリックは、まとめた見本を次のものに切り替える。続けて押しても確定しない / Option-click switches a shared sample to its next pattern and never confirms */
                if ((mouseEvent.altKey || ScriptUI.environment.keyboardState.altKey) && variants.canSwitch(patternIndex)) {
                    patternNames[patternIndex] = variants.switchNext(patternIndex);
                    sampleCell.helpTip = getSampleTip(patternIndex);
                    selectPattern(patternIndex);
                    onSelect();
                    return;
                }
                /* ダブルクリックの2回目は、すでに選んだものを確定する / the second click of a double-click confirms the choice */
                if (mouseEvent.detail === 2 && patternIndex === selectedIndex) {
                    onDoubleClick();
                    return;
                }
                selectPattern(patternIndex);
                onSelect();
            });
            return sampleCell;
        }

        /**
         * パターンを選び、変わったマスだけを描き直す
         * @param {number} patternIndex - パターンの番号
         * @returns {void}
         */
        function selectPattern(patternIndex) {
            var previousCell = sampleCells[selectedIndex - firstRow * SAMPLE_COLUMNS];
            selectedIndex = patternIndex;
            var selectedCell = sampleCells[selectedIndex - firstRow * SAMPLE_COLUMNS];
            if (previousCell) redrawThumbnailCanvas(previousCell);
            if (selectedCell && selectedCell !== previousCell) redrawThumbnailCanvas(selectedCell);
            showSelectedName();
            updatePreview();
        }

        /**
         * 選んでいるパターンの名前を出す
         * @returns {void}
         */
        function showSelectedName() {
            nameText.text = labelValueText("fieldLabel.patternName", patternNames[selectedIndex]);
        }

        /**
         * 見本の tooltip を返す
         * @param {number} patternIndex - パターンの番号
         * @returns {string} 名前。切り替えられる見本では、操作の案内も付ける
         */
        function getSampleTip(patternIndex) {
            if (!hasSample(patternIndex)) return "";
            return variants.canSwitch(patternIndex) ? getLabel("tooltip.switchVariant", { name: patternNames[patternIndex] }) : patternNames[patternIndex];
        }

        /**
         * 見えているマスをすべて描き直す
         * @returns {void}
         */
        function redrawCells() {
            for (var i = 0; i < sampleCells.length; i++) {
                var patternIndex = firstRow * SAMPLE_COLUMNS + i;
                sampleCells[i].helpTip = getSampleTip(patternIndex);
                redrawThumbnailCanvas(sampleCells[i]);
            }
            updatePreview();
        }

        sampleScrollbar.onChanging = sampleScrollbar.onChange = function () {
            var scrolledRow = Math.round(sampleScrollbar.value);
            if (scrolledRow === firstRow) return;
            firstRow = scrolledRow;
            redrawCells();
        };

        return {
            /* 見本は、画像のパスか、描く関数（drawFn(graphics, 左上の位置, 一辺)）/ a sample is an image path or a drawing function */
            setPatterns: function (newNames, samples, newSelectedIndex, newSampleCount) {
                patternNames = newNames;
                sampleCount = newSampleCount;
                sampleImages = [];
                for (var i = 0; i < samples.length; i++) {
                    if (typeof samples[i] === "function") {
                        sampleImages.push(samples[i]);
                        continue;
                    }
                    var sampleFile = samples[i] ? new File(samples[i]) : null;
                    sampleImages.push(sampleFile && sampleFile.exists ? ScriptUI.newImage(sampleFile) : null);
                }
                selectedIndex = newSelectedIndex;
                var hiddenRowCount = Math.max(0, Math.ceil(sampleCount / SAMPLE_COLUMNS) - SAMPLE_ROWS);
                /* 選んでいるパターンが見える位置から始める / start where the selected pattern is visible */
                firstRow = Math.min(hiddenRowCount, Math.floor(selectedIndex / SAMPLE_COLUMNS));
                sampleScrollbar.minvalue = 0;
                sampleScrollbar.maxvalue = Math.max(1, hiddenRowCount);
                sampleScrollbar.stepdelta = 1;
                sampleScrollbar.jumpdelta = SAMPLE_ROWS;
                sampleScrollbar.value = firstRow;
                sampleScrollbar.enabled = hiddenRowCount > 0;
                showSelectedName();
                redrawCells();
            },
            redraw: redrawCells,
            selectPattern: selectPattern,
            renamePattern: function (patternIndex, newName) {
                patternNames[patternIndex] = newName;
                showSelectedName();
            },
            selectBackdrop: selectBackdrop,
            getBackdrop: function () { return currentBackdrop; },
            getSelectedIndex: function () { return selectedIndex; }
        };
    }

    /**
     * 単位付きの文字列から数値を読む
     * @param {string} text - 「100%」「3 mm」など
     * @param {number} defaultValue - 読めないときの値
     * @returns {number} 数値
     */
    function readNumber(text, defaultValue) {
        var parsedNumber = parseFloat(text);
        return isNaN(parsedNumber) ? defaultValue : parsedNumber;
    }

    // =========================================
    // 進捗 / Progress
    // =========================================

    /**
     * 進捗のパレットを出す
     * @returns {{update: Function, close: Function}} 文言を変える関数、閉じる関数
     */
    function createProgressWindow() {
        var progressWindow = new Window("palette", getLabel("dialog.title"));
        setupWindow(progressWindow, 8);
        var messageText = progressWindow.add("statictext", undefined, "");
        messageText.preferredSize.width = PROGRESS_WIDTH;
        progressWindow.show();
        return {
            update: function (message) {
                if (messageText.text === message) return;
                messageText.text = message;
                progressWindow.update();
            },
            close: function () { progressWindow.close(); }
        };
    }

    // =========================================
    // 見本の作成 / Making samples
    // =========================================

    /**
     * 値を、eval で元に戻せる ASCII だけのソースにする
     * @param {*} value - 値（配列・オブジェクト・文字列・数値・真偽）
     * @returns {string} ソース
     */
    function serializeToSource(value) {
        var quoteMark = String.fromCharCode(34);
        var backslash = String.fromCharCode(92);
        function toHex4(code) {
            var hexText = code.toString(16);
            while (hexText.length < 4) hexText = "0" + hexText;
            return hexText;
        }
        function quoteText(text) {
            var parts = [quoteMark];
            for (var i = 0; i < text.length; i++) {
                var code = text.charCodeAt(i);
                if (code < 32 || code > 126 || code === 34 || code === 92) parts.push(backslash + "u" + toHex4(code));
                else parts.push(text.charAt(i));
            }
            parts.push(quoteMark);
            return parts.join("");
        }
        function encodeValue(item) {
            if (item === null || item === undefined) return "null";
            var kind = typeof item;
            if (kind === "number") return isFinite(item) ? String(Math.round(item * 10000) / 10000) : "0";
            if (kind === "boolean") return item ? "true" : "false";
            if (kind === "string") return quoteText(item);
            var parts = [];
            if (item instanceof Array) {
                for (var i = 0; i < item.length; i++) parts.push(encodeValue(item[i]));
                return "[" + parts.join(",") + "]";
            }
            for (var key in item) {
                if (item.hasOwnProperty(key)) parts.push(quoteText(key) + ":" + encodeValue(item[key]));
            }
            return "{" + parts.join(",") + "}";
        }
        return encodeValue(value);
    }

    /**
     * パターンの一覧を読む（見本の画像も作る）
     * @param {Folder} sampleFolder - 見本の画像を置くフォルダー
     * @param {string} libraryPath - 読むライブラリのパス。空なら、開いているドキュメントを読む
     * @returns {Array<Object>|null} パターンのあるドキュメントの一覧（作業中のものが先頭）。失敗したら知らせて null
     */
    function readPatterns(sampleFolder, libraryPath) {
        var previousDocument = app.activeDocument;
        var previousInteraction = app.userInteractionLevel;
        var libraryDocument = null;
        var progress = createProgressWindow();
        progress.update(getLabel("progress.listing"));
        app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;
        try {
            var countBefore = app.documents.length;
            var documentsToRead = [];
            if (libraryPath) {
                documentsToRead.push(app.open(new File(libraryPath)));
                /* すでに開いていたライブラリは閉じない / leave the library open if it was already open */
                if (app.documents.length > countBefore) libraryDocument = documentsToRead[0];
            } else {
                for (var i = 0; i < app.documents.length; i++) documentsToRead.push(app.documents[i]);
            }
            var listing = [];
            var sampleCount = 0;
            for (var j = 0; j < documentsToRead.length; j++) {
                var entry = listPatternSwatches(documentsToRead[j], j);
                if (entry.patterns.length > 0) listing.push(entry);
            }
            for (var k = 0; k < listing.length; k++) {
                sampleCount += drawSamples(listing[k], k, sampleFolder, MAX_SAMPLE_COUNT - sampleCount);
                delete listing[k].colors;
                delete listing[k].colorSpace;
            }
            return listing;
        } catch (e) {
            alert(getLabel("alert.readFailed", { message: e.message }));
            return null;
        } finally {
            if (libraryDocument) libraryDocument.close(SaveOptions.DONOTSAVECHANGES);
            previousDocument.activate();
            app.userInteractionLevel = previousInteraction;
            progress.close();
        }
    }

    /**
     * ドキュメントのパターンスウォッチを集める
     * @param {Document} sourceDocument - ドキュメント
     * @param {number} documentIndex - 開いているドキュメントの中での番号
     * @returns {Object} 名前の一覧と、見本を作るためのカラー
     */
    function listPatternSwatches(sourceDocument, documentIndex) {
        var entry = {
            index: documentIndex, name: sourceDocument.name, patterns: [], samples: [], previews: [],
            colors: [], colorSpace: sourceDocument.documentColorSpace
        };
        for (var i = 0; i < sourceDocument.swatches.length; i++) {
            var swatch = sourceDocument.swatches[i];
            if (swatch.color.typename !== "PatternColor") continue;
            entry.patterns.push(swatch.name);
            entry.samples.push("");
            entry.previews.push("");
            entry.colors.push(swatch.color);
        }
        return entry;
    }

    /**
     * パターンの見本とプレビュー用の画像を、保存せずに閉じる新規ドキュメントで作り、パスを entry に入れる。
     * 作れなくても名前の一覧は使えるので、エラーは entry.sampleError に残すだけにする
     * @param {Object} entry - listPatternSwatches() の結果
     * @param {number} entryIndex - ファイル名に付ける番号
     * @param {Folder} sampleFolder - 画像を置くフォルダー
     * @param {number} countLimit - 作る数の上限
     * @returns {number} 作った数
     */
    function drawSamples(entry, entryIndex, sampleFolder, countLimit) {
        var drawCount = Math.min(entry.colors.length, countLimit);
        if (drawCount <= 0) return 0;
        var columns = 20;
        var pitch = SAMPLE_SIDE_PT + 10;
        var rows = Math.ceil(drawCount / columns);
        var sampleDocument = null;
        try {
            sampleDocument = app.documents.add(entry.colorSpace, columns * pitch, rows * pitch + PREVIEW_AREA_PT[1]);
            var artboardRect = sampleDocument.artboards[0].artboardRect;
            /* プレビューの背景が見えるように、見本もプレビューも透明な部分を残す / keep the gaps transparent so that the backdrop shows through */
            for (var i = 0; i < drawCount; i++) {
                var left = artboardRect[0] + (i % columns) * pitch;
                var top = artboardRect[1] - Math.floor(i / columns) * pitch;
                var sampleSquare = drawFilledRectangle(sampleDocument.layers[0], [left, top, left + SAMPLE_SIDE_PT, top - SAMPLE_SIDE_PT], entry.colors[i]);
                entry.samples[i] = captureArea(sampleDocument, sampleSquare.geometricBounds, sampleFolder.fsName + "/" + entryIndex + "-" + i + ".png", SAMPLE_RESOLUTION, true);
            }
            var previewTop = artboardRect[1] - rows * pitch;
            var previewRectangle = drawFilledRectangle(sampleDocument.layers[0],
                [artboardRect[0], previewTop, artboardRect[0] + PREVIEW_AREA_PT[0], previewTop - PREVIEW_AREA_PT[1]], entry.colors[0]);
            for (var j = 0; j < drawCount; j++) {
                previewRectangle.fillColor = entry.colors[j];
                entry.previews[j] = captureArea(sampleDocument, previewRectangle.geometricBounds, sampleFolder.fsName + "/p" + entryIndex + "-" + j + ".png", PREVIEW_RESOLUTION, true);
            }
        } catch (e) {
            entry.sampleError = e.message;
        }
        if (sampleDocument) sampleDocument.close(SaveOptions.DONOTSAVECHANGES);
        return drawCount;
    }

    /**
     * ドキュメントのシンボルを集め、見本の画像を、保存せずに閉じる新規ドキュメントで作る
     * @param {Document} targetDocument - 対象のドキュメント
     * @param {Folder} sampleFolder - 画像を置くフォルダー
     * @returns {{patterns: Array<string>, samples: Array<string>, boxRatios: Array<Array<number>>}|null} 名前、画像のパス、縦横の割合。読めなければ null
     */
    function readSymbols(targetDocument, sampleFolder) {
        var previousInteraction = app.userInteractionLevel;
        var wasSaved = targetDocument.saved;
        var listing = { patterns: [], samples: [], boxRatios: [] };
        var sampleDocument = null;
        var hasReadAll = false;
        var progress = createProgressWindow();
        progress.update(getLabel("progress.listing"));
        app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;
        try {
            var columns = 20;
            var pitch = SAMPLE_SIDE_PT + 10;
            var symbolCount = targetDocument.symbols.length;
            sampleDocument = app.documents.add(targetDocument.documentColorSpace, columns * pitch, Math.ceil(Math.min(symbolCount, MAX_SAMPLE_COUNT) / columns) * pitch);
            var copies = [];
            targetDocument.activate();
            withWorkLayer(targetDocument, function (workLayer, renewWorkLayer) {
                for (var i = 0; i < symbolCount; i++) {
                    var symbolName = readSymbolName(targetDocument, i);
                    if (!symbolName) continue;
                    retryWhileBusy(function (attempt) {
                        if (attempt > 1) workLayer = renewWorkLayer();
                        var symbol = targetDocument.symbols[i];
                        var instance = workLayer.symbolItems.add(symbol);
                        var size = measureItem(instance);
                        if (!(size.side > 0)) return;
                        if (copies.length < MAX_SAMPLE_COUNT) copies.push(instance.duplicate(sampleDocument.layers[0], ElementPlacement.PLACEATBEGINNING));
                        listing.patterns.push(symbolName);
                        listing.boxRatios.push([size.width / size.side, size.height / size.side]);
                        listing.samples.push("");
                    });
                }
            });
            hasReadAll = true;
            sampleDocument.activate();
            var artboardRect = sampleDocument.artboards[0].artboardRect;
            var cellBounds = [];
            /* まだ並べていないものが見本に写り込まないよう、すべて並べてから写す / arrange every copy first, or the ones still waiting would show up in the captures */
            for (var j = 0; j < copies.length; j++) {
                var left = artboardRect[0] + (j % columns) * pitch;
                var top = artboardRect[1] - Math.floor(j / columns) * pitch;
                var percentage = SAMPLE_SIDE_PT / measureItem(copies[j]).side * 100;
                copies[j].resize(percentage, percentage, true, true, true, true, percentage, Transformation.CENTER);
                centerItem(copies[j], [left + SAMPLE_SIDE_PT / 2, top - SAMPLE_SIDE_PT / 2]);
                cellBounds.push([left, top, left + SAMPLE_SIDE_PT, top - SAMPLE_SIDE_PT]);
            }
            for (var k = 0; k < copies.length; k++) {
                listing.samples[k] = captureArea(sampleDocument, cellBounds[k], sampleFolder.fsName + "/s" + k + ".png", SAMPLE_RESOLUTION, true);
            }
            return listing;
        } catch (e) {
            /* 名前と大きさがそろっていれば、見本がなくても使える / names and sizes are enough to go on without samples */
            if (hasReadAll) return listing;
            alert(getLabel("alert.readFailed", { message: e.message }));
            return null;
        } finally {
            if (sampleDocument) sampleDocument.close(SaveOptions.DONOTSAVECHANGES);
            targetDocument.activate();
            if (wasSaved) targetDocument.saved = true;
            app.userInteractionLevel = previousInteraction;
            progress.close();
        }
    }

    /**
     * オブジェクトの大きさを測る
     * @param {PageItem} item - オブジェクト
     * @returns {{width: number, height: number, side: number}} 幅、高さ、長いほうの辺（pt）
     */
    function measureItem(item) {
        var bounds = item.geometricBounds;
        var width = bounds[2] - bounds[0];
        var height = bounds[1] - bounds[3];
        return { width: width, height: height, side: Math.max(width, height) };
    }

    /**
     * オブジェクトの中心を、指定の位置に合わせる
     * @param {PageItem} item - オブジェクト
     * @param {Array<number>} center - 中心の [x, y]
     * @returns {void}
     */
    function centerItem(item, center) {
        var bounds = item.geometricBounds;
        item.translate(center[0] - (bounds[0] + bounds[2]) / 2, center[1] - (bounds[1] + bounds[3]) / 2);
    }

    /**
     * 塗りだけの長方形を描く
     * @param {Layer|GroupItem} container - 追加先
     * @param {Array<number>} bounds - [左, 上, 右, 下]
     * @param {Color} fillColor - 塗りのカラー
     * @returns {PathItem} 長方形
     */
    function drawFilledRectangle(container, bounds, fillColor) {
        return createItem(function () {
            return container.pathItems.rectangle(bounds[1], bounds[0], bounds[2] - bounds[0], bounds[1] - bounds[3]);
        }, function (rectangle) {
            rectangle.stroked = false;
            rectangle.filled = true;
            rectangle.fillColor = fillColor;
        });
    }

    /**
     * オブジェクトの範囲を PNG に書き出す
     * @param {Document} targetDocument - ドキュメント
     * @param {PageItem} item - 範囲にするオブジェクト
     * @param {string} imagePath - 書き出し先
     * @param {number} resolution - 解像度（ppi）
     * @returns {string} 書き出し先
     */
    function captureItem(targetDocument, item, imagePath, resolution) {
        return captureArea(targetDocument, item.geometricBounds, imagePath, resolution, false);
    }

    /**
     * ドキュメントの一部を PNG に書き出す
     * @param {Document} targetDocument - ドキュメント
     * @param {Array<number>} bounds - 範囲 [左, 上, 右, 下]
     * @param {string} imagePath - 書き出し先
     * @param {number} resolution - 解像度（ppi）
     * @param {boolean} isTransparent - 何もないところを透明にするなら true
     * @returns {string} 書き出し先
     */
    function captureArea(targetDocument, bounds, imagePath, resolution, isTransparent) {
        var captureOptions = new ImageCaptureOptions();
        captureOptions.resolution = resolution;
        captureOptions.antiAliasing = true;
        captureOptions.transparency = isTransparent;
        targetDocument.imageCapture(new File(imagePath), bounds, captureOptions);
        return imagePath;
    }

    // =========================================
    // カラー / Colors
    // =========================================

    /**
     * ドキュメントのスウォッチから、基本パターンに使えるもの（単色）を集める。1つもなければ黒を入れる
     * @param {Document} targetDocument - 対象のドキュメント
     * @returns {Array<{name: string, space: string, values: Array<number>, color: Color, groupIndex: number, groupName: string}>} カラー。space と values は見本とプレビュー用
     */
    function collectColorChoices(targetDocument) {
        var colorChoices = [];
        /* 0番は、グループの外のスウォッチが入るグループ（名前は空） / group 0 is the unnamed one that holds the ungrouped swatches */
        for (var i = 0; i < targetDocument.swatchGroups.length; i++) {
            var swatchGroup = targetDocument.swatchGroups[i];
            var groupSwatches = swatchGroup.getAllSwatches();
            for (var j = 0; j < groupSwatches.length; j++) {
                var swatch = groupSwatches[j];
                var approximateColor = describeColor(swatch.color);
                if (!approximateColor) continue;
                colorChoices.push({
                    name: swatch.name, space: approximateColor.space, values: approximateColor.values, color: swatch.color,
                    groupIndex: i, groupName: swatchGroup.name
                });
            }
        }
        if (colorChoices.length === 0) {
            var black = createNeutralColor(targetDocument, true);
            var blackValues = describeColor(black);
            colorChoices.push({ name: getLabel("fallbackName.black"), space: blackValues.space, values: blackValues.values, color: black, groupIndex: 0, groupName: "" });
        }
        return colorChoices;
    }

    /**
     * 見本とプレビューのために、カラーを CMYK か RGB の値にする
     * @param {Color} color - カラー
     * @returns {{space: string, values: Array<number>}|null} 値。単色でなければ（なし、パターン、グラデーション、レジストレーション）null
     */
    function describeColor(color) {
        if (color.typename === "CMYKColor") return { space: "CMYK", values: [color.cyan, color.magenta, color.yellow, color.black] };
        if (color.typename === "RGBColor") return { space: "RGB", values: [color.red, color.green, color.blue] };
        if (color.typename === "GrayColor") return { space: "CMYK", values: [0, 0, 0, color.gray] };
        if (color.typename === "LabColor") {
            return { space: "RGB", values: app.convertSampleColor(ImageColorSpace.LAB, [color.l, color.a, color.b], ImageColorSpace.RGB, ColorConvertPurpose.previewpurpose) };
        }
        if (color.typename !== "SpotColor") return null;
        var baseColor = null;
        try {
            if (color.spot.colorType !== ColorModel.REGISTRATION) baseColor = describeColor(color.spot.color);
        } catch (e) {
            return null; /* 特色のないドキュメントでは、レジストレーションの spot を読むとエラーになる / reading the spot of Registration fails in documents without spot colors */
        }
        if (!baseColor) return null;
        for (var i = 0; i < baseColor.values.length; i++) baseColor.values[i] = applyTint(baseColor.values[i], baseColor.space === "RGB", color.tint / 100);
        return baseColor;
    }

    /**
     * カラーの値を薄くする
     * @param {number} value - 値（RGB なら 0〜255、ほかは 0〜100）
     * @param {boolean} isRgb - RGB なら true
     * @param {number} toneRatio - 濃さ（1 でそのまま、0 で白）
     * @returns {number} 薄くした値
     */
    function applyTint(value, isRgb, toneRatio) {
        return isRgb ? 255 - (255 - value) * toneRatio : value * toneRatio;
    }

    /**
     * ギンガムチェックの薄いマスや織り目の糸に使うカラーを作る（グローバルカラーと特色は、スウォッチとのつながりを保って濃淡を変える）
     * @param {Color} color - もとのカラー
     * @param {number} tone - 濃さ（1 でそのまま、0 で白）
     * @returns {Color} 薄いカラー
     */
    function createLightColor(color, tone) {
        var lightColor;
        if (color.typename === "SpotColor") {
            lightColor = new SpotColor();
            lightColor.spot = color.spot;
            lightColor.tint = color.tint * tone;
        } else if (color.typename === "RGBColor") {
            lightColor = new RGBColor();
            lightColor.red = applyTint(color.red, true, tone);
            lightColor.green = applyTint(color.green, true, tone);
            lightColor.blue = applyTint(color.blue, true, tone);
        } else if (color.typename === "CMYKColor") {
            lightColor = new CMYKColor();
            lightColor.cyan = applyTint(color.cyan, false, tone);
            lightColor.magenta = applyTint(color.magenta, false, tone);
            lightColor.yellow = applyTint(color.yellow, false, tone);
            lightColor.black = applyTint(color.black, false, tone);
        } else {
            lightColor = new GrayColor();
            lightColor.gray = applyTint(color.gray, false, tone);
        }
        return lightColor;
    }

    /**
     * ドキュメントのカラーモードに合う黒か白を作る
     * @param {Document} targetDocument - 対象のドキュメント
     * @param {boolean} isBlack - 黒なら true、白なら false
     * @returns {Color} カラー
     */
    function createNeutralColor(targetDocument, isBlack) {
        var neutralColor;
        if (targetDocument.documentColorSpace === DocumentColorSpace.RGB) {
            neutralColor = new RGBColor();
            neutralColor.red = neutralColor.green = neutralColor.blue = isBlack ? 0 : 255;
            return neutralColor;
        }
        neutralColor = new CMYKColor();
        neutralColor.cyan = neutralColor.magenta = neutralColor.yellow = 0;
        neutralColor.black = isBlack ? 100 : 0;
        return neutralColor;
    }

    /**
     * 名前からカラーの番号を探す
     * @param {Array<Object>} colorChoices - 使えるカラー
     * @param {string} colorName - スウォッチ名
     * @returns {number} 番号。なければ最初の黒、黒もなければ 0
     */
    function findColorIndex(colorChoices, colorName) {
        var blackIndex = -1;
        for (var i = 0; i < colorChoices.length; i++) {
            if (colorName && colorChoices[i].name === colorName) return i;
            var valuesText = colorChoices[i].values.join(",");
            if (blackIndex < 0 && (valuesText === "0,0,0,100" || valuesText === "0,0,0")) blackIndex = i;
        }
        return Math.max(0, blackIndex);
    }

    // =========================================
    // 柄の作成 / Making the pattern art
    // =========================================
    /* 柄は一時レイヤーの上で組み立て、できあがってから対象のところへ移す
       The art is assembled on a temporary layer and then moved to its object */

    /**
     * ドットや多角形をまとめて描く。1つずつ作ると遅いので、PDF に書き出し、開いて複製する
     * @param {Layer} workLayer - 追加先の一時レイヤー
     * @param {Array<Object>} shapes - ドット {x, y, radius}、または多角形の頂点 [[x, y], …]（center が原点）
     * @param {Array<number>} center - ドキュメントでの中心の [x, y]
     * @param {Color} color - 塗りのカラー
     * @returns {GroupItem} 図形のグループ
     */
    function importShapes(workLayer, shapes, center, color) {
        var targetDocument = app.activeDocument;
        var pdfFile = new File(Folder.temp.fsName + "/" + SCRIPT_NAME + "-" + new Date().getTime() + ".pdf");
        var pdfDocument = null;
        var shapeGroup;
        var bounds = getShapesBounds(shapes);
        try {
            if (!writeShapesPdf(pdfFile, shapes, bounds)) throw new Error(getLabel("alert.writeFailed", { path: pdfFile.fsName }));
            pdfDocument = app.open(pdfFile);
            pdfDocument.selection = null;
            pdfDocument.layers[0].hasSelectedArtwork = true;
            app.executeMenuCommand("group");
            shapeGroup = pdfDocument.selection[0].duplicate(workLayer, ElementPlacement.PLACEATBEGINNING);
        } finally {
            if (pdfDocument) pdfDocument.close(SaveOptions.DONOTSAVECHANGES);
            pdfFile.remove();
            targetDocument.activate();
        }
        var groupBounds = shapeGroup.geometricBounds;
        shapeGroup.translate(center[0] + bounds.left - groupBounds[0], center[1] + bounds.bottom - groupBounds[1]);
        /* 選択に対して塗りの初期設定を変えると、グループの中まで一度に塗れる（スウォッチとのつながりも残る）
           Setting the default fill recolors the whole selection at once and keeps the link to the swatch */
        targetDocument.selection = [shapeGroup];
        targetDocument.defaultFillColor = color;
        targetDocument.selection = null;
        return shapeGroup;
    }

    /**
     * ドットや多角形の全体の範囲を求める
     * @param {Array<Object>} shapes - ドットか多角形
     * @returns {{left: number, top: number, right: number, bottom: number}} 範囲（getPointsBounds() と同じく、top が Y の最小、bottom が最大）
     */
    function getShapesBounds(shapes) {
        var corners = [];
        var curvedShapes = [];
        for (var i = 0; i < shapes.length; i++) {
            var shape = shapes[i];
            /* 端の丸い帯の範囲は、両端の円で決まる / the bounds of a rounded strip are those of its two end circles */
            var circles = shape.radius ? [shape] : shape.ends;
            if (!circles) {
                corners.push(shape);
                if (shape.isCurved) curvedShapes.push(shape);
                continue;
            }
            for (var j = 0; j < circles.length; j++) {
                corners.push([[circles[j].x - circles[j].radius, circles[j].y - circles[j].radius], [circles[j].x + circles[j].radius, circles[j].y + circles[j].radius]]);
            }
        }
        var bounds = getPointsBounds(corners);
        /* 曲線は、ハンドルが範囲の外に出るものだけを細かく調べる / only curves whose handles reach outside need a closer look */
        for (var k = 0; k < curvedShapes.length; k++) {
            if (isInsideBounds(listHandles(curvedShapes[k]))) continue;
            var flatBounds = getPointsBounds([flattenCurves(curvedShapes[k], 64)]);
            bounds.left = Math.min(bounds.left, flatBounds.left);
            bounds.right = Math.max(bounds.right, flatBounds.right);
            bounds.top = Math.min(bounds.top, flatBounds.top);
            bounds.bottom = Math.max(bounds.bottom, flatBounds.bottom);
        }
        return bounds;

        function listHandles(points) {
            var handles = [];
            for (var m = 0; m < points.length; m++) {
                if (points[m].left) handles.push(points[m].left);
                if (points[m].right) handles.push(points[m].right);
            }
            return handles;
        }

        function isInsideBounds(points) {
            for (var m = 0; m < points.length; m++) {
                if (points[m][0] < bounds.left || points[m][0] > bounds.right || points[m][1] < bounds.top || points[m][1] > bounds.bottom) return false;
            }
            return true;
        }
    }

    /**
     * ドットや多角形を通常のパスにした PDF を書き出す（カラーは仮の黒）
     * @param {File} pdfFile - 書き出し先
     * @param {Array<Object>} shapes - ドットか多角形（Y は上が正）
     * @param {Object} bounds - getShapesBounds() の結果
     * @returns {boolean} 書き出せたら true
     */
    function writeShapesPdf(pdfFile, shapes, bounds) {
        var padding = 1; /* 縁の図形がページで欠けないようにする余白（pt）/ keeps shapes at the edge inside the page */
        function format(value) { return value.toFixed(3); }
        function toPageX(x) { return x - bounds.left + padding; }
        function toPageY(y) { return y - bounds.top + padding; }

        /**
         * 円を描く演算子にする（塗りの演算子は付けない）
         * @param {{x: number, y: number, radius: number}} dot - ドット
         * @returns {string} PDF の演算子
         */
        function describeCircle(dot) {
            var centerX = toPageX(dot.x);
            var centerY = toPageY(dot.y);
            var radius = dot.radius;
            var handle = radius * CIRCLE_HANDLE_RATIO;
            var x = format(centerX), left = format(centerX - radius), right = format(centerX + radius);
            var y = format(centerY), bottom = format(centerY - radius), top = format(centerY + radius);
            var handleLeft = format(centerX - handle), handleRight = format(centerX + handle);
            var handleBottom = format(centerY - handle), handleTop = format(centerY + handle);
            return [right, y, "m", right, handleTop, handleRight, top, x, top, "c", handleLeft, top, left, handleTop, left, y, "c",
                left, handleBottom, handleLeft, bottom, x, bottom, "c", handleRight, bottom, right, handleBottom, right, y, "c h"].join(" ");
        }

        /**
         * 多角形を描く演算子にする
         * @param {Array<Array<number>>} points - 頂点の [x, y]
         * @returns {string} PDF の演算子
         */
        function describePolygon(points) {
            var parts = [];
            for (var i = 0; i < points.length; i++) parts.push(format(toPageX(points[i][0])), format(toPageY(points[i][1])), i === 0 ? "m" : "l");
            return parts.join(" ") + " h f";
        }

        /**
         * 曲線の図形を描く演算子にする
         * @param {Array<Array<number>>} points - 頂点の [x, y]。left・right がハンドル
         * @returns {string} PDF の演算子
         */
        function describeCurves(points) {
            var parts = [describePoint(points[0]), "m"];
            for (var i = 0; i < points.length; i++) {
                var nextPoint = points[(i + 1) % points.length];
                if (points[i].right && nextPoint.left) parts.push(describePoint(points[i].right), describePoint(nextPoint.left), describePoint(nextPoint), "c");
                else if (i < points.length - 1) parts.push(describePoint(nextPoint), "l");
            }
            return parts.join(" ") + " h f";
        }

        function describePoint(point) {
            return format(toPageX(point[0])) + " " + format(toPageY(point[1]));
        }

        var operators = ["0 0 0 1 k"];
        for (var j = 0; j < shapes.length; j++) {
            /* 輪は、外側と内側の円を重ねて、間だけを塗る / a ring is two circles with only the space between them filled */
            if (shapes[j].innerRadius) operators.push(describeCircle(shapes[j]) + " " + describeCircle({ x: shapes[j].x, y: shapes[j].y, radius: shapes[j].innerRadius }) + " f*");
            else if (shapes[j].radius) operators.push(describeCircle(shapes[j]) + " f");
            else operators.push(shapes[j].ends || shapes[j].isCurved ? describeCurves(shapes[j]) : describePolygon(shapes[j]));
        }
        var content = operators.join("\n");
        var pageSize = format(bounds.right - bounds.left + padding * 2) + " " + format(bounds.bottom - bounds.top + padding * 2);
        var pdfObjects = [
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 " + pageSize + "] /Resources << >> /Contents 4 0 R >>",
            "<< /Length " + content.length + " >>\nstream\n" + content + "\nendstream"
        ];
        var pdfText = "%PDF-1.4\n";
        var crossReference = "0000000000 65535 f \n";
        for (var k = 0; k < pdfObjects.length; k++) {
            crossReference += ("0000000000" + pdfText.length).slice(-10) + " 00000 n \n";
            pdfText += (k + 1) + " 0 obj\n" + pdfObjects[k] + "\nendobj\n";
        }
        var crossReferenceOffset = pdfText.length;
        pdfText += "xref\n0 " + (pdfObjects.length + 1) + "\n" + crossReference +
            "trailer\n<< /Size " + (pdfObjects.length + 1) + " /Root 1 0 R >>\nstartxref\n" + crossReferenceOffset + "\n%%EOF\n";
        pdfFile.encoding = "BINARY";
        if (!pdfFile.open("w")) return false;
        var isWritten = pdfFile.write(pdfText);
        return pdfFile.close() && isWritten;
    }

    /**
     * パスを、ハンドル（点の left・right）付きの点で作る
     * @param {PathItem} path - パス
     * @param {Array<Array<number>>} points - 頂点の [x, y]
     * @returns {void}
     */
    function setCurvedPath(path, points) {
        var anchors = [];
        for (var i = 0; i < points.length; i++) anchors.push([points[i][0], points[i][1]]);
        path.setEntirePath(anchors);
        for (var j = 0; j < points.length; j++) {
            if (points[j].left) path.pathPoints[j].leftDirection = points[j].left;
            if (points[j].right) path.pathPoints[j].rightDirection = points[j].right;
        }
    }

    /**
     * 同心円の柄を描く
     * @param {Layer} workLayer - 追加先の一時レイヤー
     * @param {{width: number, height: number}} area - 覆う範囲（pt）
     * @param {Array<number>} center - ドキュメントでの中心の [x, y]
     * @param {{size: number, pitch: number}} layout - computeRingLayout() の結果
     * @param {Color} color - カラー
     * @param {boolean} asPaths - 線の設定ではなく、塗りのパスで作るなら true
     * @returns {GroupItem} 円のグループ
     */
    function drawRings(workLayer, area, center, layout, color, asPaths) {
        var rings = computeRings(area.width, area.height, layout);
        if (rings.length > MAX_RING_COUNT) throw new Error(getLabel("alert.tooManyShapes", { count: rings.length, limit: MAX_RING_COUNT }));
        if (asPaths) return importShapes(workLayer, rings, center, color);
        var ringGroup = createItem(function () { return workLayer.groupItems.add(); });
        for (var i = 0; i < rings.length; i++) drawRing(i);
        return ringGroup;

        /* 中央の円は塗り、ほかは線で描く / the middle one is filled, the others are strokes */
        function drawRing(index) {
            var isDot = (index === 0);
            var radius = isDot ? layout.size / 2 : index * layout.pitch;
            createItem(function () { return ringGroup.pathItems.ellipse(center[1] + radius, center[0] - radius, radius * 2, radius * 2); }, function (path) {
                path.filled = isDot;
                path.stroked = !isDot;
                if (isDot) {
                    path.fillColor = color;
                    return;
                }
                path.strokeColor = color;
                path.strokeWidth = layout.size;
                path.strokeDashes = [];
            });
        }
    }

    /**
     * 波線・ジグザグの柄を描く。1本を作り、ずらして複製する
     * @param {Layer} workLayer - 追加先の一時レイヤー
     * @param {{width: number, height: number}} area - 覆う範囲（pt）
     * @param {Array<number>} center - ドキュメントでの中心の [x, y]
     * @param {WaveLayout} layout - computeWaveLayout() の結果
     * @param {Color} color - カラー
     * @param {boolean} asPaths - 線の設定ではなく、塗りのパスで作るなら true
     * @returns {GroupItem} 線のグループ
     */
    function drawWaves(workLayer, area, center, layout, color, asPaths) {
        var directionX = Math.cos(layout.angle * Math.PI / 180);
        var directionY = Math.sin(layout.angle * Math.PI / 180);
        var reach = getWaveReach(area.width, area.height, layout);
        var points = asPaths ? computeWaveOutline(layout, reach.endPosition, true) : computeCenterLine();
        var waveGroup = createItem(function () { return workLayer.groupItems.add(); });
        var firstAcross = (-reach.halfCount + layout.phase) * layout.pitch;

        /* 太さの中心を通る線 / the center line of the wave */
        function computeCenterLine() {
            var handle = layout.isZigzag ? 0 : layout.waveLength / 2 * WAVE_HANDLE_RATIO;
            var linePoints = [];
            for (var i = -reach.endPosition; i <= reach.endPosition; i++) {
                var point = getWavePoint(layout, i, 0);
                if (handle) {
                    point.left = [point[0] - handle, point[1]];
                    point.right = [point[0] + handle, point[1]];
                }
                linePoints.push(point);
            }
            return linePoints;
        }

        function toDocument(point) {
            var across = point[1] + firstAcross;
            return [center[0] + directionX * point[0] - directionY * across, center[1] + directionY * point[0] + directionX * across];
        }

        var placedPoints = [];
        for (var j = 0; j < points.length; j++) {
            var placedPoint = toDocument(points[j]);
            if (points[j].left) {
                placedPoint.left = toDocument(points[j].left);
                placedPoint.right = toDocument(points[j].right);
            }
            placedPoints.push(placedPoint);
        }
        var firstWave = createItem(function () { return waveGroup.pathItems.add(); }, function (path) {
            setCurvedPath(path, placedPoints);
            path.closed = asPaths;
            path.filled = asPaths;
            path.stroked = !asPaths;
            if (asPaths) {
                path.fillColor = color;
                return;
            }
            path.strokeColor = color;
            path.strokeWidth = layout.size;
            path.strokeCap = StrokeCap.BUTTENDCAP;
            path.strokeJoin = StrokeJoin.MITERENDJOIN;
            path.strokeMiterLimit = 10;
            path.strokeDashes = [];
        });
        for (var k = 1; k <= reach.halfCount * 2; k++) {
            createItem(function () { return firstWave.duplicate(waveGroup, ElementPlacement.PLACEATEND); }, function (path) {
                path.translate(-directionY * layout.pitch * k, directionX * layout.pitch * k);
            });
        }
        return waveGroup;
    }

    /**
     * 太さのグラデーションを付けた線を、塗りのパスで描く
     * @param {Layer} workLayer - 追加先の一時レイヤー
     * @param {Array<Array<Array<number>>>} bands - computeGradientLineBands() の結果
     * @param {Array<number>} center - ドキュメントでの中心の [x, y]
     * @param {Color} color - カラー
     * @returns {GroupItem} 線のグループ
     */
    function drawGradientLines(workLayer, bands, center, color) {
        var lineGroup = createItem(function () { return workLayer.groupItems.add(); });
        for (var i = 0; i < bands.length; i++) {
            createItem(function () { return lineGroup.pathItems.add(); }, function (linePath) {
                var points = [];
                for (var j = 0; j < bands[i].length; j++) points.push([center[0] + bands[i][j][0], center[1] + bands[i][j][1]]);
                linePath.setEntirePath(points);
                linePath.closed = true;
                linePath.stroked = false;
                linePath.filled = true;
                linePath.fillColor = color;
            });
        }
        return lineGroup;
    }

    /**
     * 線の柄を描く。線は中心から対称に置き、範囲を覆う長さにする。交点で切る方眼（segment のあるもの）は、破線にする
     * @param {Layer} workLayer - 追加先の一時レイヤー
     * @param {{width: number, height: number}} area - 覆う範囲（pt）
     * @param {Array<number>} center - ドキュメントでの中心の [x, y]
     * @param {number} angle - 線の向き（°）
     * @param {{size: number, pitch: number, phase: number}} lineLayout - computeLineLayout() の結果
     * @param {Color} color - カラー
     * @param {boolean} asPaths - 線の設定ではなく、塗りのパスで作るなら true
     * @returns {GroupItem} 線のグループ
     */
    function drawLines(workLayer, area, center, angle, lineLayout, color, asPaths) {
        var directionX = Math.cos(angle * Math.PI / 180);
        var directionY = Math.sin(angle * Math.PI / 180);
        var halfDiagonal = Math.sqrt(area.width * area.width + area.height * area.height) / 2;
        var halfCount = Math.ceil((halfDiagonal + lineLayout.size / 2) / lineLayout.pitch + lineLayout.phase);
        var halfLength = halfCount * lineLayout.pitch;
        var startAlong = -halfLength;
        var segment = lineLayout.segment;
        if (segment) {
            /* 線分の始まりから始め、線分の終わりで終える / start at the beginning of a segment and end at the end of one */
            var segmentCount = Math.ceil(halfDiagonal / segment.pitch) + 1;
            startAlong = (segment.phase - segmentCount) * segment.pitch - segment.length / 2;
            halfLength = (segment.phase + segmentCount) * segment.pitch + segment.length / 2;
        }
        var lineGroup = createItem(function () { return workLayer.groupItems.add(); });

        /**
         * 線の上の位置を、ドキュメントの座標にする
         * @param {number} along - 線の向きの位置
         * @param {number} across - 線と直角の向きの位置
         * @returns {Array<number>} [x, y]
         */
        function pointAt(along, across) {
            return [center[0] + directionX * along - directionY * across, center[1] + directionY * along + directionX * across];
        }

        /**
         * 1本分のパスの形と、塗り・線を設定する
         * @param {PathItem} linePath - パス
         * @param {number} across - 線と直角の向きの位置
         * @returns {void}
         */
        function setUpLine(linePath, across) {
            if (asPaths) {
                var halfSize = lineLayout.size / 2;
                linePath.setEntirePath([pointAt(-halfLength, across - halfSize), pointAt(halfLength, across - halfSize),
                    pointAt(halfLength, across + halfSize), pointAt(-halfLength, across + halfSize)]);
                linePath.closed = true;
                linePath.stroked = false;
                linePath.filled = true;
                linePath.fillColor = color;
            } else {
                linePath.setEntirePath([pointAt(startAlong, across), pointAt(halfLength, across)]);
                linePath.filled = false;
                linePath.stroked = true;
                linePath.strokeColor = color;
                linePath.strokeWidth = lineLayout.size;
                linePath.strokeCap = StrokeCap.BUTTENDCAP;
                linePath.strokeDashes = segment ? [segment.length, segment.pitch - segment.length] : [];
            }
        }

        for (var i = -halfCount; i <= halfCount; i++) {
            createItem(function () { return lineGroup.pathItems.add(); }, function (linePath) { setUpLine(linePath, (i + lineLayout.phase) * lineLayout.pitch); });
        }
        return lineGroup;
    }

    /**
     * パターンスウォッチのカラーを、対象のドキュメントで使えるようにする。ほかのドキュメントのものは、塗った長方形を複製して運ぶ
     * （color を直接入れると、スウォッチが登録されない。new PatternColor() で作ると何も描かれない）
     * @param {PatternSource} source - 参照元（ライブラリかドキュメント）
     * @param {string} patternName - パターン名
     * @param {Layer} workLayer - 一時レイヤー（対象のドキュメントのもの）
     * @returns {PatternColor} カラー
     */
    function bringPatternColor(source, patternName, workLayer) {
        var targetDocument = app.activeDocument;
        var countBefore = app.documents.length;
        var sourceDocument = source.kind === "library" ? app.open(source.libraryFile) : findOpenDocument(source);
        var isOpenedHere = app.documents.length > countBefore;
        try {
            var patternSwatch = null;
            for (var i = 0; sourceDocument && i < sourceDocument.swatches.length; i++) {
                if (sourceDocument.swatches[i].name === patternName) patternSwatch = sourceDocument.swatches[i];
            }
            if (!patternSwatch || patternSwatch.color.typename !== "PatternColor") throw new Error(getLabel("alert.sourceChanged"));
            if (sourceDocument === targetDocument) return patternSwatch.color;

            var wasSaved = sourceDocument.saved;
            var previousLayer = sourceDocument.activeLayer;
            sourceDocument.activate();
            var temporaryLayer = retryWhileBusy(function () { return sourceDocument.layers.add(); });
            try {
                var carrier = drawFilledRectangle(temporaryLayer, [0, 0, 10, -10], patternSwatch.color).duplicate(workLayer, ElementPlacement.PLACEATBEGINNING);
            } finally {
                removeItem(temporaryLayer);
                sourceDocument.activeLayer = previousLayer;
                if (wasSaved) sourceDocument.saved = true;
            }
            var carriedColor = carrier.fillColor;
            removeItem(carrier);
            return carriedColor;
        } finally {
            if (isOpenedHere) sourceDocument.close(SaveOptions.DONOTSAVECHANGES);
            targetDocument.activate();
        }
    }

    /**
     * 参照元のドキュメントを、開いているものから探す
     * @param {PatternSource} source - 参照元
     * @returns {Document|null} ドキュメント。閉じられていれば null
     */
    function findOpenDocument(source) {
        if (source.documentIndex < app.documents.length && app.documents[source.documentIndex].name === source.name) return app.documents[source.documentIndex];
        for (var i = 0; i < app.documents.length; i++) if (app.documents[i].name === source.name) return app.documents[i];
        return null;
    }

    /**
     * パターンで塗った長方形を作り、パターンだけを拡大・縮小、回転する
     * @param {Layer} workLayer - 追加先の一時レイヤー
     * @param {{width: number, height: number}} area - 大きさ（pt）
     * @param {Array<number>} center - ドキュメントでの中心の [x, y]
     * @param {PatternColor} patternColor - カラー
     * @param {FillSettings} settings - 設定
     * @returns {PathItem} 長方形
     */
    function drawPatternRectangle(workLayer, area, center, patternColor, settings) {
        var rectangle = drawFilledRectangle(workLayer,
            [center[0] - area.width / 2, center[1] + area.height / 2, center[0] + area.width / 2, center[1] - area.height / 2], patternColor);
        if (settings.scale !== 100) rectangle.resize(settings.scale, settings.scale, false, true, false, false, 100, Transformation.CENTER);
        if (settings.angle !== 0) rectangle.rotate(settings.angle, false, true, false, false, Transformation.CENTER);
        return rectangle;
    }

    /**
     * パターンの塗りを通常のパスにする（ExpandPattern.jsx と同じ方式）。
     * グループに 3D 回転（クラシック・前面 0/0/0）と［合流］の効果を掛け、アピアランスを分割する。
     * 3D 効果はグラデーションを画像にするので、その間だけラスタライズの解像度を EXPAND_RESOLUTION まで上げる
     * @param {Layer} workLayer - 一時レイヤー（中身は item だけ）
     * @param {PageItem} item - パターンで塗ったオブジェクト
     * @returns {PageItem} 拡張したもの
     */
    function expandPatternFill(workLayer, item) {
        var targetDocument = app.activeDocument;
        var expandGroup = createItem(function () { return workLayer.groupItems.add(); });
        moveItem(item, expandGroup, ElementPlacement.PLACEATBEGINNING);
        var previousResolution = targetDocument.rasterEffectSettings.resolution;
        if (previousResolution < EXPAND_RESOLUTION) setRasterResolution(targetDocument, EXPAND_RESOLUTION);
        try {
            /* 後から掛けた効果ほど下に並ぶので、3D を先に掛ける / effects applied later go below, so 3D comes first */
            expandGroup.applyEffect(buildFront3DEffect());
            expandGroup.applyEffect("<LiveEffect name='Adobe Pathfinder'><Dict data='I Command 8 B ConvertCustom 1 R Precision 10 B RemovePoints 1 '/></LiveEffect>");
            expandAppearance(expandGroup);
        } finally {
            if (previousResolution < EXPAND_RESOLUTION) setRasterResolution(targetDocument, previousResolution);
        }
        return gatherArt(workLayer);
    }

    /**
     * ドキュメントのラスタライズ効果の解像度を変える
     * @param {Document} targetDocument - ドキュメント
     * @param {number} resolution - 解像度（ppi）
     * @returns {void}
     */
    function setRasterResolution(targetDocument, resolution) {
        var rasterSettings = targetDocument.rasterEffectSettings;
        rasterSettings.resolution = resolution;
        targetDocument.rasterEffectSettings = rasterSettings;
    }

    /**
     * 3D 回転（クラシック）を前面・0°で掛ける効果の XML を作る
     * @returns {string} applyEffect() に渡す XML
     */
    function buildFront3DEffect() {
        var matrixText = "R mat_00 1 R mat_01 0 R mat_02 0 R mat_03 0 R mat_10 0 R mat_11 1 R mat_12 0 R mat_13 0 " +
            "R mat_20 0 R mat_21 0 R mat_22 1 R mat_23 0 R mat_30 0 R mat_31 0 R mat_32 0 R mat_33 1 ";
        var rotateParameters = matrixText + "I effectStyle 2 R rotX 0 R rotY 0 R rotZ 0 R cameraPerspective 0 R extrudeDepth 100 " +
            "R surfaceAmbient 70 I shadeMode 2 I surfaceStyle 1 R surfaceMatte 40 R surfaceGloss 10 R blendSteps 25 " +
            "B preserveSpots 0 B extrudeCap 1 R revolveAngle 360 R revolveOffset 0 B revolveCap 1 I revolveAxisMode 0 " +
            "R bevelHeight 4 B bevelExtentIn 1 B shadeMaps 0 B showHiddenSurfaces 0 B invisibleGeo 0 I numArtMaps 0 " +
            "I 3Dversion 2 B paramsDictionaryInitialized 1 I numLights 1 ";
        var lightParameters = "R lightIntensity 1 R lightDirX -0.99 R lightDirY 0 R lightDirZ -1 R lightPosX 0 R lightPosY 0 R lightPosZ -1 ";
        return "<LiveEffect name='Adobe 3D Effect'><Dict data='" + rotateParameters + "'>" +
            "<Entry name='shadeColor' valueType='F'><Fill color='5 0 0 0'/></Entry>" +
            "<Entry name='light0' valueType='D'><Dict data='" + lightParameters + "'/></Entry></Dict></LiveEffect>";
    }

    /**
     * 効果を掛けたオブジェクトのアピアランスを分割する。分割したものは選択された状態になる
     * @param {PageItem} item - オブジェクト
     * @returns {void}
     */
    function expandAppearance(item) {
        app.activeDocument.selection = [item];
        app.redraw(); /* 効果を確定させる。しないと分割が効かない / commits the effects; without it the expand has no effect */
        app.executeMenuCommand("expandStyle");
    }

    /**
     * 一時レイヤーの中身を1つにまとめる
     * @param {Layer} workLayer - 一時レイヤー
     * @returns {PageItem} 1つだけならそれ、複数ならまとめたグループ
     */
    function gatherArt(workLayer) {
        app.activeDocument.selection = null;
        if (workLayer.pageItems.length === 0) throw new Error("The pattern art is empty.");
        if (workLayer.pageItems.length === 1) return workLayer.pageItems[0];
        var layerItems = [];
        for (var i = 0; i < workLayer.pageItems.length; i++) layerItems.push(workLayer.pageItems[i]);
        var artGroup = createItem(function () { return workLayer.groupItems.add(); });
        for (var j = 0; j < layerItems.length; j++) moveItem(layerItems[j], artGroup, ElementPlacement.PLACEATEND);
        return artGroup;
    }

    /**
     * オブジェクトの形のパスを描く。マージンがあれば［パスのオフセット］の効果（角は丸め）で内側に縮め（負の値なら外側に広げ）、分割する
     * @param {Layer} workLayer - 追加先の一時レイヤー
     * @param {DotShape} shape - readTargetShape() の結果
     * @param {number} margin - 縮める幅（pt。負の値なら広げる）
     * @returns {PageItem} パスか複合パス
     */
    function drawOutline(workLayer, shape, margin) {
        var outline = shape.contours.length > 1 ? createItem(function () { return workLayer.compoundPathItems.add(); }) : null;
        var contourPath;

        /**
         * 輪郭1つ分のパスを設定する
         * @param {PathItem} path - パス
         * @param {Array<Object>} nodes - 輪郭の点
         * @returns {void}
         */
        function setUpContour(path, nodes) {
            for (var j = 0; j < nodes.length; j++) {
                var node = nodes[j];
                var pathPoint = path.pathPoints.add();
                pathPoint.anchor = [shape.center[0] + node.anchor[0], shape.center[1] + node.anchor[1]];
                pathPoint.leftDirection = [shape.center[0] + node.left[0], shape.center[1] + node.left[1]];
                pathPoint.rightDirection = [shape.center[0] + node.right[0], shape.center[1] + node.right[1]];
            }
            path.closed = true;
            path.evenodd = true;
            path.filled = true;
            path.stroked = false;
        }

        for (var i = 0; i < shape.contours.length; i++) {
            contourPath = createItem(function () { return (outline || workLayer).pathItems.add(); }, function (path) { setUpContour(path, shape.contours[i]); });
        }
        if (!outline) outline = contourPath;
        if (margin === 0) return outline;

        outline.applyEffect("<LiveEffect name='Adobe Offset Path'><Dict data='R mlim 4 R ofst " + (-margin) + " I jntp 0 '/></LiveEffect>");
        expandAppearance(outline);
        app.executeMenuCommand("compoundPath");
        var insetOutline = app.activeDocument.selection[0];
        while (insetOutline.typename === "GroupItem") insetOutline = insetOutline.pageItems[0];
        moveItem(insetOutline, workLayer, ElementPlacement.PLACEATBEGINNING);
        return insetOutline;
    }

    /**
     * 柄を、オブジェクトの形のクリッピングマスクで切り抜く
     * @param {Layer} workLayer - 一時レイヤー（中身は art だけ）
     * @param {PageItem} art - 柄
     * @param {DotShape} shape - オブジェクトの形
     * @param {number} margin - 縁から空ける幅（pt）
     * @returns {PageItem} クリップグループ
     */
    function clipArt(workLayer, art, shape, margin) {
        var clipPath = drawOutline(workLayer, shape, margin);
        moveItem(clipPath, art, ElementPlacement.PLACEBEFORE);
        app.activeDocument.selection = [clipPath, art];
        app.executeMenuCommand("makeMask");
        return gatherArt(workLayer);
    }

    /**
     * 柄を、オブジェクトの形で切り抜いた通常のパスにする。形のパスを最前面に置いたグループに［パスファインダー］の［切り抜き］の効果を掛け、
     * アピアランスを分割する。はみ出しも、パスどうしの重なりもなくなる。画像は切り抜けないので、含むときはクリッピングマスクにする
     * @param {Layer} workLayer - 一時レイヤー（中身は art だけ）
     * @param {PageItem} art - 柄（塗りだけのパス）
     * @param {DotShape} shape - オブジェクトの形
     * @param {number} margin - 縁から空ける幅（pt）
     * @returns {PageItem} 切り抜いたパスのグループ
     */
    function cropArt(workLayer, art, shape, margin) {
        if (app.activeDocument.rasterItems.length > 0 && containsRaster(art)) return clipArt(workLayer, art, shape, margin);
        var outline = drawOutline(workLayer, shape, margin);
        var cropGroup = createItem(function () { return workLayer.groupItems.add(); });
        moveItem(art, cropGroup, ElementPlacement.PLACEATEND);
        moveItem(outline, cropGroup, ElementPlacement.PLACEATBEGINNING);
        /* isPre がないと、効果がグループの「内容」より下に入り、柄が切り抜かれない / without isPre the effect goes below the contents and crops nothing */
        cropGroup.applyEffect("<LiveEffect name='Adobe Pathfinder' isPre='1'><Dict data='I Command 9 B ConvertCustom 1 B ExtractUnpainted 1 R Precision 10 B RemovePoints 1 '/></LiveEffect>");
        expandAppearance(cropGroup);
        var croppedArt = gatherArt(workLayer);
        if (croppedArt.typename === "GroupItem") removeUnpaintedPaths(croppedArt);
        return croppedArt;
    }

    /**
     * 画像を含むか
     * @param {PageItem} item - 調べるオブジェクト
     * @returns {boolean} 含むなら true
     */
    function containsRaster(item) {
        if (item.typename === "RasterItem") return true;
        if (item.typename !== "GroupItem") return false;
        if (item.rasterItems.length > 0) return true;
        for (var i = 0; i < item.groupItems.length; i++) if (containsRaster(item.groupItems[i])) return true;
        return false;
    }

    /**
     * ［切り抜き］で縁に残った、幅のないパスか（図形の辺が縁と重なるとできる。画面や印刷では細い線に見える）
     * @param {PathItem} path - パス
     * @returns {boolean} 幅がなければ true
     */
    function isSliver(path) {
        return !path.stroked && Math.abs(path.area) * 2 <= path.length * SLIVER_WIDTH_PT;
    }

    /**
     * ［切り抜き］で残った、塗りも線もないパスと、幅のないパスを消す
     * @param {GroupItem} group - グループ
     * @returns {void}
     */
    function removeUnpaintedPaths(group) {
        for (var i = group.pageItems.length - 1; i >= 0; i--) {
            var item = group.pageItems[i];
            if (item.typename === "GroupItem") {
                removeUnpaintedPaths(item);
                if (item.pageItems.length === 0) removeItem(item);
            } else if (item.typename === "PathItem" || item.typename === "CompoundPathItem") {
                var stylePath = getStylePath(item);
                if ((!stylePath.filled && !stylePath.stroked) || (item.typename === "PathItem" && isSliver(item))) removeItem(item);
            }
        }
    }

    // =========================================
    // 実行 / Filling
    // =========================================

    /**
     * キーから基本パターンを探す
     * @param {string} patternKey - BASIC_PATTERNS の key
     * @returns {Object} 基本パターン。なければ最初のもの
     */
    function findBasicPattern(patternKey) {
        for (var i = 0; i < BASIC_PATTERNS.length; i++) if (BASIC_PATTERNS[i].key === patternKey) return BASIC_PATTERNS[i];
        return BASIC_PATTERNS[0];
    }

    /**
     * 参照元で選んだものを、並べ方の計算に使う基本パターンの形で返す。シンボルは、指定の並べ方のドットとして扱う
     * @param {PatternSource} source - 参照元
     * @param {number} patternIndex - 参照元の中での番号
     * @param {string} symbolLayout - シンボルの並べ方（BASIC_PATTERNS のドットの key）
     * @returns {Object|null} 基本パターン。シンボルでは isSymbol・symbolName・boxRatio が付く。ライブラリ・ドキュメントの柄では null
     */
    function getBasicPattern(source, patternIndex, symbolLayout) {
        if (source.kind === "basic") return findBasicPattern(source.patterns[patternIndex]);
        if (source.kind !== "symbols") return null;
        var arrangement = findBasicPattern(symbolLayout);
        return {
            key: arrangement.key, shape: "dot", layout: arrangement.layout, baseAngle: arrangement.baseAngle,
            isSymbol: true, symbolName: source.patterns[patternIndex], boxRatio: source.boxRatios[patternIndex]
        };
    }

    /**
     * 参照元の中での、パターン名の番号を返す
     * @param {PatternSource} source - 参照元
     * @param {string} patternName - パターン名
     * @returns {number} 番号。なければ 0
     */
    function findPatternIndex(source, patternName) {
        for (var i = 0; i < source.patterns.length; i++) if (source.patterns[i] === patternName) return i;
        return 0;
    }

    /**
     * プレビューの画像が今の設定に合うかを確かめるためのキーを作る
     * @param {string} patternName - パターン名
     * @param {number} scale - 拡大・縮小率（％）
     * @param {number} angle - 角度（°）
     * @param {number} marginPt - マージン（pt）。0より大きいかと、負のときの値で作る範囲が変わり、柄の位置に影響する
     * @returns {string} キー
     */
    function getRenderKey(patternName, scale, angle, marginPt) {
        return [patternName, scale, angle, marginPt > 0, getOverhang(marginPt).toFixed(3)].join("\t");
    }

    /**
     * 柄で埋める長方形を作る。マージンがないときは、あとでマスクを広げても柄が足りるように、BLEED_PT だけ（負のマージンでは、広がる分も）大きくする
     * @param {{width: number, height: number}} frameSize - オブジェクトの大きさ（pt）
     * @param {FillSettings} settings - 設定
     * @returns {DotShape} 長方形
     */
    function createOverflowArea(frameSize, settings) {
        var bleed = (settings.marginPt > 0 ? 0 : BLEED_PT) + getOverhang(settings.marginPt);
        return createRectangleShape(frameSize.width + bleed * 2, frameSize.height + bleed * 2);
    }

    /**
     * 設定から、ドットの並べ方を pt で組み立てる
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @param {FillSettings} settings - 設定
     * @param {number} itemIndex - 何番目のオブジェクトか（ランダムな並びをオブジェクトごとに変える）
     * @param {{width: number, height: number}} [frameSize] - 両端をそろえるときの、オブジェクトの大きさ（pt）。見本では省く
     * @returns {DotLayout} 並べ方
     */
    function createDotLayout(basicPattern, settings, itemIndex, frameSize) {
        var dotLayout = {
            type: basicPattern.layout, size: settings.basicSizePt,
            pitchX: getPitchX(settings), pitchY: getPitchY(settings),
            angle: basicPattern.baseAngle + settings.angle,
            sizeJitter: settings.sizeJitter, density: settings.density,
            seed: deriveSeed(settings.randomSeed, itemIndex * 3),
            offset: -settings.marginPt, keepsOverflow: keepsCutShapes(basicPattern, settings), phase: null,
            box: basicPattern.isSymbol ? { width: basicPattern.boxRatio[0], height: basicPattern.boxRatio[1], angle: settings.angle } : null
        };
        if (frameSize && settings.edgeFit !== "none" && canFitEdges(basicPattern, settings.angle)) fitDotLayout(dotLayout, basicPattern, settings, frameSize);
        return dotLayout;
    }

    /**
     * 基本パターンのドットや多角形を、対象ごとに計算する。数が多すぎるときは知らせて null
     * @param {Array<DotShape>} targetShapes - 対象の形
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（線以外）
     * @param {FillSettings} settings - 設定
     * @returns {Array<Array<Object>>|null} 対象と同じ順の図形の一覧（収まる図形がなければ空）
     */
    function computeShapes(targetShapes, basicPattern, settings) {
        var isDot = (basicPattern.shape === "dot");
        var isSquare = isSquarePattern(basicPattern);
        var maxCount = basicPattern.layout === "random" ? MAX_RANDOM_DOT_COUNT : (basicPattern.isSymbol ? MAX_SYMBOL_COUNT : MAX_DOT_COUNT);
        var size = settings.basicSizePt;
        var pitch = getPitchX(settings);
        /* 多角形1つあたりの面積（色の付かないマスも含む。市松模様は2マスに1つ、ギンガムチェックは4マスに3つ色が付く）
           Area per polygon, blank squares included: 1 in 2 is filled for the checkerboard, 3 in 4 for the gingham */
        var areaPerPolygon = isSquare ? size * size * (basicPattern.shape === "gingham" ? 4 / 3 : 2) : pitch * pitch * getRowRatio(basicPattern);
        if (basicPattern.shape === "confetti") areaPerPolygon = Math.pow(getConfettiCellSide(size, settings.basicGapPt, basicPattern.isDetailed === true), 2);
        var tooManyKey = isDot && !basicPattern.isSymbol ? "alert.tooManyDots" : (isSquare ? "alert.tooManySquares" : "alert.tooManyShapes");
        var keepsCut = keepsCutShapes(basicPattern, settings);
        var areas = [];
        var layouts = []; /* ドットでは並べ方、多角形ではフィット / dot layouts, or the fits of the polygons */
        for (var i = 0; i < targetShapes.length; i++) {
            areas.push(keepsCut ? createOverflowArea(targetShapes[i], settings) : targetShapes[i]);
            layouts.push(isDot ? createDotLayout(basicPattern, settings, i, targetShapes[i]) : computePolygonFit(basicPattern, settings, targetShapes[i]));
            var estimatedCount = Math.ceil(isDot ? estimateDotCount(areas[i], layouts[i]) : areas[i].width * areas[i].height / areaPerPolygon / (layouts[i] ? layouts[i].scaleX * layouts[i].scaleY : 1));
            if (estimatedCount > maxCount) {
                alert(getLabel(tooManyKey, { count: estimatedCount, limit: maxCount }));
                return null;
            }
        }
        var shapesByTarget = [];
        for (var j = 0; j < areas.length; j++) {
            if (basicPattern.shape === "confetti") {
                var confettiArea = keepsCut ? areas[j] : getFilledSize(targetShapes[j], settings.marginPt);
                shapesByTarget.push(roundStripEnds(varyPolygons(computeConfetti(confettiArea, settings, j, keepsCut ? null : targetShapes[j], basicPattern.isDetailed === true), basicPattern, settings, j), basicPattern, true));
            } else if (isDot) shapesByTarget.push(applySizeGradient(computeDots(areas[j], layouts[j]), basicPattern, settings, targetShapes[j]));
            else {
                var polygons = keepsCut ? coverAreaWithPolygons(basicPattern, settings, areas[j], layouts[j]) : computeFittingPolygons(basicPattern, settings, areas[j], layouts[j]);
                shapesByTarget.push(expandPlacedShapes(varyPolygons(connectGinghamSquares(polygons), basicPattern, settings, j)));
            }
        }
        return shapesByTarget;
    }

    /**
     * 基本パターンの図形や線を、切り抜かずに描く
     * @param {Layer} workLayer - 一時レイヤー
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @param {FillSettings} settings - 設定
     * @param {DotShape} targetShape - 対象の形
     * @param {Array<Object>|null} shapes - computeShapes() の1つ（線では null）
     * @param {Color} color - カラー
     * @param {boolean} expands - 線やシンボルを、塗りのパスにするなら true
     * @returns {{art: PageItem, needsCut: boolean}} パターンと、対象の形で切り抜く必要があるか
     */
    function drawBasicArt(workLayer, basicPattern, settings, targetShape, shapes, color, expands) {
        var art;
        var needsCut = true;
        if (isLinePattern(basicPattern)) {
            var lineLayouts = computeLineLayouts(basicPattern, settings, targetShape);
            var overflowArea = createOverflowArea(targetShape, settings);
            if (basicPattern.shape === "weave") drawWeave(workLayer, overflowArea, targetShape.center, lineLayouts, color);
            for (var lineIndex = 0; basicPattern.shape !== "weave" && lineIndex < lineLayouts.length; lineIndex++) {
                if (lineLayouts[lineIndex].motif) {
                    var motifCount = estimateMotifCount(overflowArea, lineLayouts[lineIndex]);
                    if (motifCount > MAX_DOT_COUNT) throw new Error(getLabel("alert.tooManyShapes", { count: motifCount, limit: MAX_DOT_COUNT }));
                    importTonedShapes(workLayer, coverAreaWithMotif(overflowArea.width, overflowArea.height, lineLayouts[lineIndex], true), targetShape.center, color);
                } else if (lineLayouts[lineIndex].slope) drawGradientLines(workLayer, computeGradientLineBands(overflowArea.width, overflowArea.height, lineLayouts[lineIndex]), targetShape.center, color);
                else if (lineLayouts[lineIndex].segment && expands) {
                    var segmentBands = expandPlacedShapes(computeSegmentBands(overflowArea.width, overflowArea.height, lineLayouts[lineIndex]));
                    if (segmentBands.length > MAX_DOT_COUNT) throw new Error(getLabel("alert.tooManyShapes", { count: segmentBands.length, limit: MAX_DOT_COUNT }));
                    importShapes(workLayer, segmentBands, targetShape.center, color);
                } else if (lineLayouts[lineIndex].isConcentric) drawRings(workLayer, overflowArea, targetShape.center, lineLayouts[lineIndex], color, expands);
                else if (lineLayouts[lineIndex].waveLength) drawWaves(workLayer, overflowArea, targetShape.center, lineLayouts[lineIndex], color, expands);
                else drawLines(workLayer, overflowArea, targetShape.center, lineLayouts[lineIndex].angle, lineLayouts[lineIndex], color, expands);
            }
            art = gatherArt(workLayer);
        } else if (basicPattern.isSymbol) {
            art = placeSymbols(workLayer, basicPattern, settings, targetShape.center, shapes, expands);
            needsCut = keepsCutShapes(basicPattern, settings);
        } else {
            var hasLightShapes = importTonedShapes(workLayer, shapes, targetShape.center, color);
            art = gatherArt(workLayer);
            /* 薄いマスは濃いマスの下へ伸ばしてあるので、はみ出しがなくても重なっている / light squares reach under the solid ones even when nothing is cut */
            needsCut = keepsCutShapes(basicPattern, settings) || (expands && hasLightShapes);
        }
        return { art: art, needsCut: needsCut };
    }

    /**
     * 基本パターンの柄を、一時レイヤーの上に作る。通常のパスに変換するときは、はみ出しと重なりを切り取る
     * @param {Layer} workLayer - 一時レイヤー
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @param {FillSettings} settings - 設定
     * @param {DotShape} targetShape - 対象の形
     * @param {Array<Object>|null} shapes - computeShapes() の1つ（線では null）
     * @param {Color} color - カラー
     * @param {boolean} masksWithOriginal - あとで元のオブジェクトをクリッピングマスクにするなら true
     * @returns {PageItem} 柄
     */
    function buildBasicArt(workLayer, basicPattern, settings, targetShape, shapes, color, masksWithOriginal) {
        var expands = expandsToPaths(basicPattern, settings);
        var drawing = drawBasicArt(workLayer, basicPattern, settings, targetShape, shapes, color, expands);
        var art = drawing.art;
        if (!drawing.needsCut) return art;
        /* ［切り抜き］は線を消すので、シンボルの中身はクリッピングマスクで切り抜く / Crop would drop strokes, so the contents of symbols get a clipping mask */
        if (expands && !basicPattern.isSymbol) return cropArt(workLayer, art, targetShape, settings.marginPt);
        /* 元のオブジェクトをマスクにするときは、マージンがなければ、ここで切り抜かなくてよい / the original will crop it, unless there is a margin */
        return masksWithOriginal && !(settings.marginPt > 0) ? art : clipArt(workLayer, art, targetShape, settings.marginPt);
    }

    /**
     * 図形や線のない部分を、つながりごとの図形にする。対象の形から、塗りのパスにしたパターンを引いて作る
     * @param {Layer} workLayer - 一時レイヤー（空のもの）
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（シンボルを除く）
     * @param {FillSettings} settings - 設定
     * @param {DotShape} targetShape - 対象の形
     * @param {Array<Object>|null} shapes - computeShapes() の1つ（線では null）
     * @param {Color} color - 図形のカラー
     * @returns {PageItem|null} 図形のグループ。残る部分がなければ null
     */
    function buildClearParts(workLayer, basicPattern, settings, targetShape, shapes, color) {
        var patternArt = drawBasicArt(workLayer, basicPattern, settings, targetShape, shapes, color, true).art;
        var outline = drawOutline(workLayer, targetShape, settings.marginPt);
        getStylePath(outline).fillColor = color;
        patternArt.name = CUTTER_NAME;
        var cutGroup = createItem(function () { return workLayer.groupItems.add(); });
        moveItem(patternArt, cutGroup, ElementPlacement.PLACEATEND);
        moveItem(outline, cutGroup, ElementPlacement.PLACEATEND);
        /* パスファインダーの［前面オブジェクトで型抜き］/ Minus Front of the Pathfinder */
        cutGroup.applyEffect("<LiveEffect name='Adobe Pathfinder' isPre='1'><Dict data='I Command 3 B ConvertCustom 1 B ExtractUnpainted 1 R Precision 10 B RemovePoints 1 '/></LiveEffect>");
        expandAppearance(cutGroup);
        /* すき間なく埋まっているパターンでは何も残らず、引く前の中身がそのままになる / when the pattern leaves no empty part, the contents stay as they were */
        for (var frontItem = workLayer.pageItems[0]; frontItem; frontItem = frontItem.typename === "GroupItem" ? frontItem.pageItems[0] : null) if (frontItem.name === CUTTER_NAME) return null;
        if (workLayer.pageItems.length === 0) return null;
        var clearParts = gatherArt(workLayer);
        if (clearParts.typename !== "GroupItem") return clearParts;
        removeUnpaintedPaths(clearParts);
        return isAlive(clearParts) || workLayer.pageItems.length === 0 ? null : clearParts;
    }

    /**
     * パターンの後ろに、透過部分の図形を重ねてグループにする
     * @param {Layer} workLayer - 一時レイヤー
     * @param {PageItem} art - パターン
     * @param {PageItem} clearParts - buildClearParts() の結果
     * @param {string} artName - パターンに付ける名前
     * @returns {GroupItem} グループ
     */
    function groupWithClearParts(workLayer, art, clearParts, artName) {
        var artGroup = createItem(function () { return workLayer.groupItems.add(); });
        art.name = artName;
        clearParts.name = getLabel("artName.clearParts");
        moveItem(art, artGroup, ElementPlacement.PLACEATEND);
        moveItem(clearParts, artGroup, ElementPlacement.PLACEATEND);
        return artGroup;
    }

    /**
     * 図形を、薄いもの、濃いものの順に描く（ギンガムチェックの薄いマス、七宝（塗り）の片方の向き）
     * @param {Layer} workLayer - 一時レイヤー
     * @param {Array<Object>} shapes - ドットか多角形。isLight・tone があれば、薄いものとして塗る
     * @param {Array<number>} center - 対象の中心
     * @param {Color} color - カラー
     * @returns {boolean} 薄いものがあれば true
     */
    function importTonedShapes(workLayer, shapes, center, color) {
        var solidShapes = [];
        var lightShapes = [];
        for (var i = 0; i < shapes.length; i++) (getShapeTone(shapes[i]) === 1 ? solidShapes : lightShapes).push(shapes[i]);
        if (lightShapes.length > 0) importShapes(workLayer, lightShapes, center, createLightColor(color, LIGHT_TONE_RATIO));
        if (solidShapes.length > 0) importShapes(workLayer, solidShapes, center, color);
        return lightShapes.length > 0;
    }

    /**
     * 織り目を描く。糸の下地、すき間、上に出る糸の順に重ねる。数が多すぎるときはエラーにする
     * @param {Layer} workLayer - 一時レイヤー
     * @param {{width: number, height: number}} area - 埋める範囲（pt）
     * @param {Array<number>} center - 対象の中心
     * @param {Array<Object>} layouts - computeGridLineLayouts() の結果（横糸・縦糸）
     * @param {Color} color - カラー
     * @returns {void}
     */
    function drawWeave(workLayer, area, center, layouts, color) {
        /* 1目につき、すき間と糸が1つずつ / one hole and one thread for each crossing */
        var estimatedCount = Math.ceil(area.width * area.height / (layouts[0].pitch * layouts[1].pitch) * 2);
        if (estimatedCount > MAX_DOT_COUNT) throw new Error(getLabel("alert.tooManyShapes", { count: estimatedCount, limit: MAX_DOT_COUNT }));
        var shapes = expandPlacedShapes(computeWeaveShapes(area.width, area.height, layouts));
        var holes = [];
        var threads = [];
        for (var i = 1; i < shapes.length; i++) (getShapeTone(shapes[i]) === 1 ? holes : threads).push(shapes[i]);
        drawFilledRectangle(workLayer, [center[0] - area.width / 2, center[1] + area.height / 2, center[0] + area.width / 2, center[1] - area.height / 2], createLightColor(color, WEAVE_SHADE_TONE));
        if (holes.length > 0) importShapes(workLayer, holes, center, color);
        importShapes(workLayer, threads, center, createLightColor(color, WEAVE_THREAD_TONE));
    }

    /**
     * シンボルを並べる。同じ大きさのものは、1つ作って複製する
     * @param {Layer} workLayer - 一時レイヤー
     * @param {Object} basicPattern - getBasicPattern() の結果（シンボル）
     * @param {FillSettings} settings - 設定
     * @param {Array<number>} center - 対象の中心
     * @param {Array<{x: number, y: number, radius: number}>} dots - 並べる位置と大きさ
     * @param {boolean} breaksLink - シンボルへのリンクを解除するなら true
     * @returns {GroupItem} 並べたシンボルのグループ
     */
    function placeSymbols(workLayer, basicPattern, settings, center, dots, breaksLink) {
        var symbol = findSymbol(app.activeDocument, basicPattern.symbolName);
        var artGroup = createItem(function () { return workLayer.groupItems.add(); });
        var fullSize = makeSymbolCopy(artGroup, symbol, settings.basicSizePt, settings.angle, center, breaksLink);
        for (var i = 0; i < dots.length; i++) {
            var side = dots[i].radius * 2;
            if (Math.abs(side - settings.basicSizePt) < 0.0001) {
                /* 複製は、いちばん後ろにある元のすぐ前にできる / a duplicate lands right in front of its source, which stays at the back */
                addToContainer(artGroup, function (attempt) {
                    /* 元の参照も無効になることがあるので、やり直すときは取り直す / the reference to the source may fail too, so look it up again */
                    if (attempt > 1) fullSize = artGroup.pageItems[artGroup.pageItems.length - 1];
                    return fullSize.duplicate();
                }, function () { return artGroup.pageItems[artGroup.pageItems.length - 2]; },
                    function (copy) { copy.translate(dots[i].x, dots[i].y); });
            } else {
                makeSymbolCopy(artGroup, symbol, side, settings.angle, [center[0] + dots[i].x, center[1] + dots[i].y], breaksLink);
            }
        }
        removeItem(fullSize);
        return artGroup;
    }

    /**
     * グループにオブジェクトを1つ足して設定する。オブジェクトはできても、返ってきた参照が無効なことがある（同じ参照では失敗し続ける）ので、
     * そのときは作り直さず、グループの中から参照を取り直す
     * @param {GroupItem} container - 追加先
     * @param {function(number): PageItem} create - オブジェクトを作る処理（何回目かを受け取る）
     * @param {function(): PageItem} findCreated - 作ったばかりのオブジェクトを、グループの中から取り出す処理
     * @param {function(PageItem): void} setUp - 設定する処理（はじめからやり直せるもの）
     * @returns {PageItem} 足したオブジェクト
     */
    function addToContainer(container, create, findCreated, setUp) {
        var countBefore = container.pageItems.length;
        return retryWhileBusy(function (attempt) {
            var item = container.pageItems.length > countBefore ? findCreated() : create(attempt);
            setUp(item);
            return item;
        });
    }

    /**
     * 指定の大きさ・角度のシンボルを1つ置く
     * @param {GroupItem} container - 追加先
     * @param {Symbol} symbol - シンボル
     * @param {number} side - 長いほうの辺（pt）
     * @param {number} angle - 角度（°）
     * @param {Array<number>} center - 中心の位置
     * @param {boolean} breaksLink - シンボルへのリンクを解除するなら true
     * @returns {PageItem} シンボルのインスタンス、またはリンクを解除した中身のグループ
     */
    function makeSymbolCopy(container, symbol, side, angle, center, breaksLink) {
        var unitGroup = breaksLink ? createItem(function () { return container.groupItems.add(); }) : null;
        var parent = unitGroup || container;
        var instance = addToContainer(parent, function () { return parent.symbolItems.add(symbol); }, function () { return parent.pageItems[0]; }, function (item) {
            var percentage = side / measureItem(item).side * 100;
            item.resize(percentage, percentage, true, true, true, true, percentage, Transformation.CENTER);
            centerItem(item, center);
            if (angle !== 0) item.rotate(angle, true, true, true, true, Transformation.CENTER);
        });
        if (!breaksLink) return instance;
        /* ［線幅と効果を拡大・縮小］がオフだと、解除したときに線がもとの太さに戻る / otherwise strokes return to their original width */
        var scalesStrokes = app.preferences.getBooleanPreference("scaleLineWeight");
        app.preferences.setBooleanPreference("scaleLineWeight", true);
        try {
            instance.breakLink();
        } finally {
            app.preferences.setBooleanPreference("scaleLineWeight", scalesStrokes);
        }
        return unitGroup;
    }

    /**
     * シンボルの名前を読む。特定のシンボルだけ、ドキュメントを開き直すまで名前を読めないことがあるので、読めなければあきらめる
     * @param {Document} targetDocument - ドキュメント
     * @param {number} symbolIndex - シンボルの番号
     * @returns {string} 名前。読めなければ空
     */
    function readSymbolName(targetDocument, symbolIndex) {
        for (var attempt = 0; attempt < 3; attempt++) {
            try {
                return targetDocument.symbols[symbolIndex].name;
            } catch (e) {
                $.sleep(RETRY_WAIT_MS);
            }
        }
        return "";
    }

    /**
     * 名前からシンボルを探す
     * @param {Document} targetDocument - ドキュメント
     * @param {string} symbolName - シンボル名
     * @returns {Symbol} シンボル。なければエラーにする
     */
    function findSymbol(targetDocument, symbolName) {
        for (var i = 0; i < targetDocument.symbols.length; i++) if (readSymbolName(targetDocument, i) === symbolName) return targetDocument.symbols[i];
        throw new Error(getLabel("alert.symbolMissing"));
    }

    /**
     * ライブラリ・ドキュメントの柄を、一時レイヤーの上に作る。拡張しないときは、対象の形のパスをパターンで塗る
     * @param {Layer} workLayer - 一時レイヤー
     * @param {FillSettings} settings - 設定
     * @param {DotShape} targetShape - 対象の形
     * @param {PatternColor} patternColor - bringPatternColor() の結果
     * @returns {PageItem} 柄
     */
    function buildPatternArt(workLayer, settings, targetShape, patternColor) {
        var rectangle = drawPatternRectangle(workLayer, createOverflowArea(targetShape, settings), targetShape.center, patternColor, settings);
        if (settings.expandsPattern) return cropArt(workLayer, expandPatternFill(workLayer, rectangle), targetShape, settings.marginPt);
        return fillOutline(workLayer, targetShape, settings.marginPt, rectangle);
    }

    /**
     * @typedef {Object} SwatchTile - パターンスウォッチにする、くり返しの1つ分（回転させる前の形）
     * @property {number} width - 幅（pt）
     * @property {number} height - 高さ（pt）
     * @property {Array<Object>} shapes - ドット {x, y, radius} か多角形の頂点（タイルの中心が原点。塗る順）。タイルからはみ出す分は隣のタイルと重なる
     * @property {number} angle - 角度（°）
     * @property {Array<number>} offset - オブジェクトの中心からタイルの中心までの [x, y]（pt、回転させる前）
     * @property {string} sizeText - 大きさと間隔の表記（スウォッチ名に使う）
     */

    /**
     * 基本パターンの、くり返しの1つ分を計算する。両端のフィットも反映する
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（canMakeSwatch() のもの）
     * @param {FillSettings} settings - 設定
     * @param {DotShape} targetShape - 対象の形
     * @returns {SwatchTile} タイル
     */
    function computeSwatchTile(basicPattern, settings, targetShape) {
        if (basicPattern.shape === "line") return computeLineTile(basicPattern, settings, targetShape);
        if (basicPattern.shape === "gridLines") return computeGridLineTile(basicPattern, settings, targetShape);
        if (basicPattern.shape === "weave") return computeWeaveTile(basicPattern, settings, targetShape);
        if (basicPattern.shape === "honeycomb") return computeHoneycombTile(basicPattern, settings, targetShape);
        if (isMotifPattern(basicPattern)) return computeMotifTile(basicPattern, settings, targetShape);
        if (isWavePattern(basicPattern)) return computeWaveTile(basicPattern, settings, targetShape);
        if (basicPattern.shape === "dot") return computeDotTile(basicPattern, settings, targetShape);
        return computeSquareTile(basicPattern, settings, targetShape);
    }

    /**
     * 線のタイルを計算する。中央に横線を1本置き、左右は隣のタイルと少し重ねる
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（線）
     * @param {FillSettings} settings - 設定
     * @param {DotShape} targetShape - 対象の形
     * @returns {SwatchTile} タイル
     */
    function computeLineTile(basicPattern, settings, targetShape) {
        var lineLayout = computeLineLayout(basicPattern, settings, targetShape);
        var pitch = lineLayout.pitch;
        var halfLength = pitch * (0.5 + TILE_OVERLAP_RATIO);
        var halfSize = lineLayout.size / 2;
        return {
            width: pitch, height: pitch, angle: basicPattern.baseAngle + settings.angle, offset: [0, lineLayout.phase * pitch],
            shapes: [[[-halfLength, -halfSize], [halfLength, -halfSize], [halfLength, halfSize], [-halfLength, halfSize]]],
            sizeText: formatTileLength(lineLayout.size) + "-" + formatTileLength(pitch - lineLayout.size)
        };
    }

    /**
     * 方眼のタイルを計算する。中央に横線と縦線を1本ずつ置き、隣のタイルと少し重ねる。
     * 交点なしでは、線がタイルの境目で切れないように、交点を左下に寄せて、横と縦の線を1本ずつ収める
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（方眼）
     * @param {FillSettings} settings - 設定
     * @param {DotShape} targetShape - 対象の形
     * @returns {SwatchTile} タイル
     */
    function computeGridLineTile(basicPattern, settings, targetShape) {
        var layouts = computeGridLineLayouts(basicPattern, settings, targetShape);
        var width = layouts[1].pitch;
        var height = layouts[0].pitch;
        var halfSize = settings.basicSizePt / 2;
        var halfWidth = width * (0.5 + TILE_OVERLAP_RATIO);
        var halfHeight = height * (0.5 + TILE_OVERLAP_RATIO);
        var gapTextX = formatTileLength(width - settings.basicSizePt);
        var gapTextY = formatTileLength(height - settings.basicSizePt);
        var sizeText = formatTileLength(settings.basicSizePt) + "-" + gapTextX + (gapTextX !== gapTextY ? "-" + gapTextY : "");
        if (layouts[0].segment && layouts[1].segment) {
            /* 交点からタイルの左下まで。交わる線の縁と、線の端の中間 / from the crossing to the tile corner, midway between the crossing line and the line end */
            var shiftX = width / 2 - (halfSize + (width - layouts[0].segment.length) / 2) / 2;
            var shiftY = height / 2 - (halfSize + (height - layouts[1].segment.length) / 2) / 2;
            var halfLengthX = layouts[0].segment.length / 2;
            var halfLengthY = layouts[1].segment.length / 2;
            return {
                width: width, height: height, angle: layouts[0].angle, offset: [layouts[1].phase * width + shiftX, layouts[0].phase * height + shiftY],
                shapes: [
                    makeRectangle(width / 2 - shiftX, -shiftY, halfLengthX, halfSize),
                    makeRectangle(-shiftX, height / 2 - shiftY, halfSize, halfLengthY)
                ],
                sizeText: sizeText
            };
        }
        return {
            width: width, height: height, angle: layouts[0].angle, offset: [layouts[1].phase * width, layouts[0].phase * height],
            shapes: [
                [[-halfWidth, -halfSize], [halfWidth, -halfSize], [halfWidth, halfSize], [-halfWidth, halfSize]],
                [[-halfSize, -halfHeight], [halfSize, -halfHeight], [halfSize, halfHeight], [-halfSize, halfHeight]]
            ],
            sizeText: sizeText
        };

        function makeRectangle(x, y, halfX, halfY) {
            return [[x - halfX, y - halfY], [x + halfX, y - halfY], [x + halfX, y + halfY], [x - halfX, y + halfY]];
        }
    }

    /**
     * 織り目のタイルを計算する。上下が交互に入れ替わるので、縦横2目ずつを1つ分にする
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（織り目）
     * @param {FillSettings} settings - 設定
     * @param {DotShape} targetShape - 対象の形
     * @returns {SwatchTile} タイル
     */
    function computeWeaveTile(basicPattern, settings, targetShape) {
        var layouts = computeGridLineLayouts(basicPattern, settings, targetShape);
        var pitchX = layouts[1].pitch;
        var pitchY = layouts[0].pitch;
        var size = settings.basicSizePt;
        var gapTextX = formatTileLength(pitchX - size);
        var gapTextY = formatTileLength(pitchY - size);
        return {
            width: pitchX * 2, height: pitchY * 2, angle: layouts[0].angle, offset: [layouts[1].phase * pitchX, layouts[0].phase * pitchY],
            shapes: expandPlacedShapes(computeWeaveShapes(pitchX * 2, pitchY * 2, [{ angle: 0, size: size, pitch: pitchY, phase: 0 }, { angle: 90, size: size, pitch: pitchX, phase: 0 }])),
            sizeText: formatTileLength(size) + "-" + gapTextX + (gapTextX !== gapTextY ? "-" + gapTextY : "")
        };
    }

    /**
     * ヘリンボーン・和柄のタイルを計算する。タイルの境目にかかる図形は、両側のタイルに置く
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（isMotifPattern() のもの）
     * @param {FillSettings} settings - 設定
     * @param {{width: number, height: number}} frameSize - オブジェクトの大きさ（pt）
     * @returns {SwatchTile} タイル
     */
    function computeMotifTile(basicPattern, settings, frameSize) {
        var layout = computeMotifLayout(basicPattern, settings, frameSize);
        var angle = layout.angle;
        var offset = layout.shift;
        layout.angle = 0;
        layout.shift = [0, 0];
        return {
            width: layout.motif.width, height: layout.motif.height, angle: angle, offset: offset,
            shapes: coverAreaWithMotif(layout.motif.width, layout.motif.height, layout, true),
            sizeText: formatTileLength(layout.size) + (basicPattern.ignoresGap ? "" : "-" + formatTileLength(layout.pitch - layout.size))
        };
    }

    /**
     * 波線・ジグザグのタイルを計算する。波1つ分の幅に1本置き、上下の隣の線も、タイルに入る分のために置く。左右は隣のタイルと少し重ねる
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（波線・ジグザグ）
     * @param {FillSettings} settings - 設定
     * @param {DotShape} targetShape - 対象の形
     * @returns {SwatchTile} タイル
     */
    function computeWaveTile(basicPattern, settings, targetShape) {
        var layout = computeWaveLayout(basicPattern, settings, targetShape);
        var neighborCount = Math.ceil((layout.waveHeight / 2 + layout.size) / layout.pitch + 0.5);
        var shapes = [];
        for (var i = -neighborCount; i <= neighborCount; i++) {
            var outline = computeWaveOutline(layout, 1 + TILE_OVERLAP_RATIO * 2, true);
            for (var j = 0; j < outline.length; j++) {
                outline[j][1] += i * layout.pitch;
                if (!outline[j].left) continue;
                outline[j].left[1] += i * layout.pitch;
                outline[j].right[1] += i * layout.pitch;
            }
            shapes.push(outline);
        }
        return {
            width: layout.waveLength, height: layout.pitch, angle: layout.angle, offset: [0, layout.phase * layout.pitch], shapes: shapes,
            sizeText: formatTileLength(layout.size) + "-" + formatTileLength(layout.pitch * (layout.isZigzag ? Math.SQRT1_2 : 1) - layout.size)
        };
    }

    /**
     * ハニカムの、くり返しの1つ分を計算する（横は六角形1つ、縦は2行）。隣のタイルと少し重ねて、境目に筋が見えないようにする
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（ハニカム）
     * @param {FillSettings} settings - 設定
     * @param {{width: number, height: number}} targetShape - オブジェクトの大きさ（pt）
     * @returns {SwatchTile} タイル
     */
    function computeHoneycombTile(basicPattern, settings, targetShape) {
        var layouts = computeHoneycombLayouts(basicPattern, settings, targetShape);
        var zigzag = layouts[0];
        var width = zigzag.waveLength;
        var height = zigzag.pitch;
        var halfWall = zigzag.size / 2;
        var halfSide = layouts[2].segment.length / 2;
        var shapes = [];
        /* 上下の端の行は、半分ずつ隣のタイルと重なる / the rows at the top and bottom are shared with the neighboring tiles */
        for (var i = -1; i <= 1; i++) {
            var outline = computeWaveOutline(layouts[i === 0 ? 0 : 1], 1 + TILE_OVERLAP_RATIO * 2, false);
            for (var j = 0; j < outline.length; j++) outline[j][1] += i * height / 2;
            shapes.push(outline);
        }
        shapes.push(makeWall(0, height / 4), makeWall(-width / 2, -height / 4), makeWall(width / 2, -height / 4));
        return {
            width: width, height: height, angle: zigzag.angle, offset: [0, zigzag.phase * height], shapes: shapes,
            sizeText: formatTileLength(zigzag.size) + "-" + formatTileLength(width - zigzag.size)
        };

        function makeWall(x, y) {
            return [[x - halfWall, y - halfSide], [x + halfWall, y - halfSide], [x + halfWall, y + halfSide], [x - halfWall, y + halfSide]];
        }
    }

    /**
     * ドットのタイルを計算する。1行（1列）おきにずらす並びでは、2行（2列）を1つ分にし、2つのドットを対角に置く。
     * ドットがタイルの境目で切れると、PDF の表示で細い筋が見えることがあるため。間隔が狭くて収まらないときは、中央と四隅に置く
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（ランダムを除くドット）
     * @param {FillSettings} settings - 設定
     * @param {DotShape} targetShape - 対象の形
     * @returns {SwatchTile} タイル
     */
    function computeDotTile(basicPattern, settings, targetShape) {
        var dotLayout = createDotLayout(basicPattern, settings, 0, targetShape);
        var stepY = dotLayout.pitchY * (dotLayout.type === "hexagon" ? HEXAGON_ROW_RATIO : 1);
        var phase = dotLayout.phase || [0, 0];
        var angle = dotLayout.angle;
        /* 45°のグリッドをフィットさせると、1行おきにずらした並びになっている。間隔の表記は、もとの並びに戻す
           A fitted 45-degree grid has become offset rows; the gaps are written for the original grid */
        var isConverted = dotLayout.type !== basicPattern.layout;
        var gapX = dotLayout.pitchX / (isConverted ? Math.SQRT2 : 1) - dotLayout.size;
        var gapY = dotLayout.pitchY / (isConverted ? Math.SQRT1_2 : 1) - dotLayout.size;
        var width = dotLayout.pitchX * (BRICK_DIRECTIONS[dotLayout.type] === "columns" ? 2 : 1);
        var height = stepY * (BRICK_DIRECTIONS[dotLayout.type] === "rows" ? 2 : 1);
        dotLayout.angle = 0;
        /* 中央から対角へずらす量 / shift from the center toward the corner */
        var hasTwoDots = !!BRICK_DIRECTIONS[dotLayout.type] && dotLayout.size <= width / 2 && dotLayout.size <= height / 2;
        var shiftX = hasTwoDots ? width / 4 : 0;
        var shiftY = hasTwoDots ? height / 4 : 0;
        var sizeText = formatTileLength(dotLayout.size) + "-" + formatTileLength(gapX);
        if (formatTileLength(gapX) !== formatTileLength(gapY)) sizeText += "-" + formatTileLength(gapY);
        return {
            width: width, height: height, angle: angle, offset: [phase[0] * dotLayout.pitchX + shiftX, -phase[1] * stepY + shiftY],
            shapes: computeLatticeDots(createRectangleShape(width, height), dotLayout, [-shiftX / dotLayout.pitchX, shiftY / stepY]), sizeText: sizeText
        };
    }

    /**
     * 市松模様・ギンガムチェックのタイルを計算する（2マス四方で1つ分）。
     * 市松模様は、マスがタイルの境目で切れないように、2つのマスを対角に置く。ギンガムチェックは中央に濃いマスを置く
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ（市松模様かギンガムチェック）
     * @param {FillSettings} settings - 設定
     * @param {DotShape} targetShape - 対象の形
     * @returns {SwatchTile} タイル
     */
    function computeSquareTile(basicPattern, settings, targetShape) {
        var side = settings.basicSizePt;
        /* フィットの倍率とずれはページの縦横で決まり、柄は90°回しても同じなので、フィットするときは回さない
           The fit is given along the page's axes and the pattern looks the same when turned by 90 degrees, so a fitted one is not rotated */
        var polygonFit = computePolygonFit(basicPattern, settings, targetShape);
        var scaleX = polygonFit ? polygonFit.scaleX : 1;
        var scaleY = polygonFit ? polygonFit.scaleY : 1;
        var isGingham = (basicPattern.shape === "gingham");
        var squares = isGingham ? expandPlacedShapes(connectGinghamSquares(computeSquares(side * 2, side * 2, 0, side, true))) :
            [[[-side, -side], [0, -side], [0, 0], [-side, 0]], [[0, 0], [side, 0], [side, side], [0, side]]];
        var shift = isGingham ? 0 : side / 2; /* 起点のマスからタイルの中心まで / from the first square to the center of the tile */
        for (var i = 0; i < squares.length; i++) {
            for (var j = 0; j < squares[i].length; j++) squares[i][j] = [squares[i][j][0] * scaleX, squares[i][j][1] * scaleY];
        }
        var sizeText = formatTileLength(side * scaleX);
        if (sizeText !== formatTileLength(side * scaleY)) sizeText += "×" + formatTileLength(side * scaleY);
        return {
            width: side * 2 * scaleX, height: side * 2 * scaleY, angle: polygonFit ? 0 : settings.angle,
            offset: [((polygonFit ? polygonFit.shiftX : 0) + shift) * scaleX, ((polygonFit ? polygonFit.shiftY : 0) + shift) * scaleY], shapes: squares, sizeText: sizeText
        };
    }

    /**
     * スウォッチ名に使う長さの表記を作る（ルーラーの単位、小数点以下2桁まで）
     * @param {number} lengthPt - 長さ（pt）
     * @returns {string} 単位付きの表記
     */
    function formatTileLength(lengthPt) {
        var rulerUnit = getUnitInfo("rulerType");
        return Math.round(ptToUnit(lengthPt, rulerUnit) * 100) / 100 + rulerUnit.label;
    }

    /**
     * タイルを描く。いちばん背面に置いた塗りも線もない長方形が、くり返しの大きさになる
     * @param {Layer} workLayer - 追加先の一時レイヤー
     * @param {SwatchTile} tile - タイル
     * @param {Color} color - カラー
     * @returns {GroupItem} 図形と長方形のグループ
     */
    function drawTile(workLayer, tile, color) {
        var tileGroup = createItem(function () { return workLayer.groupItems.add(); });
        createItem(function () { return tileGroup.pathItems.rectangle(tile.height / 2, -tile.width / 2, tile.width, tile.height); }, function (boundary) {
            boundary.filled = false;
            boundary.stroked = false;
        });

        /**
         * 図形を1つ描く
         * @param {Object} shape - ドットか多角形
         * @returns {void}
         */
        function drawTileShape(shape) {
            createItem(function () {
                if (shape.radius) return tileGroup.pathItems.ellipse(shape.y + shape.radius, shape.x - shape.radius, shape.radius * 2, shape.radius * 2);
                return tileGroup.pathItems.add();
            }, function (path) {
                if (!shape.radius) {
                    setCurvedPath(path, shape);
                    path.closed = true;
                }
                path.stroked = false;
                path.filled = true;
                var tone = getShapeTone(shape);
                path.fillColor = tone === 1 ? color : createLightColor(color, tone);
            });
        }

        /* 後から足したものほど前面になる / items added later come in front */
        for (var i = 0; i < tile.shapes.length; i++) drawTileShape(tile.shapes[i]);
        return tileGroup;
    }

    /**
     * タイルからパターンスウォッチを作り、対象のドキュメントに加える。［パターン］＞［作成］はパターン編集モードに入り、
     * スクリプトからは抜けられないので、作業用のドキュメントで作り、塗った長方形を複製して運ぶ
     * （同じ名前で同じ絵柄のスウォッチがあれば、増えずにそれを使う。絵柄が異なれば、名前の後ろに番号が付く）
     * @param {Layer} workLayer - 一時レイヤー（対象のドキュメントのもの）
     * @param {SwatchTile} tile - タイル
     * @param {Color} color - カラー
     * @param {string} swatchName - スウォッチ名
     * @returns {PatternColor} カラー
     */
    function makePatternColor(workLayer, tile, color, swatchName) {
        var targetDocument = app.activeDocument;
        var tileGroup = drawTile(workLayer, tile, color);
        var workDocument = app.documents.add(targetDocument.documentColorSpace, 200, 200);
        try {
            targetDocument.activate(); /* 複製は、作業中のドキュメントのものだけできる / only items of the active document can be duplicated */
            var workGroup = tileGroup.duplicate(workDocument.layers[0], ElementPlacement.PLACEATBEGINNING);
            removeItem(tileGroup);
            workDocument.activate();
            var swatchNames = listSwatchNames(workDocument);
            workDocument.selection = null;
            workDocument.selection = [workGroup];
            app.executeMenuCommand("Adobe Make Pattern");
            var patternSwatch = null;
            for (var i = 0; i < workDocument.swatches.length; i++) {
                if (!swatchNames["name:" + workDocument.swatches[i].name] && workDocument.swatches[i].color.typename === "PatternColor") patternSwatch = workDocument.swatches[i];
            }
            if (!patternSwatch) throw new Error(getLabel("alert.swatchFailed"));
            patternSwatch.name = swatchName;
            var carrier = drawFilledRectangle(workDocument, [0, 10, 10, 0], patternSwatch.color).duplicate(workLayer, ElementPlacement.PLACEATBEGINNING);
            var carriedColor = carrier.fillColor;
            removeItem(carrier);
            return carriedColor;
        } finally {
            workDocument.close(SaveOptions.DONOTSAVECHANGES);
            targetDocument.activate();
        }
    }

    /**
     * 基本パターンをパターンスウォッチにし、対象の形のパスをその柄で塗る
     * @param {Layer} workLayer - 一時レイヤー
     * @param {Object} basicPattern - BASIC_PATTERNS の1つ
     * @param {FillSettings} settings - 設定
     * @param {DotShape} targetShape - 対象の形
     * @param {Color} color - カラー
     * @param {Object} madeColors - この実行で作ったパターンのカラー（同じタイルなら使い回す。書き足す）
     * @returns {PageItem} 柄
     */
    function buildSwatchArt(workLayer, basicPattern, settings, targetShape, color, madeColors) {
        var tile = computeSwatchTile(basicPattern, settings, targetShape);
        var tileKey = "tile:" + tile.sizeText + ":" + tile.width.toFixed(3) + ":" + tile.height.toFixed(3);
        if (!madeColors[tileKey]) {
            madeColors[tileKey] = makePatternColor(workLayer, tile, color, getLabel("basicPattern." + basicPattern.key) + " " + tile.sizeText);
        }
        var center = targetShape.center;
        var rectangle = drawFilledRectangle(workLayer,
            [center[0] - targetShape.width / 2, center[1] + targetShape.height / 2, center[0] + targetShape.width / 2, center[1] - targetShape.height / 2], madeColors[tileKey]);
        /* タイルは定規の原点を角にして並ぶので、その中心が決めた位置に来るまで柄だけをずらし、オブジェクトの中心で回す
           Tiles start with a corner at the ruler origin; shift only the pattern to its place, then rotate it around the object's center */
        rectangle.translate((center[0] + tile.offset[0] - tile.width / 2) % tile.width, (center[1] + tile.offset[1] - tile.height / 2) % tile.height,
            false, true, false, false);
        if (tile.angle !== 0) rectangle.rotate(tile.angle, false, true, false, false, Transformation.CENTER);
        return fillOutline(workLayer, targetShape, settings.marginPt, rectangle);
    }

    /**
     * 対象の形のパスを、長方形と同じパターンで塗る。拡大・縮小、回転、位置は、カラーごと引き継がれる。長方形は消す
     * @param {Layer} workLayer - 一時レイヤー
     * @param {DotShape} targetShape - 対象の形
     * @param {number} margin - 縁から空ける幅（pt）
     * @param {PathItem} rectangle - パターンで塗った長方形
     * @returns {PageItem} パスか複合パス
     */
    function fillOutline(workLayer, targetShape, margin, rectangle) {
        var outline = drawOutline(workLayer, targetShape, margin);
        getStylePath(outline).fillColor = rectangle.fillColor;
        removeItem(rectangle);
        return outline;
    }

    /**
     * できあがった柄を対象のすぐ前面に置き、対象とグループにする（2回目からは同じグループを使う）
     * @param {PageItem} targetItem - 対象
     * @param {PageItem} art - 柄
     * @param {string} artName - 柄に付ける名前
     * @param {boolean} replacesPattern - 前に作った柄を消すなら true
     * @param {boolean} masksWithOriginal - 対象をクリッピングマスクにするなら true
     * @returns {GroupItem} 対象と柄のグループ
     */
    function attachArt(targetItem, art, artName, replacesPattern, masksWithOriginal) {
        releaseOwnMask(targetItem);
        if (replacesPattern) removeArts(targetItem);
        var wrapper = targetItem.parent;
        if (!isWrapper(wrapper)) {
            wrapper = wrapTarget(targetItem);
        }
        art.name = artName;
        art.note = ART_NOTE;
        moveItem(art, wrapper, ElementPlacement.PLACEATBEGINNING);
        return masksWithOriginal ? maskWrapper(wrapper, targetItem) : wrapper;
    }

    /**
     * 対象と柄をまとめるグループを、対象と同じ重ね順に作り、対象を入れる。入れられなければ、空のグループを残さない
     * @param {PageItem} targetItem - 対象
     * @returns {GroupItem} グループ
     */
    function wrapTarget(targetItem) {
        var wrapper = createItem(function () { return targetItem.parent.groupItems.add(); }, function (group) {
            group.note = WRAPPER_NOTE;
            group.move(targetItem, ElementPlacement.PLACEBEFORE);
        });
        try {
            moveItem(targetItem, wrapper, ElementPlacement.PLACEATEND);
        } catch (e) {
            if (isAlive(wrapper)) removeItem(wrapper);
            throw e;
        }
        return wrapper;
    }

    /**
     * 対象と柄をまとめたグループか
     * @param {PageItem|Layer} container - 調べるもの
     * @returns {boolean} そうなら true
     */
    function isWrapper(container) {
        return container.typename === "GroupItem" && container.note === WRAPPER_NOTE;
    }

    /**
     * 対象と同じグループにある、前に作った柄を消す
     * @param {PageItem} targetItem - 対象
     * @returns {void}
     */
    function removeArts(targetItem) {
        var wrapper = targetItem.parent;
        if (!isWrapper(wrapper)) return;
        for (var i = wrapper.pageItems.length - 1; i >= 0; i--) if (wrapper.pageItems[i].note === ART_NOTE) removeItem(wrapper.pageItems[i]);
    }

    /**
     * 対象を、グループの柄のクリッピングマスクにする。マスクにすると塗りと線が消えるので、付け直す（塗りは柄の背面、線は前面に出る）
     * @param {GroupItem} wrapper - 対象と柄のグループ
     * @param {PageItem} targetItem - 対象
     * @returns {GroupItem} クリップグループ
     */
    function maskWrapper(wrapper, targetItem) {
        var style = readPathStyle(targetItem);
        moveItem(targetItem, wrapper, ElementPlacement.PLACEATBEGINNING);
        var groupedItems = [];
        for (var i = 0; i < wrapper.pageItems.length; i++) groupedItems.push(wrapper.pageItems[i]);
        app.activeDocument.selection = null;
        app.activeDocument.selection = groupedItems;
        app.executeMenuCommand("makeMask");
        /* 中身がシンボルのときは、メニューコマンドが効かない / the command does nothing when the group holds symbols */
        if (!targetItem.parent.clipped) setClippingItem(targetItem.parent, targetItem);
        app.activeDocument.selection = null;
        retryWhileBusy(function () { writePathStyle(targetItem, style); });
        targetItem.parent.note = WRAPPER_NOTE;
        return targetItem.parent;
    }

    /**
     * グループの最前面のオブジェクトを、メニューコマンドを使わずにクリッピングマスクにする。
     * clipped は最前面が複合パスだと設定できないので、仮のパスでマスクにしてから入れ替える
     * @param {GroupItem} group - グループ
     * @param {PageItem} clippingItem - マスクにするパスか複合パス
     * @returns {void}
     */
    function setClippingItem(group, clippingItem) {
        var temporaryPath = createItem(function () { return group.pathItems.rectangle(0, 0, 10, 10); });
        moveItem(temporaryPath, group, ElementPlacement.PLACEATBEGINNING);
        group.clipped = true;
        moveItem(clippingItem, group, ElementPlacement.PLACEATBEGINNING);
        var clippingPaths = clippingItem.typename === "CompoundPathItem" ? clippingItem.pathItems : [clippingItem];
        for (var i = 0; i < clippingPaths.length; i++) clippingPaths[i].clipping = true;
        removeItem(temporaryPath);
    }

    /**
     * 前に実行したときに対象をクリッピングマスクにしていれば、解除して、ふつうのグループ（対象が最背面）に戻す
     * @param {PageItem} targetItem - 対象
     * @returns {void}
     */
    function releaseOwnMask(targetItem) {
        if (!isOwnMask(targetItem)) return;
        var style = readPathStyle(targetItem);
        app.activeDocument.selection = null;
        app.activeDocument.selection = [targetItem.parent];
        app.executeMenuCommand("releaseMask"); /* グループも解かれ、中身が選択される / also dissolves the group and selects its items */
        var releasedItems = [];
        for (var i = 0; i < app.activeDocument.selection.length; i++) releasedItems.push(app.activeDocument.selection[i]);
        app.activeDocument.selection = null;
        try {
            /* ここであきらめると、前の柄がグループの外に残るので、グループごと作り直す / giving up here would leave the old art outside the group */
            var wrapper = retryWhileBusy(function () { return wrapTarget(targetItem); });
            /* 対象が最背面に残るように、後ろのものから順に前へ入れる / from back to front, so the target stays at the back */
            for (var j = releasedItems.length - 1; j >= 0; j--) if (releasedItems[j] !== targetItem) moveItem(releasedItems[j], wrapper, ElementPlacement.PLACEATBEGINNING);
        } finally {
            retryWhileBusy(function () { writePathStyle(targetItem, style); });
        }
    }

    /**
     * パスの塗りと線の設定を読む
     * @param {PageItem} item - パスか複合パス
     * @returns {Object} 設定
     */
    function readPathStyle(item) {
        var stylePath = getStylePath(item);
        var style = { filled: stylePath.filled, stroked: stylePath.stroked };
        if (style.filled) style.fillColor = stylePath.fillColor;
        if (style.stroked) for (var i = 0; i < STROKE_PROPERTIES.length; i++) style[STROKE_PROPERTIES[i]] = stylePath[STROKE_PROPERTIES[i]];
        return style;
    }

    /**
     * パスに塗りと線の設定を付ける
     * @param {PageItem} item - パスか複合パス
     * @param {Object} style - readPathStyle() の結果
     * @returns {void}
     */
    function writePathStyle(item, style) {
        var stylePath = getStylePath(item);
        stylePath.filled = style.filled;
        if (style.filled) stylePath.fillColor = style.fillColor;
        stylePath.stroked = style.stroked;
        if (style.stroked) for (var i = 0; i < STROKE_PROPERTIES.length; i++) stylePath[STROKE_PROPERTIES[i]] = style[STROKE_PROPERTIES[i]];
    }

    /**
     * 対象の塗りを、できあがった柄と同じパターンにする。前に作った柄がグループに残っていなければ、グループも解く
     * @param {PageItem} targetItem - 対象
     * @param {PageItem} art - パターンで塗ったパスか複合パス（消す）
     * @param {boolean} replacesPattern - 前に作った柄を消すなら true
     * @returns {PageItem} 対象、またはそのグループ
     */
    function applyPatternFill(targetItem, art, replacesPattern) {
        releaseOwnMask(targetItem);
        retryWhileBusy(function () {
            if (replacesPattern) removeArts(targetItem);
            getStylePath(targetItem).filled = true;
            getStylePath(targetItem).fillColor = getStylePath(art).fillColor;
        });
        removeItem(art);
        var wrapper = targetItem.parent;
        if (!isWrapper(wrapper)) return targetItem;
        if (wrapper.pageItems.length > 1) return wrapper;
        moveItem(targetItem, wrapper, ElementPlacement.PLACEBEFORE);
        if (isAlive(wrapper)) removeItem(wrapper);
        return targetItem;
    }

    /**
     * パターンの塗りをあとから調整できるように、［変形］の効果を、100%・パターンだけを変形で付ける。
     * 効果は重ねて付くので、付けたものにはタグを付けて、2回目からは何もしない（調整した値も残る）
     * @param {PageItem} item - パターンで塗ったパスか複合パス
     * @returns {void}
     */
    function addPatternTransform(item) {
        for (var i = 0; i < item.tags.length; i++) if (item.tags[i].name === TRANSFORM_TAG) return;
        item.applyEffect("<LiveEffect name='Adobe Transform'><Dict data='R scaleH_Percent 100 R scaleV_Percent 100 R scaleH_Factor 1 R scaleV_Factor 1 " +
            "R moveH_Pts 0 R moveV_Pts 0 R rotate_Degrees 0 R rotate_Radians 0 I numCopies 0 I pinPoint 4 " +
            "B scaleLines 0 B transformPatterns 1 B transformObjects 0 B reflectX 0 B reflectY 0 B randomize 0 '/></LiveEffect>");
        item.tags.add().name = TRANSFORM_TAG;
    }

    /**
     * オブジェクトが残っているか（空になったグループは、自動で消えることがある）
     * @param {PageItem} item - 調べるオブジェクト
     * @returns {boolean} 残っていれば true
     */
    function isAlive(item) {
        try {
            return item.typename !== undefined && item.pageItems.length === 0;
        } catch (e) {
            return false;
        }
    }

    /**
     * オブジェクトの塗りを背景色にする
     * @param {PageItem} targetItem - 対象
     * @param {Color|null} backgroundColor - カラー。null なら塗りなし
     * @returns {void}
     */
    function applyBackground(targetItem, backgroundColor) {
        var filledPath = getStylePath(targetItem);
        filledPath.filled = (backgroundColor !== null);
        if (backgroundColor) filledPath.fillColor = backgroundColor;
    }

    /**
     * オブジェクトを作って設定する。失敗したオブジェクトに同じ操作をくり返しても失敗が続き、すぐに消すと次に作ったものも失敗しやすいので、
     * 残したまま新しいものを作り直し、できてから消す
     * @param {function(): PageItem} create - オブジェクトを作る処理
     * @param {function(PageItem): void} [setUp] - 作ったオブジェクトを設定する処理
     * @returns {PageItem} できたオブジェクト
     */
    function createItem(create, setUp) {
        var failedItems = [];
        var createdItem = retryWhileBusy(function () {
            var item = create();
            try {
                if (setUp) setUp(item);
            } catch (e) {
                failedItems.push(item);
                throw e;
            }
            return item;
        });
        for (var i = 0; i < failedItems.length; i++) removeItem(failedItems[i]);
        return createdItem;
    }

    /**
     * オブジェクトを消す。失敗したらやり直す
     * @param {PageItem} item - オブジェクト
     * @returns {void}
     */
    function removeItem(item) {
        retryWhileBusy(function () { item.remove(); });
    }

    /**
     * オブジェクトを移す。失敗したらやり直す
     * @param {PageItem} item - オブジェクト
     * @param {PageItem|Layer} destination - 移す先
     * @param {ElementPlacement} placement - 位置
     * @returns {void}
     */
    function moveItem(item, destination, placement) {
        retryWhileBusy(function () { item.move(destination, placement); });
    }

    /**
     * 処理を実行する。Illustrator は、正しい操作でもときどき失敗する（図形を続けて作ったり消したりすると起きる）ので、そのときはやり直す
     * @param {function(number): *} work - 処理（何回目かを受け取る。途中で止まっても、はじめからやり直せるもの）
     * @returns {*} 処理の戻り値
     */
    function retryWhileBusy(work) {
        for (var attempt = 1; ; attempt++) {
            try {
                return work(attempt);
            } catch (e) {
                if (attempt >= MAX_ATTEMPTS || (e.number !== LAYER_BUSY_ERROR && !BUSY_ERROR_PATTERN.test(String(e.message)))) throw e;
                $.sleep(RETRY_WAIT_MS);
            }
        }
    }

    /**
     * いちばん手前に一時レイヤーを作って処理し、終わったらレイヤーを消して、作業中のレイヤーと警告の設定を元に戻す
     * @param {Document} targetDocument - 対象のドキュメント
     * @param {Function} work - 処理（一時レイヤーと、一時レイヤーを新しいものに替える関数を渡す）
     * @returns {*} work の戻り値
     */
    function withWorkLayer(targetDocument, work) {
        var previousLayer = targetDocument.activeLayer;
        var previousInteraction = app.userInteractionLevel;
        app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;
        /* 失敗したレイヤーは、すぐに消すと次も失敗しやすいので、最後にまとめて消す / failed layers are removed at the end; removing them at once invites more failures */
        var workLayers = [];

        /**
         * 新しい一時レイヤーを、いちばん手前に作る
         * @returns {Layer} 一時レイヤー
         */
        function addWorkLayer() {
            var workLayer = retryWhileBusy(function () { return targetDocument.layers.add(); });
            workLayers.push(workLayer);
            return workLayer;
        }

        try {
            return work(addWorkLayer(), addWorkLayer);
        } finally {
            for (var i = workLayers.length - 1; i >= 0; i--) {
                try {
                    removeItem(workLayers[i]);
                } catch (e) { /* 消せなくても、設定は元に戻す / restore the settings below even if a layer stays */ }
            }
            targetDocument.activeLayer = previousLayer;
            app.userInteractionLevel = previousInteraction;
        }
    }

    /**
     * すべての対象に柄を入れる
     * @param {Document} targetDocument - 対象のドキュメント
     * @param {Array<PageItem>} targetItems - 対象
     * @param {Array<DotShape>} targetShapes - 対象の形
     * @param {{settings: FillSettings, source: PatternSource}} fillOptions - ダイアログボックスで選んだ内容
     * @param {Array<Object>} colorChoices - 基本パターンに使えるカラー
     * @returns {boolean} 1つでも柄を入れられたら true
     */
    function fillTargets(targetDocument, targetItems, targetShapes, fillOptions, colorChoices) {
        var settings = fillOptions.settings;
        var source = fillOptions.source;
        var basicPattern = getBasicPattern(source, findPatternIndex(source, settings.patternName), settings.symbolLayout);
        var makesSwatch = basicPattern !== null && usesSwatch(basicPattern, settings);
        var basicColor = colorChoices[findColorIndex(colorChoices, settings.colorName)].color;
        var madeColors = {};
        var fillsClearParts = settings.fillsClearParts && basicPattern !== null && !basicPattern.isSymbol;
        var clearPartColor = null;
        if (fillsClearParts) clearPartColor = (settings.backgroundName && findBackgroundColor(colorChoices, settings.backgroundName)) || createLightColor(basicColor, CLEAR_PART_TONE);
        /* 負のマージンでは、元のオブジェクトをマスクにすると、はみ出した分が切れるので、複製にする。スウォッチと透過部分の図形は、どちらも対象の形にできているので、マスクはいらない
           With a negative margin, masking with the original would cut the overhang, so use a copy. A swatch with shapes behind it already has the shape of the object */
        var appliesToOriginal = settings.appliesToOriginal && !expandsToPaths(basicPattern, settings) && !(settings.marginPt < 0) && !(fillsClearParts && makesSwatch);
        var fillsOriginal = appliesToOriginal && isPatternFill(basicPattern, settings) && !(settings.marginPt > 0);
        var masksWithOriginal = appliesToOriginal && !fillsOriginal;
        var shapesByTarget = null;
        if (basicPattern && !isLinePattern(basicPattern) && (!makesSwatch || fillsClearParts)) {
            shapesByTarget = computeShapes(targetShapes, basicPattern, settings);
            if (!shapesByTarget) return false;
        }
        var artName = basicPattern && !basicPattern.isSymbol ? getLabel("basicPattern." + basicPattern.key) : settings.patternName;
        var wrappers = [];
        var emptyCount = 0;
        var failedCount = 0;
        var firstError = "";
        var progress = createProgressWindow();
        try {
            withWorkLayer(targetDocument, function (workLayer, renewWorkLayer) {
                var patternColor = basicPattern ? null : retryWhileBusy(function (attempt) {
                    if (attempt > 1) workLayer = renewWorkLayer();
                    return bringPatternColor(source, settings.patternName, workLayer);
                });
                for (var i = 0; i < targetItems.length; i++) {
                    progress.update(getLabel("progress.making", { current: i + 1, total: targetItems.length }));
                    if (shapesByTarget && shapesByTarget[i].length === 0) {
                        emptyCount++;
                        continue;
                    }
                    try {
                        wrappers.push(retryWhileBusy(function (attempt) {
                            /* 同じレイヤーのままだと失敗が続くことがあるので、新しいレイヤーでやり直す / a failing layer may keep failing, so start over on a new one */
                            if (attempt > 1) workLayer = renewWorkLayer();
                            var art;
                            if (makesSwatch) {
                                art = buildSwatchArt(workLayer, basicPattern, settings, targetShapes[i], basicColor, madeColors);
                            } else if (basicPattern) {
                                art = buildBasicArt(workLayer, basicPattern, settings, targetShapes[i], shapesByTarget ? shapesByTarget[i] : null, basicColor, masksWithOriginal);
                            } else {
                                art = buildPatternArt(workLayer, settings, targetShapes[i], patternColor);
                            }
                            if (fillsOriginal) {
                                var filledItem = applyPatternFill(targetItems[i], art, settings.appliesToOriginal);
                                retryWhileBusy(function () { addPatternTransform(targetItems[i]); });
                                return filledItem;
                            }
                            if (isPatternFill(basicPattern, settings)) addPatternTransform(art);
                            if (fillsClearParts) {
                                var clearParts = buildClearParts(renewWorkLayer(), basicPattern, settings, targetShapes[i], shapesByTarget ? shapesByTarget[i] : null, clearPartColor);
                                if (clearParts) art = groupWithClearParts(workLayer, art, clearParts, artName);
                            }
                            return attachArt(targetItems[i], art, artName, settings.appliesToOriginal, masksWithOriginal);
                        }));
                        if (!fillsOriginal && basicPattern && settings.backgroundName && (!fillsClearParts || settings.backgroundName === NO_BACKGROUND)) {
                            retryWhileBusy(function () { applyBackground(targetItems[i], findBackgroundColor(colorChoices, settings.backgroundName)); });
                        }
                    } catch (e) {
                        failedCount++;
                        if (!firstError) firstError = e.message;
                        workLayer = renewWorkLayer();
                    }
                }
            });
        } catch (e2) {
            failedCount = targetItems.length;
            firstError = e2.message;
        } finally {
            progress.close();
        }
        retryWhileBusy(function () { targetDocument.selection = wrappers.length > 0 ? wrappers : targetItems; });
        if (failedCount > 0) alert(getLabel("alert.fillFailed", { count: failedCount, message: firstError }));
        if (emptyCount > 0) alert(getLabel("alert.noShapeFits", { count: emptyCount }));
        return wrappers.length > 0;
    }

    /**
     * 背景色のカラーを探す
     * @param {Array<Object>} colorChoices - 使えるカラー
     * @param {string} backgroundName - スウォッチ名、または NO_BACKGROUND
     * @returns {Color|null} カラー。塗りなしなら null
     */
    function findBackgroundColor(colorChoices, backgroundName) {
        for (var i = 0; i < colorChoices.length; i++) if (colorChoices[i].name === backgroundName) return colorChoices[i].color;
        return null;
    }

    /**
     * 実行結果と同じ大きさ・位置・設定のプレビューの画像を作り、source.rendered に入れる（失敗したら知らせて何もしない）。
     * パターンの始まる位置はドキュメントでの位置で決まるので、対象と同じ場所に長方形を敷いて描き、写してから消す。
     * 下にあるオブジェクトが写らないよう透明にはできないので、長方形の色を変えて、プレビューの背景の数だけ写す
     * @param {Document} targetDocument - 対象のドキュメント
     * @param {PatternSource} source - 参照元
     * @param {FillSettings} settings - 設定
     * @param {DotShape} targetShape - 対象の形
     * @param {Folder} sampleFolder - 画像を置くフォルダー
     * @returns {void}
     */
    function renderPreview(targetDocument, source, settings, targetShape, sampleFolder) {
        var area = createOverflowArea(targetShape, settings);
        var imagePathBase = sampleFolder.fsName + "/render-" + new Date().getTime();
        var imagePaths = {};
        var resolution = Math.min(PREVIEW_RENDER_MAX_RESOLUTION, Math.max(18, Math.round(72 * PREVIEW_RENDER_PIXELS / Math.max(area.width, area.height))));
        var wasSaved = targetDocument.saved;
        var swatchNames = listSwatchNames(targetDocument);
        var progress = createProgressWindow();
        progress.update(getLabel("progress.rendering"));
        try {
            withWorkLayer(targetDocument, function (workLayer, renewWorkLayer) {
                retryWhileBusy(function (attempt) {
                    if (attempt > 1) workLayer = renewWorkLayer();
                    var patternColor = bringPatternColor(source, settings.patternName, workLayer);
                    var backing = drawFilledRectangle(workLayer, [targetShape.center[0] - area.width / 2, targetShape.center[1] + area.height / 2,
                        targetShape.center[0] + area.width / 2, targetShape.center[1] - area.height / 2], createBackdropColor(targetDocument, PREVIEW_BACKDROPS[0].color));
                    drawPatternRectangle(workLayer, area, targetShape.center, patternColor, settings);
                    for (var i = 0; i < PREVIEW_BACKDROPS.length; i++) {
                        backing.fillColor = createBackdropColor(targetDocument, PREVIEW_BACKDROPS[i].color);
                        imagePaths[PREVIEW_BACKDROPS[i].key] = captureItem(targetDocument, backing, imagePathBase + "-" + PREVIEW_BACKDROPS[i].key + ".png", resolution);
                    }
                });
            });
            source.rendered = {
                key: getRenderKey(settings.patternName, settings.scale, settings.angle, settings.marginPt),
                paths: imagePaths, size: [area.width, area.height]
            };
        } catch (e) {
            alert(getLabel("alert.renderFailed", { message: e.message }));
        } finally {
            removeAddedSwatches(targetDocument, swatchNames);
            if (wasSaved) targetDocument.saved = true;
            progress.close();
        }
    }

    /**
     * プレビューの背景の色を、ドキュメントのカラーモードのカラーにする
     * @param {Document} targetDocument - ドキュメント
     * @param {Array<number>} color - 色（ScriptUI の [赤, 緑, 青, 不透明度]、0〜1）
     * @returns {RGBColor|CMYKColor} カラー
     */
    function createBackdropColor(targetDocument, color) {
        var rgbValues = [Math.round(color[0] * 255), Math.round(color[1] * 255), Math.round(color[2] * 255)];
        if (targetDocument.documentColorSpace === DocumentColorSpace.RGB) {
            var rgbColor = new RGBColor();
            rgbColor.red = rgbValues[0];
            rgbColor.green = rgbValues[1];
            rgbColor.blue = rgbValues[2];
            return rgbColor;
        }
        var cmykValues = app.convertSampleColor(ImageColorSpace.RGB, rgbValues, ImageColorSpace.CMYK, ColorConvertPurpose.previewpurpose);
        var cmykColor = new CMYKColor();
        cmykColor.cyan = cmykValues[0];
        cmykColor.magenta = cmykValues[1];
        cmykColor.yellow = cmykValues[2];
        cmykColor.black = cmykValues[3];
        return cmykColor;
    }

    /**
     * スウォッチの名前を集める
     * @param {Document} targetDocument - ドキュメント
     * @returns {Object} 名前をキーにした一覧
     */
    function listSwatchNames(targetDocument) {
        var swatchNames = {};
        for (var i = 0; i < targetDocument.swatches.length; i++) swatchNames["name:" + targetDocument.swatches[i].name] = true;
        return swatchNames;
    }

    /**
     * プレビューのために増えたパターンスウォッチを消す
     * @param {Document} targetDocument - ドキュメント
     * @param {Object} swatchNames - 増える前の listSwatchNames() の結果
     * @returns {void}
     */
    function removeAddedSwatches(targetDocument, swatchNames) {
        for (var i = targetDocument.swatches.length - 1; i >= 0; i--) {
            var swatch = targetDocument.swatches[i];
            if (!swatchNames["name:" + swatch.name] && swatch.color.typename === "PatternColor") swatch.remove();
        }
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 対象を確かめ、パターンを選んでもらい、柄を入れる
     * @returns {void}
     */
    function main() {
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }
        var targetDocument = app.activeDocument;
        /* 文字を選択しているときの selection は配列でない / the selection is not an array while text is being edited */
        var targetItems = targetDocument.selection instanceof Array ? retryWhileBusy(function () { return collectTargetItems(targetDocument.selection); }) : [];
        /* 何も選択していなければ、現在のアートボードを対象にする。選択はあるのに対象がないときは知らせる / with nothing selected, fill the current artboard; otherwise say that the selection cannot be filled */
        var usesArtboard = targetItems.length === 0 && hasNoSelection(targetDocument);
        if (targetItems.length === 0 && !usesArtboard) {
            alert(getLabel("alert.noTarget"));
            return;
        }
        if (usesArtboard && !isLayerEditable(targetDocument.activeLayer)) {
            alert(getLabel("alert.layerNotEditable"));
            return;
        }
        var previousCoordinates = app.coordinateSystem;
        app.coordinateSystem = CoordinateSystem.DOCUMENTCOORDINATESYSTEM;
        try {
            runWithTargets(targetDocument, targetItems, usesArtboard);
        } finally {
            app.coordinateSystem = previousCoordinates;
        }
    }

    /**
     * ダイアログボックスで設定を決めてもらい、マージンが大きすぎる対象を除いて柄を入れる
     * @param {Document} targetDocument - 対象のドキュメント
     * @param {Array<PageItem>} targetItems - 対象（アートボードのときは空）
     * @param {boolean} usesArtboard - 現在のアートボードを対象にするなら true
     * @returns {void}
     */
    function runWithTargets(targetDocument, targetItems, usesArtboard) {
        var targetShapes = usesArtboard ? [readArtboardShape(targetDocument)] : [];
        for (var i = 0; i < targetItems.length; i++) targetShapes.push(retryWhileBusy(function () { return readTargetShape(targetItems[i]); }));
        var colorChoices = retryWhileBusy(function () { return collectColorChoices(targetDocument); });
        var settingsStore = createSettingsStore(SCRIPT_NAME, "persistent");
        var savedSettings = settingsStore.load(createDefaultSettings());
        savedSettings.randomSeed = createRandomSeed();
        var fillOptions = askFillOptions(targetDocument, savedSettings, colorChoices, targetShapes[0]);
        if (!fillOptions) return;
        settingsStore.save(fillOptions.settings);
        if (usesArtboard) {
            fillArtboard(targetDocument, targetShapes[0], fillOptions, colorChoices);
            return;
        }

        var roomyItems = [];
        var roomyShapes = [];
        for (var j = 0; j < targetItems.length; j++) {
            if (fillOptions.settings.marginPt > 0 && !hasRoomInside(targetShapes[j], fillOptions.settings.marginPt)) continue;
            roomyItems.push(targetItems[j]);
            roomyShapes.push(targetShapes[j]);
        }
        if (roomyItems.length < targetItems.length) alert(getLabel("alert.marginTooLarge", { count: targetItems.length - roomyItems.length }));
        if (roomyItems.length > 0) fillTargets(targetDocument, roomyItems, roomyShapes, fillOptions, colorChoices);
    }

    /**
     * 何も選択していないか（文字の編集中は、選択していることにする）
     * @param {Document} targetDocument - 対象のドキュメント
     * @returns {boolean} 選択がなければ true
     */
    function hasNoSelection(targetDocument) {
        var selectedItems = targetDocument.selection;
        return !selectedItems || (selectedItems instanceof Array && selectedItems.length === 0);
    }

    /**
     * レイヤーに描けるか（親のレイヤーも、ロックと非表示を調べる）
     * @param {Layer} layer - レイヤー
     * @returns {boolean} 描けるなら true
     */
    function isLayerEditable(layer) {
        for (var container = layer; container && container.typename === "Layer"; container = container.parent) {
            if (container.locked || !container.visible) return false;
        }
        return true;
    }

    /**
     * 現在のアートボードの形を DotShape にする
     * @param {Document} targetDocument - 対象のドキュメント
     * @returns {DotShape} 長方形（pt）
     */
    function readArtboardShape(targetDocument) {
        var bounds = targetDocument.artboards[targetDocument.artboards.getActiveArtboardIndex()].artboardRect;
        var artboardShape = createRectangleShape(bounds[2] - bounds[0], bounds[1] - bounds[3]);
        var halfWidth = artboardShape.width / 2;
        var halfHeight = artboardShape.height / 2;
        var corners = [[-halfWidth, halfHeight], [halfWidth, halfHeight], [halfWidth, -halfHeight], [-halfWidth, -halfHeight]];
        var nodes = [];
        for (var i = 0; i < corners.length; i++) nodes.push(createNode(corners[i], corners[i], corners[i]));
        artboardShape.contours = [nodes];
        artboardShape.center = [(bounds[0] + bounds[2]) / 2, (bounds[1] + bounds[3]) / 2];
        return artboardShape;
    }

    /**
     * アートボードと同じ大きさの長方形（塗り・線なし）を現在のレイヤーの最背面に作り、柄を入れる。入れられなければ、長方形を残さない
     * @param {Document} targetDocument - 対象のドキュメント
     * @param {DotShape} artboardShape - readArtboardShape() の結果
     * @param {{settings: FillSettings, source: PatternSource}} fillOptions - ダイアログボックスで選んだ内容
     * @param {Array<Object>} colorChoices - 基本パターンに使えるカラー
     * @returns {void}
     */
    function fillArtboard(targetDocument, artboardShape, fillOptions, colorChoices) {
        if (fillOptions.settings.marginPt > 0 && !hasRoomInside(artboardShape, fillOptions.settings.marginPt)) {
            alert(getLabel("alert.marginTooLarge", { count: 1 }));
            return;
        }
        var layer = targetDocument.activeLayer;
        var rectangle = createItem(function () {
            return layer.pathItems.rectangle(artboardShape.center[1] + artboardShape.height / 2, artboardShape.center[0] - artboardShape.width / 2, artboardShape.width, artboardShape.height);
        }, function (path) {
            path.filled = false;
            path.stroked = false;
            path.move(layer, ElementPlacement.PLACEATEND);
        });
        if (!fillTargets(targetDocument, [rectangle], [artboardShape], fillOptions, colorChoices)) removeItem(rectangle);
    }

    /**
     * ダイアログボックスで選んでもらう。まだ読んでいない参照元を選んだときは、読み込んでから開き直す。
     * ドキュメントの見本の画像は終わったら消す
     * @param {Document} targetDocument - 対象のドキュメント
     * @param {FillSettings} settings - 設定（選んだ内容を書き戻す）
     * @param {Array<Object>} colorChoices - 基本パターンに使えるカラー
     * @param {DotShape} targetShape - プレビューに使うオブジェクトの形
     * @returns {{settings: FillSettings, source: PatternSource}|null} 選んだ内容。キャンセルなら null
     */
    function askFillOptions(targetDocument, settings, colorChoices, targetShape) {
        var patternSources = createPatternSources();
        var currentSource = patternSources[0];
        var sampleFolder = new Folder(Folder.temp.fsName + "/" + SCRIPT_NAME + "-" + new Date().getTime());
        sampleFolder.create();

        /**
         * 参照元を選んだ状態にする（必要なら読み込む）。読み込めなければ今のまま
         * @param {PatternSource} source - 参照元
         * @param {string} [preferredKey] - 読み込んだあとにあれば選ぶキー
         * @returns {void}
         */
        function switchSource(source, preferredKey) {
            if (!source.patterns) {
                var loaded = loadPatternSource(patternSources, source, sampleFolder);
                if (!loaded) return;
                patternSources = loaded.sources;
                source = findSourceByKey(patternSources, preferredKey) || loaded.source;
            }
            currentSource = source;
        }

        try {
            /* 前回の参照元から始める。ドキュメントのパターンは見本を作り直すので、待たせずに基本パターンから
               Start from the last source; samples of document patterns are made anew, so start from the basic patterns instead of waiting */
            var previousSource = findSourceByKey(patternSources, settings.sourceKey);
            var canLoad = previousSource && previousSource.kind !== "openDocuments" && (previousSource.kind !== "symbols" || targetDocument.symbols.length > 0);
            if (canLoad) switchSource(previousSource, settings.sourceKey);

            while (true) {
                var answer = showOptionsDialog(patternSources, currentSource, settings, colorChoices, targetShape);
                if (answer.result === 1) return { settings: settings, source: answer.source };
                if (answer.result === RENDER_RESULT) {
                    renderPreview(targetDocument, answer.source, settings, targetShape, sampleFolder);
                    currentSource = answer.source;
                    continue;
                }
                if (answer.result !== RELOAD_RESULT) return null;
                currentSource = findSourceByKey(patternSources, settings.sourceKey) || currentSource;
                switchSource(answer.source);
            }
        } finally {
            var sampleFiles = sampleFolder.getFiles("*.png");
            for (var i = 0; i < sampleFiles.length; i++) sampleFiles[i].remove();
            sampleFolder.remove();
        }
    }

    main();
})();
