#target illustrator
#targetengine "RectangleToArrowEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.RectangleToArrow
Meta-Default-language=ja
Name=長方形を矢印に置き換え
Name[en]=Turn rectangles into arrows
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.7.6
Release-Date=2026-10-10
Tags=stroke,線,table,表
X-com.swwwitch-Script-Name=RectangleToArrow
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RectangleToArrow.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RectangleToArrow.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n789072361c12
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/stroke-table/RectangleToArrow.jsx
Description-BEGIN
[ja]
選択中の長方形や罫線（回転・斜めも可）を、その範囲いっぱいの矢印に置き換えます。
種類は塗り・ホームベース・線（線端なし／丸型線端）の4つで、太さ・高さ・角度をプレビューで確認しながら調整できます。
[en]
Turns each selected rectangle or rule (rotated or slanted ones too) into an arrow that fills its bounds.
Choose Fill, Pentagon, or Stroke (butt or round cap), and adjust the thickness, height and angle with a live preview.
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
    "Version": "1.7.6",
    "Name": "長方形を矢印に置き換え",
    "X-com.swwwitch-Script-Name": "RectangleToArrow",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RectangleToArrow.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RectangleToArrow.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n789072361c12",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/stroke-table/RectangleToArrow.jsx"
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
    // 基本設定 / Settings
    // =========================================
    var DEFAULT_FILL_PERCENT = 45;  /* 塗りの矢印の軸の太さの初期値（短辺に対する％） / initial shaft thickness of the filled arrow (% of the short side) */
    var DEFAULT_LINE_PERCENT = 15;  /* 線の矢印の線幅の初期値（1つ目の対象の短辺に対する％を線の単位に換算） / initial stroke width of the stroked arrow (% of the first target's short side, in stroke units) */
    var DEFAULT_HEIGHT_PERCENT = 100; /* 矢印の高さ（矢じりの幅）の初期値（短辺に対する％） / initial arrow height, i.e. head width (% of the short side) */
    var DEFAULT_TIP_ANGLE = 45;     /* 塗り・ホームベースの先端の角度の初期値（度。軸に対する斜辺の角度で、45° で直角の先端） / initial tip angle of the fill and pentagon types (degrees between the axis and a slanted side; 45 gives a right-angled tip) */
    var LINE_SIDE_RATIO = 1 / 4;    /* 罫線（直線）を矢印にするときの短辺（線の長さに対する比率） / short side used for a rule (relative to its length) */
    var HEAD_RATIO = 1 / 2;         /* 矢じりの長さ（短辺に対する比率。1/2 で直角の矢じり） / head length relative to the short side (1/2 gives a right-angled head) */
    var ENABLE_PATH_CLEANUP = true; /* 分割後のパス整形（丸型線端・ラウンド結合の円弧の作り直し）を行うか / whether to rebuild the round arcs after expanding */
    var ARC_CENTER_TOLERANCE_RATIO = 0.01; /* 分割後の整形で、アンカーが線の頂点から半径のこの比率以内の距離ずれていても、その頂点を中心とする円弧とみなす / after expanding, anchors within this ratio of the radius count as lying on a vertex's circle */
    var ARC_SPLIT_ALLOWANCE = 0.05; /* 分割後の整形で、円弧を90°ごとに分けるときに許す超過（90°に対する比率。約4.5°） / overshoot allowed before an arc gets one more 90° piece (ratio of 90°, about 4.5°) */
    var WHITE_EDGE_RATIO = 1 / 10;  /* 塗りの白フチのオフセットの初期値（1つ目の対象の短辺に対する比率。線は線幅の1/2） / initial white outline offset for the fill types (ratio of the first target's short side; half the stroke width for strokes) */
    var WHITE_EDGE_JOIN_TYPES = ["miter", "round"]; /* 白フチの角の形状の並び（ラジオボタンの順） / white outline joins in radio button order */
    /* 白フチの角の形状は種類で決める（線（丸型線端）はラウンド、ほかはマイター。種類を変えると選び直す） / the white outline join follows the type (round for Stroke (Round Cap), miter otherwise; reset on type change) */
    var TIP_ADJUST_RATIO = 1 / 10;  /* 先端補正で、軸の矢じり側の端を縮める量（線幅に対する比率） / how far the tip adjustment pulls the shaft back from each head (relative to the stroke width) */

    var TOLERANCE = 0.001;          /* 座標比較の許容値（pt） / tolerance for coordinate comparison (pt) */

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
            title: { ja: "長方形を矢印に", en: "Rectangle to Arrow" }
        },
        panel: {
            arrowType: { ja: "種類", en: "Type" },
            options: { ja: "オプション", en: "Options" },
            whiteEdge: { ja: "白フチ", en: "White Outline" }
        },
        radio: {
            squareAxis: {
                horizontal: { ja: "水平", en: "Horizontal" },
                vertical: { ja: "垂直", en: "Vertical" }
            },
            whiteEdgeJoin: {
                miter: { ja: "マイター", en: "Miter" },
                round: { ja: "ラウンド", en: "Round" }
            }
        },
        checkbox: {
            whiteEdge: { ja: "白フチ", en: "White Outline" },
            expandAppearance: { ja: "分割・拡張", en: "Expand Appearance" }
        },
        fieldLabel: {
            thickness: { ja: "太さ", en: "Thickness" },
            height: { ja: "高さ", en: "Height" },
            tipAngle: { ja: "角度", en: "Angle" },
            squareAxis: { ja: "方向", en: "Direction" },
            whiteEdgeOffset: { ja: "オフセット", en: "Offset" },
            whiteEdgeJoin: { ja: "角の形状", en: "Joins" }
        },
        button: {
            arrowType: {
                fill: { ja: "塗り", en: "Fill" },
                pentagon: { ja: "ホームベース", en: "Pentagon" },
                line: { ja: "線（線端なし）", en: "Stroke (Butt Cap)" },
                roundLine: { ja: "線（丸型線端）", en: "Stroke (Round Cap)" }
            },
            ok: { ja: "OK", en: "OK" },
            cancel: { ja: "キャンセル", en: "Cancel" },
            outlineView: { ja: "アウトライン表示", en: "Outline" }
        },
        tooltip: {
            outlineView: {
                ja: "アウトライン表示とプレビュー表示を切り替えます（表示メニューの［アウトライン］と同じ）。閉じるときは開いたときの表示に戻します。",
                en: "Toggles between Outline and Preview (same as View > Outline). The view returns to how it was when the dialog box closes."
            },
            arrowType: {
                fill: { ja: "塗りの矢印にします。先端の角度は［角度］で指定します。", en: "Makes a filled arrow. Set the tip angle with Angle." },
                pentagon: {
                    ja: "長方形の一端をとがらせた、塗りのホームベース型にします。先端の角度は［角度］で指定します。",
                    en: "Makes a filled pentagon by pointing one end of the rectangle. Set the tip angle with Angle."
                },
                line: {
                    ja: "軸の直線とくの字の矢じりを、線端なし・マイター結合の線で組み、［パスのアウトライン］と［パスファインダー（合体）］の効果で1つの形にします。",
                    en: "Builds the arrow from a straight shaft and a chevron head with butt caps and miter joins, merged with the Outline Stroke and Pathfinder (Add) effects."
                },
                roundLine: {
                    ja: "軸の直線とくの字の矢じりを、丸型線端・ラウンド結合の線で組み、［パスのアウトライン］と［パスファインダー（合体）］の効果で1つの形にします。",
                    en: "Builds the arrow from a straight shaft and a chevron head with round caps and round joins, merged with the Outline Stroke and Pathfinder (Add) effects."
                }
            },
            reverse: {
                ja: "option（Alt）＋クリックで矢印の向きを逆にします。",
                en: "Option-click (Alt-click) to reverse the arrow's direction."
            },
            bothEnds: {
                ja: "⌘＋option（Ctrl＋Alt）＋クリックで両矢印にします。",
                en: "Command-Option-click (Ctrl-Alt-click) for a double-headed arrow."
            },
            bothEndsToggle: {
                ja: "両矢印にします（種類のボタンを ⌘＋option（Ctrl＋Alt）＋クリックしても切り替わります）。",
                en: "Makes a double-headed arrow (also toggled by Command-Option-clicking (Ctrl-Alt-clicking) a type button)."
            },
            reverseToggle: {
                ja: "矢印の向きを逆にします（種類のボタンを option（Alt）＋クリックしても切り替わります）。両矢印のときは使えません。",
                en: "Reverses the arrow's direction (also toggled by Option-clicking (Alt-clicking) a type button). Not available for double-headed arrows."
            },
            thickness: {
                ja: "塗りは軸の太さを長方形の短辺に対する％で、線は線幅を線の単位（環境設定）で指定します。値は塗りと線で別々に覚えます（線の2種類は共通）。ホームベースでは使いません。",
                en: "Shaft thickness as a percentage of the rectangle's short side (fill), or stroke width in the stroke units set in Preferences (stroke). Fill and stroke keep separate values; both stroke types share one. Not used for the pentagon."
            },
            height: {
                ja: "矢印の高さ（矢じりの幅）を、長方形の短辺に対する％で指定します。軸の太さ・線幅は変わりません（塗りの軸は高さより太くなりません）。塗りと線の3種類で共通で、ホームベースでは使いません。",
                en: "Arrow height (head width) as a percentage of the rectangle's short side. The shaft thickness and stroke width stay the same (a filled shaft is never wider than the height). Shared by the fill and stroke types; not used for the pentagon."
            },
            tipAngle: {
                ja: "塗りの矢じりとホームベースの先端の角度を、軸に対する斜辺の角度で指定します（1〜89°。45° で直角の先端）。塗りとホームベースで共通で、線では使いません。長方形が短くて収まらないときは、先端が鈍くなります。",
                en: "Tip angle of the filled arrowhead and the pentagon, measured between the axis and a slanted side (1–89°; 45° gives a right-angled tip). Shared by the fill and pentagon types; not used for strokes. When the rectangle is too short for it, the tip becomes blunter."
            },
            squareAxis: {
                ja: "正方形を水平・垂直のどちらの矢印にするかを選びます。長方形は長辺、罫線は線の向きで決まるので変わりません。正方形が選択されていないときは使えません。",
                en: "Choose whether squares become horizontal or vertical arrows. Rectangles follow their long side and rules their own direction, so they are unaffected. Not available when no square is selected."
            },
            whiteEdge: {
                ja: "矢印の背面に白い複製を置き、［パスのオフセット］効果で白いフチにします。線の2種類では、分割・拡張したパスに付けるので［先端補正］と［分割・拡張］もオンになります。",
                en: "Places a white copy behind the arrow and turns it into a white outline with the Offset Path effect. For the stroke types it goes on the expanded path, so Adjust Tips and Expand Appearance are turned on too."
            },
            whiteEdgeOffset: {
                ja: "白フチの幅（［パスのオフセット］の値）を定規の単位で指定します。初期値は、線の2種類では線幅の1/2、塗りとホームベースでは1つ目の対象の短辺の1/10です。",
                en: "White outline width (the Offset Path amount) in ruler units. Starts at half the stroke width for the stroke types, or 1/10 of the first target's short side for Fill and Pentagon."
            },
            whiteEdgeJoin: { ja: "白フチの角の形状（［パスのオフセット］の角の形状）を選びます。", en: "Corner shape of the white outline (the Offset Path joins)." },
            expandAppearance: {
                ja: "確定時に［アピアランスを分割］し、効果のない1つのパスにします。曲線の部分は90°以下の円弧に置き換えて、アンカーポイントを減らします。あわせて、軸の矢じり側の端を線幅の1/10だけ短くし、矢じりの線と重ならないようにします（先端補正。これだけはプレビューにも出ます）。線の2種類で使います。",
                en: "Expands the appearance on OK, leaving a single path with no effects. Curved parts are rebuilt as arcs of 90° or less to reduce anchor points. The shaft is also pulled back from each arrowhead by 1/10 of the stroke width so it does not overlap the head's stroke (tip adjustment; this part shows in the preview). Used by the stroke types."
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
        alert: {
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            noRectangle: {
                ja: "長方形または直線が選択されていません（角丸の長方形・曲線は対象外です）。",
                en: "No rectangles or straight lines are selected (rounded rectangles and curves are not supported)."
            }
        }
    };

    // =========================================
    // レイアウト / Layout
    // =========================================
    var FIELD_CHARACTERS = 5;            /* 太さの入力欄の幅（文字数） / width of the thickness field (characters) */
    var LABEL_WIDTH = 40;                /* 項目名の幅（右揃え） / label width (right-aligned) */
    var WHITE_EDGE_LABEL_WIDTH = 70;     /* ［白フチ］パネルの項目名の幅（右揃え） / label width in the White Outline panel (right-aligned) */
    var TYPE_ICON_SIZE = [96, 32];       /* 種類のボタンの大きさ / arrow type button size */
    var TYPE_ICON_INSET = 5;             /* 種類のボタンの枠と絵の間（px） / gap between a type button's frame and its drawing */
    var TYPE_ICON_SPACING = 6;           /* 種類のボタンどうしの縦の間隔 / vertical spacing between type buttons */
    var SQUARE_AXIS_RADIO_SPACING = 10;  /* 方向のラジオボタンどうしの間隔 / spacing between the square axis radios */
    var WHITE_EDGE_JOIN_RADIO_SPACING = 4; /* 白フチの角の形状のラジオボタンどうしの縦の間隔 / vertical spacing between the white outline join radios */
    var DIRECTION_TOGGLE_TOP_MARGIN = 5; /* 両矢印・反転のアイコンの上に、種類のボタンどうしの間隔より足す余白 / extra space above the double-headed and reverse icons, beyond the type button spacing */
    var DIRECTION_TOGGLE_SIZE = [30, 30]; /* 両矢印・反転のアイコンの大きさ / double-headed and reverse icon size */
    var LINK_CHAIN_RATIO = 0.8;          /* リンクアイコンの鎖の大きさ（枠に対する比率） / chain size relative to the link icon */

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

    // =========================================
    // 長方形の判定 / Rectangle detection
    // =========================================

    /**
     * 2 つの値が許容値の範囲で等しいかを返す
     * @param {number} firstValue - 値
     * @param {number} secondValue - 値
     * @returns {boolean} 等しければ true
     */
    function isNear(firstValue, secondValue) {
        return Math.abs(firstValue - secondValue) < TOLERANCE;
    }

    /**
     * 2 つの点が許容値の範囲で同じ位置かを返す
     * @param {number[]} firstPoint - [x, y]
     * @param {number[]} secondPoint - [x, y]
     * @returns {boolean} 同じ位置なら true
     */
    function isSamePoint(firstPoint, secondPoint) {
        return isNear(firstPoint[0], secondPoint[0]) && isNear(firstPoint[1], secondPoint[1]);
    }

    /**
     * パスのアンカーポイントがすべてハンドルなし（直線の角）かを返す
     * @param {PathItem} targetPath - 判定するパス
     * @returns {boolean} ハンドルがなければ true
     */
    function hasNoHandles(targetPath) {
        var pathPoints = targetPath.pathPoints;
        for (var i = 0; i < pathPoints.length; i++) {
            var anchor = pathPoints[i].anchor;
            if (!isSamePoint(pathPoints[i].leftDirection, anchor) || !isSamePoint(pathPoints[i].rightDirection, anchor)) return false;
        }
        return true;
    }

    /**
     * 長方形のパスかを返す（閉じた 4 点・ハンドルなし・4つの角が直角。回転していてもよい）
     * @param {PageItem} pageItem - 判定するオブジェクト
     * @returns {boolean} 長方形なら true
     */
    function isRectanglePath(pageItem) {
        if (pageItem.typename !== "PathItem" || !pageItem.closed || pageItem.pathPoints.length !== 4) return false;
        if (!hasNoHandles(pageItem)) return false;
        var pathPoints = pageItem.pathPoints;
        var edges = [], edgeLengths = [];
        for (var i = 0; i < 4; i++) {
            edges.push(getEdgeVector(pathPoints[i].anchor, pathPoints[(i + 1) % 4].anchor));
            edgeLengths.push(getVectorLength(edges[i]));
            if (edgeLengths[i] < TOLERANCE) return false;
        }
        for (var j = 0; j < 4; j++) {
            var nextIndex = (j + 1) % 4;
            /* 隣り合う辺の内積が 0 に近ければ直角 / adjacent edges are perpendicular when their dot product is near 0 */
            var dotProduct = edges[j][0] * edges[nextIndex][0] + edges[j][1] * edges[nextIndex][1];
            if (Math.abs(dotProduct) > TOLERANCE * edgeLengths[j] * edgeLengths[nextIndex]) return false;
        }
        return true;
    }

    /**
     * 罫線（直線のオープンパス）かを返す（開いた 2 点・ハンドルなし・長さがある。斜めでもよい）
     * @param {PageItem} pageItem - 判定するオブジェクト
     * @returns {boolean} 直線なら true
     */
    function isStraightLine(pageItem) {
        if (pageItem.typename !== "PathItem" || pageItem.closed || pageItem.pathPoints.length !== 2) return false;
        if (!hasNoHandles(pageItem)) return false;
        /* 長さ 0 の線（両端が同じ点）は除く / skip zero-length lines */
        return !isSamePoint(pageItem.pathPoints[0].anchor, pageItem.pathPoints[1].anchor);
    }

    /**
     * 2点を結ぶベクトルを返す
     * @param {number[]} fromPoint - 始点 [x, y]
     * @param {number[]} toPoint - 終点 [x, y]
     * @returns {number[]} [dx, dy]
     */
    function getEdgeVector(fromPoint, toPoint) {
        return [toPoint[0] - fromPoint[0], toPoint[1] - fromPoint[1]];
    }

    /**
     * ベクトルの長さを返す
     * @param {number[]} vector - [dx, dy]
     * @returns {number} 長さ
     */
    function getVectorLength(vector) {
        return Math.sqrt(vector[0] * vector[0] + vector[1] * vector[1]);
    }

    /**
     * ベクトルを長さ1にし、水平寄りなら右、垂直寄りなら上へ向ける（水平・垂直からの浮動小数のずれはそろえる）
     * @param {number[]} vector - [dx, dy]（長さ 0 は不可）
     * @returns {number[]} 向き [x, y]
     */
    function getArrowDirection(vector) {
        var vectorLength = getVectorLength(vector);
        var direction = [vector[0] / vectorLength, vector[1] / vectorLength];
        if (Math.abs(direction[0]) < 1e-9) direction = [0, direction[1] > 0 ? 1 : -1];
        else if (Math.abs(direction[1]) < 1e-9) direction = [direction[0] > 0 ? 1 : -1, 0];
        /* 水平寄りなら右向き、垂直寄りなら上向き。45°ちょうどは右寄りとみなす / right when mostly horizontal, up when mostly vertical */
        var isMostlyHorizontal = Math.abs(direction[0]) >= Math.abs(direction[1]);
        if ((isMostlyHorizontal && direction[0] < 0) || (!isMostlyHorizontal && direction[1] < 0)) {
            direction = [-direction[0], -direction[1]];
        }
        return direction;
    }

    /**
     * 矢印の軸を返す。長方形は長辺の向き、罫線は線の向き（向きは getArrowDirection() で決める）。
     * 正方形は、水平に近い辺、同じなら上を向く辺を軸にし、アンカーポイントの順番に左右されないようにする（垂直ならもう一方の辺）。
     * 罫線は短辺が 0 なので、長さの LINE_SIDE_RATIO を短辺とする
     * @param {PathItem} targetPath - 長方形または罫線のパス
     * @param {boolean} [isSquareVertical] - 正方形を垂直の矢印にするなら true
     * @returns {{center: number[], direction: number[], length: number, thickness: number}} 中心・向き（長さ1）・長さ・短辺
     */
    function getArrowAxis(targetPath, isSquareVertical) {
        var pathPoints = targetPath.pathPoints;
        var firstAnchor = pathPoints[0].anchor;
        if (!targetPath.closed) {
            var endAnchor = pathPoints[1].anchor;
            var lineVector = getEdgeVector(firstAnchor, endAnchor);
            var lineLength = getVectorLength(lineVector);
            return {
                center: [(firstAnchor[0] + endAnchor[0]) / 2, (firstAnchor[1] + endAnchor[1]) / 2],
                direction: getArrowDirection(lineVector),
                length: lineLength,
                thickness: lineLength * LINE_SIDE_RATIO
            };
        }
        var oppositeAnchor = pathPoints[2].anchor;
        var firstEdge = getEdgeVector(firstAnchor, pathPoints[1].anchor);
        var secondEdge = getEdgeVector(pathPoints[1].anchor, oppositeAnchor);
        var firstLength = getVectorLength(firstEdge), secondLength = getVectorLength(secondEdge);
        var firstDirection = getArrowDirection(firstEdge), secondDirection = getArrowDirection(secondEdge);
        var isFirstAxis;
        if (!isNear(firstLength, secondLength)) {
            /* 長いほうの辺を軸にする / the longer edge is the axis */
            isFirstAxis = firstLength > secondLength;
        } else if (!isNear(Math.abs(firstDirection[0]), Math.abs(secondDirection[0]))) {
            /* 正方形は水平に近い辺 / for a square, the more horizontal edge */
            isFirstAxis = Math.abs(firstDirection[0]) > Math.abs(secondDirection[0]);
        } else {
            /* 45°の正方形は上を向く辺 / for a square at 45°, the edge pointing up */
            isFirstAxis = firstDirection[1] >= secondDirection[1];
        }
        /* 正方形の垂直はもう一方の辺 / a vertical square takes the other edge */
        if (isSquareVertical && isNear(firstLength, secondLength)) isFirstAxis = !isFirstAxis;
        return {
            /* 対角線の中点 / midpoint of the diagonal */
            center: [(firstAnchor[0] + oppositeAnchor[0]) / 2, (firstAnchor[1] + oppositeAnchor[1]) / 2],
            direction: isFirstAxis ? firstDirection : secondDirection,
            length: isFirstAxis ? firstLength : secondLength,
            thickness: isFirstAxis ? secondLength : firstLength
        };
    }

    /**
     * 正方形（2辺の長さが等しい長方形。回転していてもよい）かを返す
     * @param {PathItem} targetPath - 長方形または罫線のパス
     * @returns {boolean} 正方形なら true
     */
    function isSquarePath(targetPath) {
        if (!targetPath.closed) return false;
        var pathPoints = targetPath.pathPoints;
        return isNear(getVectorLength(getEdgeVector(pathPoints[0].anchor, pathPoints[1].anchor)),
            getVectorLength(getEdgeVector(pathPoints[1].anchor, pathPoints[2].anchor)));
    }

    /**
     * 選択からグループの中まで含めて長方形と罫線（直線）を集める
     * @param {Array|Object} pageItems - 選択または GroupItem.pageItems
     * @param {PathItem[]} foundRectangles - 見つかったパスを追加する配列
     * @returns {PathItem[]} foundRectangles
     */
    function collectRectangles(pageItems, foundRectangles) {
        for (var i = 0; i < pageItems.length; i++) {
            var pageItem = pageItems[i];
            if (pageItem.locked || pageItem.hidden) continue;
            if (pageItem.typename === "GroupItem") {
                collectRectangles(pageItem.pageItems, foundRectangles);
            } else if (isRectanglePath(pageItem) || isStraightLine(pageItem)) {
                foundRectangles.push(pageItem);
            }
        }
        return foundRectangles;
    }

    // =========================================
    // 矢印の形 / Arrow shape
    // =========================================

    /**
     * 長方形・罫線に、矢印の向きに沿った座標系を作る（getArrowAxis() の向き。逆向きならその反対）。
     * u は根元から先端へ向かう距離、v は軸からの横のずれ（向きの左側が正。逆向きでも左右は入れ替えない）
     * @param {PathItem} targetPath - 長方形または罫線のパス
     * @param {boolean} isReversed - 逆向きにするなら true
     * @param {number} heightRatio - 矢印の高さ（矢じりの幅。短辺に対する比率）
     * @param {boolean} isSquareVertical - 正方形を垂直の矢印にするなら true
     * @returns {{length: number, thickness: number, headWidth: number, toPoint: function(number, number): Array}} 長さ・短辺・矢じりの幅・座標の変換
     */
    function getArrowFrame(targetPath, isReversed, heightRatio, isSquareVertical) {
        var arrowAxis = getArrowAxis(targetPath, isSquareVertical);
        var axisDirection = arrowAxis.direction;
        var direction = isReversed ? [-axisDirection[0], -axisDirection[1]] : axisDirection;
        var normal = [-axisDirection[1], axisDirection[0]];
        var originX = arrowAxis.center[0] - direction[0] * arrowAxis.length / 2;
        var originY = arrowAxis.center[1] - direction[1] * arrowAxis.length / 2;
        return {
            length: arrowAxis.length,
            thickness: arrowAxis.thickness,
            headWidth: arrowAxis.thickness * heightRatio,
            toPoint: function (u, v) {
                return [originX + direction[0] * u + normal[0] * v, originY + direction[1] * u + normal[1] * v];
            }
        };
    }

    /**
     * 矢じりの長さを返す（長方形が短すぎるときは、片矢印は全長、両矢印は半分で止める）
     * @param {Object} arrowFrame - getArrowFrame() の戻り値
     * @param {boolean} isBothEnds - 両矢印なら true
     * @param {number} [preferredLength] - 求めたい長さ（省略時は矢じりの幅の HEAD_RATIO 倍。直角の矢じり）
     * @returns {number} 矢じりの長さ
     */
    function getHeadLength(arrowFrame, isBothEnds, preferredLength) {
        var headLength = (preferredLength !== undefined) ? preferredLength : arrowFrame.headWidth * HEAD_RATIO;
        return Math.min(headLength, isBothEnds ? arrowFrame.length / 2 : arrowFrame.length);
    }

    /**
     * 塗りの矢印の頂点を求める
     * @param {Object} arrowFrame - getArrowFrame() の戻り値
     * @param {number} shaftRatio - 軸の太さ（短辺に対する比率）
     * @param {boolean} isBothEnds - 両矢印なら true
     * @param {number} [preferredHeadLength] - 矢じりの長さ（省略時は直角の矢じり。getHeadLength() を参照）
     * @returns {Array} 頂点 [[x, y], …] 片矢印は 7 点、両矢印は 10 点（軸と矢じりが同じ幅なら 5 点・6 点）
     */
    function buildFilledArrowPoints(arrowFrame, shaftRatio, isBothEnds, preferredHeadLength) {
        var halfSide = arrowFrame.headWidth / 2;
        /* 高さを詰めても軸が矢じりからはみ出さないように / keep the shaft within the head when the height is reduced */
        var halfShaft = Math.min(arrowFrame.thickness * shaftRatio / 2, halfSide);
        var headLength = getHeadLength(arrowFrame, isBothEnds, preferredHeadLength);
        var neck = arrowFrame.length - headLength;
        var tailPoints = isBothEnds
            ? [arrowFrame.toPoint(headLength, -halfShaft), arrowFrame.toPoint(headLength, -halfSide), arrowFrame.toPoint(0, 0),
               arrowFrame.toPoint(headLength, halfSide), arrowFrame.toPoint(headLength, halfShaft)]
            : [arrowFrame.toPoint(0, -halfShaft), arrowFrame.toPoint(0, halfShaft)];
        /* 軸が矢じりと同じ太さのときや、矢じりが全長で止まったときにできる重なり・とげの頂点を除く / drop overlapping or spike vertices when the shaft is as wide as the head or the head fills the length */
        return removeRedundantPoints([
            arrowFrame.toPoint(neck, halfShaft),
            arrowFrame.toPoint(neck, halfSide),
            arrowFrame.toPoint(arrowFrame.length, 0),
            arrowFrame.toPoint(neck, -halfSide),
            arrowFrame.toPoint(neck, -halfShaft)
        ].concat(tailPoints));
    }

    /**
     * ホームベース（長方形の一端をとがらせた形）の頂点を求める。軸と矢じりが短辺いっぱいの塗りの矢印として作り、
     * 斜辺が軸に対して tipAngle の角度になるようにとがらせる（長方形が短いときは getHeadLength() で止まり、先端は鈍くなる）
     * @param {Object} arrowFrame - getArrowFrame() の戻り値（heightRatio は 1）
     * @param {number} tipAngle - 先端の角度（度。軸に対する斜辺の角度で、先端の頂角の半分）
     * @param {boolean} isBothEnds - 両端をとがらせるなら true
     * @returns {Array} 頂点 [[x, y], …] 片側は 5 点、両側は 6 点
     */
    function buildPentagonPoints(arrowFrame, tipAngle, isBothEnds) {
        return buildFilledArrowPoints(arrowFrame, 1, isBothEnds, getTipLength(arrowFrame, tipAngle));
    }

    /**
     * 斜辺が軸に対して tipAngle の角度になる矢じりの長さを返す（45° で直角の先端）
     * @param {Object} arrowFrame - getArrowFrame() の戻り値
     * @param {number} tipAngle - 先端の角度（度。軸に対する斜辺の角度）
     * @returns {number} 矢じりの長さ（長方形の長さで止める前の値）
     */
    function getTipLength(arrowFrame, tipAngle) {
        return (arrowFrame.headWidth / 2) / Math.tan(tipAngle * Math.PI / 180);
    }

    /**
     * 閉じた多角形の頂点から、隣と重なる頂点と、前後と一直線に並ぶ頂点（行って戻るだけのとげを含む）を除く
     * @param {Array} points - 頂点 [[x, y], …]
     * @returns {Array} 不要な頂点を除いた頂点
     */
    function removeRedundantPoints(points) {
        var cleanPoints = points.slice(0);
        var isChanged = true;
        while (isChanged && cleanPoints.length > 3) {
            isChanged = false;
            for (var i = 0; i < cleanPoints.length; i++) {
                var prevPoint = cleanPoints[(i + cleanPoints.length - 1) % cleanPoints.length];
                var nextPoint = cleanPoints[(i + 1) % cleanPoints.length];
                if (isSamePoint(prevPoint, cleanPoints[i]) || isOnLine(prevPoint, cleanPoints[i], nextPoint)) {
                    cleanPoints.splice(i, 1);
                    isChanged = true;
                    break;
                }
            }
        }
        return cleanPoints;
    }

    /**
     * 3点が一直線に並ぶかを返す（真ん中の点で折り返す場合も true）
     * @param {number[]} firstPoint - 前の点
     * @param {number[]} middlePoint - 判定する点
     * @param {number[]} lastPoint - 次の点
     * @returns {boolean} 一直線なら true
     */
    function isOnLine(firstPoint, middlePoint, lastPoint) {
        var firstX = middlePoint[0] - firstPoint[0], firstY = middlePoint[1] - firstPoint[1];
        var lastX = lastPoint[0] - middlePoint[0], lastY = lastPoint[1] - middlePoint[1];
        var crossProduct = firstX * lastY - firstY * lastX;
        return Math.abs(crossProduct) < TOLERANCE * Math.max(Math.abs(firstX) + Math.abs(firstY), Math.abs(lastX) + Math.abs(lastY), 1);
    }

    /**
     * 線の矢印の折れ線を求める（軸・先端の矢じり・両矢印なら根元の矢じり）。
     * 線幅のぶんを内側へ詰め、線端と角も含めて長方形の範囲（長さ × 矢じりの幅）に収める。
     * 詰める量は矢じりの開き具合で変わるので、詰めた形の矢じりの角度で数回求め直す
     * @param {Object} arrowFrame - getArrowFrame() の戻り値
     * @param {boolean} isBothEnds - 両矢印なら true
     * @param {number} strokeWidth - 線幅（pt）
     * @param {boolean} isRound - 丸型線端・ラウンド結合なら true
     * @param {boolean} isTipAdjust - 先端補正で軸の矢じり側の端を縮めるなら true
     * @returns {Array} 折れ線の配列 [[[x, y], …], …]
     */
    function buildStrokedArrowLines(arrowFrame, isBothEnds, strokeWidth, isRound, isTipAdjust) {
        var halfWidth = strokeWidth / 2;
        var halfSide = arrowFrame.headWidth / 2;
        /* 詰めすぎて頂点が重ならないよう、最小でもこの長さは残す / keep at least this much so vertices never collapse */
        var minimumSize = 0.01;
        /* 矢じりの半角（軸と腕の角度）。初めは直角の矢じり / half-angle of the head; starts as a right-angled head */
        var halfAngle = Math.atan(1 / (2 * HEAD_RATIO));
        var tipU, tailU, innerHalfSide, headLength;
        for (var k = 0; k < 4; k++) {
            /* マイター結合の先端は (線幅/2)/sin、線端なしの腕の端の角は横へ (線幅/2)·cos・後ろへ (線幅/2)·sin はみ出す。丸型はどれも線幅/2
               a miter tip sticks out by (w/2)/sin; butt-capped arm ends by (w/2)·cos sideways and (w/2)·sin backward; round ones by w/2 */
            var tipInset = isRound ? halfWidth : halfWidth / Math.sin(halfAngle);
            var sideInset = isRound ? halfWidth : halfWidth * Math.cos(halfAngle);
            var armBackInset = isRound ? halfWidth : halfWidth * Math.sin(halfAngle);
            innerHalfSide = Math.max(halfSide - sideInset, minimumSize);
            tipU = arrowFrame.length - tipInset;
            /* 片矢印の根元は軸の線端だけ。線端なしならそのまま / the single arrow's tail is just the shaft's cap */
            tailU = isBothEnds ? tipInset : (isRound ? halfWidth : 0);
            var maxHeadLength = isBothEnds ? (tipU - tailU) / 2 : tipU - armBackInset;
            headLength = Math.min(innerHalfSide * 2 * HEAD_RATIO, Math.max(maxHeadLength, minimumSize));
            var nextHalfAngle = Math.atan2(innerHalfSide, headLength);
            if (Math.abs(nextHalfAngle - halfAngle) < 1e-6) break;
            halfAngle = nextHalfAngle;
        }
        var neck = tipU - headLength;
        /* 補正では軸の端を矢じりの頂点から少し離す（矢じりより短くは詰めない） / the fix pulls the shaft ends back from the head vertices (never past the neck) */
        var shaftTrim = isTipAdjust ? Math.min(strokeWidth * TIP_ADJUST_RATIO, headLength) : 0;
        var arrowLines = [
            /* 軸は先端近くまで通す。合体するので継ぎ目は残らない / the shaft runs (nearly) to the tip; uniting hides the joint */
            [arrowFrame.toPoint(tailU + (isBothEnds ? shaftTrim : 0), 0), arrowFrame.toPoint(tipU - shaftTrim, 0)],
            [arrowFrame.toPoint(neck, innerHalfSide), arrowFrame.toPoint(tipU, 0), arrowFrame.toPoint(neck, -innerHalfSide)]
        ];
        if (isBothEnds) {
            arrowLines.push([arrowFrame.toPoint(tailU + headLength, innerHalfSide), arrowFrame.toPoint(tailU, 0), arrowFrame.toPoint(tailU + headLength, -innerHalfSide)]);
        }
        return arrowLines;
    }

    /**
     * 塗りまたは線に使う色を返す。塗りが白でなければ塗り、塗りがなしか白なら線の色、
     * 線もなければ塗り（白）、どちらもなければ黒
     * @param {PathItem} rectanglePath - 元の長方形
     * @returns {Color} 色
     */
    function getArrowColor(rectanglePath) {
        var hasFill = rectanglePath.filled && rectanglePath.fillColor.typename !== "NoColor";
        var hasStroke = rectanglePath.stroked && rectanglePath.strokeColor.typename !== "NoColor";
        if (hasFill && !isWhiteColor(rectanglePath.fillColor)) return rectanglePath.fillColor;
        if (hasStroke) return rectanglePath.strokeColor;
        if (hasFill) return rectanglePath.fillColor;
        var blackColor = new GrayColor();
        blackColor.gray = 100;
        return blackColor;
    }

    /**
     * 白かを返す（RGB・CMYK・グレー・特色。特色は濃度 0% か元の色が白なら白）
     * @param {Color} color - 判定する色
     * @returns {boolean} 白なら true
     */
    function isWhiteColor(color) {
        switch (color.typename) {
            /* 色の値は小数で返ることがあるので、0.5 未満の差は同じとみなす / channels may come back as floats */
            case "RGBColor": return color.red > 254.5 && color.green > 254.5 && color.blue > 254.5;
            case "CMYKColor": return color.cyan < 0.5 && color.magenta < 0.5 && color.yellow < 0.5 && color.black < 0.5;
            case "GrayColor": return color.gray < 0.5;
            case "SpotColor": return color.tint < 0.5 || isWhiteColor(color.spot.color);
            default: return false;
        }
    }

    /**
     * パスを開いた折れ線に書き換え、線の矢印の見た目にする（塗りなし・実線・線端と角の形）
     * @param {PathItem} linePath - 書き換えるパス
     * @param {Array} linePoints - 頂点 [[x, y], …]
     * @param {Color} lineColor - 線の色
     * @param {number} strokeWidth - 線幅（pt）
     * @param {boolean} isRound - 丸型線端・ラウンド結合にするなら true
     * @returns {void}
     */
    function setArrowLine(linePath, linePoints, lineColor, strokeWidth, isRound) {
        linePath.setEntirePath(linePoints);
        linePath.closed = false;
        linePath.filled = false;
        linePath.stroked = true;
        linePath.strokeColor = lineColor;
        linePath.strokeWidth = strokeWidth;
        linePath.strokeDashes = [];
        linePath.strokeCap = isRound ? StrokeCap.ROUNDENDCAP : StrokeCap.BUTTENDCAP;
        linePath.strokeJoin = isRound ? StrokeJoin.ROUNDENDJOIN : StrokeJoin.MITERENDJOIN;
        /* 直角の矢じりが面取りされないように / keep the right-angled head from beveling */
        linePath.strokeMiterLimit = 4;
    }

    /**
     * 長方形を塗りの矢印に書き換える。元のパスを書き換えるので、効果・重ね順はそのまま残る
     * @param {PathItem} rectanglePath - 長方形のパス
     * @param {Object} arrowOptions - shaftRatio（軸の太さ。短辺に対する比率）、heightRatio、isReversed、isBothEnds、isSquareVertical
     * @returns {PageItem} できた矢印
     */
    function convertToFilledArrow(rectanglePath, arrowOptions) {
        var arrowFrame = getArrowFrame(rectanglePath, arrowOptions.isReversed, arrowOptions.heightRatio, arrowOptions.isSquareVertical);
        var tipLength = getTipLength(arrowFrame, arrowOptions.tipAngle);
        return fillArrowPath(rectanglePath, buildFilledArrowPoints(arrowFrame, arrowOptions.shaftRatio, arrowOptions.isBothEnds, tipLength));
    }

    /**
     * 長方形をホームベース（一端をとがらせた形）に書き換える。元のパスを書き換えるので、効果・重ね順はそのまま残る
     * @param {PathItem} rectanglePath - 長方形のパス
     * @param {Object} arrowOptions - tipAngle（先端の角度。軸に対する斜辺の角度、度）、isReversed、isBothEnds、isSquareVertical
     * @returns {PageItem} できたホームベース
     */
    function convertToPentagonArrow(rectanglePath, arrowOptions) {
        var arrowFrame = getArrowFrame(rectanglePath, arrowOptions.isReversed, 1, arrowOptions.isSquareVertical);
        return fillArrowPath(rectanglePath, buildPentagonPoints(arrowFrame, arrowOptions.tipAngle, arrowOptions.isBothEnds));
    }

    /**
     * パスを頂点の多角形に書き換え、元の色で塗る（線はなし）
     * @param {PathItem} rectanglePath - 書き換えるパス
     * @param {Array} arrowPoints - 頂点 [[x, y], …]
     * @returns {PageItem} 書き換えたパス
     */
    function fillArrowPath(rectanglePath, arrowPoints) {
        var arrowColor = getArrowColor(rectanglePath);
        rectanglePath.setEntirePath(arrowPoints);
        rectanglePath.closed = true; /* 罫線は開いたパスなので閉じる / rules are open paths */
        rectanglePath.fillColor = arrowColor;
        rectanglePath.filled = true;
        rectanglePath.stroked = false;
        return rectanglePath;
    }

    /**
     * 長方形を、軸の直線とくの字の矢じりを線で組んだ矢印に置き換える。
     * 線ごとに［パスのアウトライン］効果を掛けてグループにし、グループに［パスファインダー（合体）］効果を掛ける。
     * 線幅のぶんを内側へ詰め、線端・角も含めて長方形の範囲に収める。元のパスの効果は引き継がない。
     * 白フチはここでは付けない（確定時は分割・拡張のあと、プレビューでは addWhiteEdgeBehind() で付ける）
     * @param {PathItem} rectanglePath - 長方形のパス（グループに置き換えて削除する）
     * @param {Object} arrowOptions - strokeWidth（線幅。pt）、heightRatio、isReversed、isBothEnds、isSquareVertical、isTipAdjust
     * @param {boolean} isRound - 丸型線端・ラウンド結合にするなら true
     * @returns {PageItem} できた矢印（グループ）
     */
    function convertToStrokedArrow(rectanglePath, arrowOptions, isRound) {
        var arrowFrame = getArrowFrame(rectanglePath, arrowOptions.isReversed, arrowOptions.heightRatio, arrowOptions.isSquareVertical);
        var arrowColor = getArrowColor(rectanglePath);
        var arrowLines = buildStrokedArrowLines(arrowFrame, arrowOptions.isBothEnds, arrowOptions.strokeWidth, isRound, arrowOptions.isTipAdjust);

        /* 入れ子のグループで効果のメニューコマンドを実行すると一番外側のグループに付くので、
           部品はレイヤー直下で作って効果を掛け、最後に元の位置へ移す
           Effect menu commands inside nested groups land on the outermost group, so build at the layer's top level and move in at the end */
        var targetLayer = rectanglePath.layer;
        var linePaths = [];
        for (var i = 0; i < arrowLines.length; i++) {
            /* 複製すると罫線の矢印・線幅プロファイル・ブラシが残り、DOM では外せないので新しいパスで作る
               duplicates keep the rule's arrowheads, width profile and brush, which the DOM cannot clear */
            var linePath = targetLayer.pathItems.add();
            setArrowLine(linePath, arrowLines[i], arrowColor, arrowOptions.strokeWidth, isRound);
            linePaths.push(linePath);
        }

        /* ［パスのアウトライン］は XML（applyEffect）では付かないので、メニューコマンドで線ごとに掛ける
           Outline Stroke does not apply through XML, so use the menu command on each line */
        selectOnly(linePaths);
        app.executeMenuCommand("Live Outline Stroke");

        var arrowGroup = targetLayer.groupItems.add();
        for (var j = 0; j < linePaths.length; j++) linePaths[j].move(arrowGroup, ElementPlacement.PLACEATEND);
        /* 新しいパスで作ったので、元の不透明度・描画モードはグループに移す / carry over the source's opacity and blending mode */
        arrowGroup.opacity = rectanglePath.opacity;
        arrowGroup.blendingMode = rectanglePath.blendingMode;
        selectOnly([arrowGroup]);
        app.executeMenuCommand("Live Pathfinder Add");

        arrowGroup.move(rectanglePath, ElementPlacement.PLACEBEFORE);
        rectanglePath.remove();
        return arrowGroup;
    }

    /**
     * 指定したオブジェクトだけを選択し、画面を更新する（効果のメニューコマンドの前に呼ぶ）
     * @param {PageItem[]} pageItems - 選択するオブジェクト
     * @returns {void}
     */
    function selectOnly(pageItems) {
        app.activeDocument.selection = null;
        for (var i = 0; i < pageItems.length; i++) pageItems[i].selected = true;
        app.redraw();
    }

    /**
     * 種類に応じて長方形を矢印にする
     * @param {PathItem} rectanglePath - 長方形のパス
     * @param {Object} arrowOptions - arrowType（"fill" / "pentagon" / "line" / "roundLine"）、shaftRatio（塗り）または strokeWidth（線）、heightRatio、tipAngle（塗り・ホームベース）、isReversed、isBothEnds、isSquareVertical、isTipAdjust（線）
     * @returns {PageItem} できた矢印
     */
    function convertToArrow(rectanglePath, arrowOptions) {
        if (isStrokeArrowType(arrowOptions.arrowType)) {
            return convertToStrokedArrow(rectanglePath, arrowOptions, arrowOptions.arrowType === "roundLine");
        }
        var filledArrow = (arrowOptions.arrowType === "fill")
            ? convertToFilledArrow(rectanglePath, arrowOptions)
            : convertToPentagonArrow(rectanglePath, arrowOptions);
        return arrowOptions.isWhiteEdge ? groupWithWhiteEdge(filledArrow, arrowOptions.whiteEdgeStyle) : filledArrow;
    }

    /**
     * 塗りの矢印（パス1本）に白フチを付ける。
     * 入れ子のグループでは効果のメニューコマンドが一番外側に付くので、レイヤー直下で組んでから元の位置へ戻す
     * @param {PathItem} filledArrow - 塗りの矢印（ホームベースも）
     * @param {{offset: number, joinType: string}} edgeStyle - 白フチのオフセット（pt）と角の形状
     * @returns {GroupItem} 矢印と白フチのグループ
     */
    function groupWithWhiteEdge(filledArrow, edgeStyle) {
        /* 元の重ね順の位置を目印で控える / mark the original stacking position */
        var positionMarker = filledArrow.parent.pathItems.add();
        positionMarker.move(filledArrow, ElementPlacement.PLACEBEFORE);
        filledArrow.move(filledArrow.layer, ElementPlacement.PLACEATBEGINNING);
        var edgeGroup = wrapWithWhiteEdge(filledArrow, edgeStyle);
        edgeGroup.move(positionMarker, ElementPlacement.PLACEBEFORE);
        positionMarker.remove();
        return edgeGroup;
    }

    /**
     * レイヤー直下にある塗りの矢印の背面に白い複製を置き、［合体］と［パスのオフセット］効果で白フチにする。
     * 矢印と白フチをグループにし、グループに［分割］効果を掛ける（分割・拡張すると白フチが矢印と重ならない形で分かれる）
     * @param {PathItem} arrowItem - レイヤー直下にある塗りの矢印（ホームベースも）
     * @param {{offset: number, joinType: string}} edgeStyle - 白フチのオフセット（pt）と角の形状
     * @returns {GroupItem} 矢印と白フチのグループ（レイヤー直下）
     */
    function wrapWithWhiteEdge(arrowItem, edgeStyle) {
        var whiteEdge = arrowItem.duplicate();
        paintWhite(whiteEdge);
        selectOnly([whiteEdge]);
        app.executeMenuCommand("Live Pathfinder Add");
        applyOffsetPath(whiteEdge, edgeStyle);

        var edgeGroup = arrowItem.layer.groupItems.add();
        /* 後から PLACEATEND で入れたほうが背面になる / the later PLACEATEND item ends up behind */
        arrowItem.move(edgeGroup, ElementPlacement.PLACEATEND);
        whiteEdge.move(edgeGroup, ElementPlacement.PLACEATEND);
        selectOnly([edgeGroup]);
        app.executeMenuCommand("Live Pathfinder Divide");
        return edgeGroup;
    }

    /**
     * 線の矢印の背面に白い複製を置き、［パスのオフセット］効果で白フチにする。矢印と白フチはグループにする。
     * 分割・拡張したパスにも、プレビューの効果付きのグループにも使う（効果は XML で掛けるので入れ子でもよい）
     * @param {PageItem[]} arrowItems - 1つの矢印をなすオブジェクト（重ね順で連続していること）
     * @param {{offset: number, joinType: string}} edgeStyle - 白フチのオフセット（pt）と角の形状
     * @returns {GroupItem} 矢印と白フチのグループ
     */
    function addWhiteEdgeBehind(arrowItems, edgeStyle) {
        var edgeGroup = arrowItems[0].parent.groupItems.add();
        edgeGroup.move(arrowItems[0], ElementPlacement.PLACEBEFORE);
        for (var i = 0; i < arrowItems.length; i++) arrowItems[i].move(edgeGroup, ElementPlacement.PLACEATEND);
        /* 矢印をすべて入れてから複製を末尾（背面）へ足す / add the copies at the end (behind) after all arrow parts */
        for (var j = 0; j < arrowItems.length; j++) {
            var whiteEdge = arrowItems[j].duplicate(edgeGroup, ElementPlacement.PLACEATEND);
            paintWhite(whiteEdge);
            applyOffsetPath(whiteEdge, edgeStyle);
        }
        return edgeGroup;
    }

    /* ［パスのオフセット］の角の形状の値（jntp） / Offset Path join codes (jntp) */
    var OFFSET_PATH_JOIN_CODES = { round: 0, miter: 2 };

    /**
     * ［パスのオフセット］効果を掛ける
     * @param {PageItem} pageItem - 対象
     * @param {{offset: number, joinType: string}} edgeStyle - オフセットの量（pt）と角の形状（"miter" / "round"）
     * @returns {void}
     */
    function applyOffsetPath(pageItem, edgeStyle) {
        pageItem.applyEffect('<LiveEffect name="Adobe Offset Path"><Dict data="R mlim 4 R ofst ' + edgeStyle.offset
            + ' I jntp ' + OFFSET_PATH_JOIN_CODES[edgeStyle.joinType] + ' "/><\/LiveEffect>');
    }

    /**
     * 矢印の中のパスを白にする（塗りのあるパスは塗り、線のあるパスは線）
     * @param {PageItem} arrowItem - 矢印（パス・複合パス・グループ）
     * @returns {void}
     */
    function paintWhite(arrowItem) {
        var arrowPaths = [];
        collectPaths([arrowItem], arrowPaths);
        for (var i = 0; i < arrowPaths.length; i++) {
            if (arrowPaths[i].filled) arrowPaths[i].fillColor = createWhiteColor();
            if (arrowPaths[i].stroked) arrowPaths[i].strokeColor = createWhiteColor();
        }
    }

    /**
     * 白（グレー 0%）を返す
     * @returns {GrayColor} 白
     */
    function createWhiteColor() {
        var whiteColor = new GrayColor();
        whiteColor.gray = 0;
        return whiteColor;
    }

    /**
     * 線の矢印（線端なし・丸型線端）の種類かを返す
     * @param {string} arrowType - 種類（"fill" / "pentagon" / "line" / "roundLine"）
     * @returns {boolean} 線の種類なら true
     */
    function isStrokeArrowType(arrowType) {
        return arrowType === "line" || arrowType === "roundLine";
    }

    /**
     * 白フチの角の形状を種類に合わせて選ぶ（線（丸型線端）はラウンド、ほかはマイター）
     * @param {RadioButton[]} joinRadios - 角の形状のラジオボタン（WHITE_EDGE_JOIN_TYPES の順）
     * @param {string} arrowType - 種類（"fill" / "pentagon" / "line" / "roundLine"）
     * @returns {void}
     */
    function selectWhiteEdgeJoinForType(joinRadios, arrowType) {
        var joinType = (arrowType === "roundLine") ? "round" : "miter";
        for (var i = 0; i < WHITE_EDGE_JOIN_TYPES.length; i++) joinRadios[i].value = (WHITE_EDGE_JOIN_TYPES[i] === joinType);
    }

    /**
     * 選ばれている白フチの角の形状を返す
     * @param {RadioButton[]} joinRadios - 角の形状のラジオボタン（WHITE_EDGE_JOIN_TYPES の順）
     * @returns {string} "miter" または "round"
     */
    function getCheckedWhiteEdgeJoin(joinRadios) {
        for (var i = 0; i < WHITE_EDGE_JOIN_TYPES.length; i++) {
            if (joinRadios[i].value) return WHITE_EDGE_JOIN_TYPES[i];
        }
        return WHITE_EDGE_JOIN_TYPES[0];
    }

    // =========================================
    // プレビュー / Preview
    // =========================================

    /**
     * 複製を矢印にして見せ、元の長方形は一時的に隠すプレビューを作る
     * @param {Array} rectangles - 対象の長方形
     * @returns {{show: function(Object): void, clear: function(): void}} プレビューの操作
     */
    function createArrowPreview(rectangles) {
        var previewItems = [];

        function clear() {
            for (var i = 0; i < previewItems.length; i++) previewItems[i].remove();
            /* 対象は表示中のものだけを集めているので、すべて表示に戻してよい / targets were visible when collected */
            for (var j = 0; j < rectangles.length; j++) rectangles[j].hidden = false;
            previewItems = [];
        }

        function show(arrowOptions) {
            clear();
            for (var i = 0; i < rectangles.length; i++) {
                /* 複製は hidden を引き継ぐので、元を隠す前に作る / duplicates inherit hidden, so duplicate before hiding */
                var previewArrow = convertToArrow(rectangles[i].duplicate(), arrowOptions);
                /* 確定時は分割・拡張のあとに付ける白フチを、効果付きのまま付けて見せる / the outline added after expanding on OK is shown on the live arrow */
                if (arrowOptions.isWhiteEdge && isStrokeArrowType(arrowOptions.arrowType)) {
                    previewArrow = addWhiteEdgeBehind([previewArrow], arrowOptions.whiteEdgeStyle);
                }
                previewItems.push(previewArrow);
                rectangles[i].hidden = true;
            }
        }

        return { show: show, clear: clear };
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
    // 向きのアイコン（両矢印・反転） / Direction toggles (double-headed, reverse)
    // =========================================
    /* SmartStrokeSettings の［終点も同じ］［入れ替え］と同じ見た目 / same look as Same at end and Swap in SmartStrokeSettings */

    /**
     * 始点と終点の入れ替えアイコン（⇄）を追加する。見た目と操作はリンクアイコンにそろえる
     * （オンのときは押し込んだボタンのように地と枠を描く。配色・描き直しはリンクアイコンの部品を使う）
     * @param {Group} parent - 追加先
     * @param {boolean} initialValue - 初期値
     * @param {Function} onToggle - 切り替えたあとに呼ぶ関数
     * @param {number[]} [iconSize] - [幅, 高さ]（省略時は LINK_ICON_SIZE）
     * @returns {Group} アイコン（.value でオンかを読む）
     */
    function addSwapToggle(parent, initialValue, onToggle, iconSize) {
        /* 大きさ・クリックでの切り替えはリンクアイコンの部品で作り、絵だけ差し替える / reuse the link toggle; only the drawing differs */
        var swapToggle = addLinkToggle(parent, initialValue, onToggle, iconSize);
        var toggleSize = iconSize || LINK_ICON_SIZE;
        swapToggle.onDraw = function () {
            var iconGraphics = swapToggle.graphics;
            var isDimmed = !isLinkToggleEnabledInTree(swapToggle);
            if (swapToggle.value && !isDimmed) {
                iconGraphics.newPath();
                iconGraphics.rectPath(0, 0, toggleSize[0], toggleSize[1]);
                iconGraphics.fillPath(iconGraphics.newBrush(iconGraphics.BrushType.SOLID_COLOR, LINK_PRESSED_COLOR));
                iconGraphics.newPath();
                iconGraphics.rectPath(0.5, 0.5, toggleSize[0] - 1, toggleSize[1] - 1);
                iconGraphics.strokePath(iconGraphics.newPen(iconGraphics.PenType.SOLID_COLOR, LINK_FRAME_COLOR, 1));
            }
            drawSwapIcon(iconGraphics, toggleSize[0], toggleSize[1], isDimmed ? LINK_DIM_ICON_COLOR : LINK_ICON_COLOR);
        };
        return swapToggle;
    }

    /**
     * ⇄ を描く（22px 基準の絵を大きさに合わせて拡大し、中央に置く。右向きの矢印を上、左向きの矢印を下）。
     * ScriptUI は多角形を塗れないため、矢じりは細い長方形を並べて三角形に近づける
     * @param {ScriptUIGraphics} iconGraphics - 描画先
     * @param {number} iconWidth - アイコンの幅
     * @param {number} iconHeight - アイコンの高さ
     * @param {number[]} iconColor - [r, g, b, a]
     * @returns {void}
     */
    function drawSwapIcon(iconGraphics, iconWidth, iconHeight, iconColor) {
        var iconScale = Math.min(iconWidth, iconHeight) / 22;
        var offsetX = (iconWidth - 22 * iconScale) / 2;
        var offsetY = (iconHeight - 22 * iconScale) / 2;
        /** 22px 基準の x を描画先へ / map a 22 px based x */
        function mapX(x) { return offsetX + x * iconScale; }
        /** 22px 基準の y を描画先へ / map a 22 px based y */
        function mapY(y) { return offsetY + y * iconScale; }
        iconGraphics.newPath();
        iconGraphics.rectPath(mapX(5.5), mapY(7.2), 6 * iconScale, 2 * iconScale);   /* 上の矢印の軸 / upper shaft */
        addArrowHeadPath(iconGraphics, mapX(11.5), mapX(17), mapY(8.2), 2.8 * iconScale);
        iconGraphics.rectPath(mapX(9.3), mapY(13), 6 * iconScale, 2 * iconScale);    /* 下の矢印の軸 / lower shaft */
        addArrowHeadPath(iconGraphics, mapX(9.3), mapX(3.8), mapY(14), 2.8 * iconScale);
        iconGraphics.fillPath(iconGraphics.newBrush(iconGraphics.BrushType.SOLID_COLOR, iconColor));
    }

    /**
     * 矢じり（三角形）を細い長方形の並びでパスに足す
     * @param {ScriptUIGraphics} iconGraphics - 描画先
     * @param {number} baseX - 矢じりの付け根の x
     * @param {number} tipX - 先端の x
     * @param {number} centerY - 中心の y
     * @param {number} halfHeight - 付け根の高さの半分
     * @returns {void}
     */
    function addArrowHeadPath(iconGraphics, baseX, tipX, centerY, halfHeight) {
        var sliceCount = 12;
        var sliceWidth = Math.abs(tipX - baseX) / sliceCount;
        var direction = (tipX > baseX) ? 1 : -1;
        for (var k = 0; k < sliceCount; k++) {
            var sliceStart = baseX + direction * sliceWidth * k;
            var sliceHalf = halfHeight * (1 - (k + 0.5) / sliceCount);
            iconGraphics.rectPath(direction > 0 ? sliceStart : sliceStart - sliceWidth, centerY - sliceHalf, sliceWidth, sliceHalf * 2);
        }
    }

    // =========================================
    // 種類のボタン / Arrow type buttons
    // =========================================

    /* 種類のボタンの絵（80×20 の座標）。rects は塗る長方形、heads は三角形 [付け根x, 先端x, 中心y, 高さの半分]、
       lines は折れ線（最後の要素が線幅）、discs は丸型線端の円 [x, y]
       Drawings on an 80×20 grid: filled rects, triangle heads, polylines (last element is the width), round-cap discs */
    var ARROW_TYPE_ICON_DESIGN_SIZE = [80, 20];
    var ARROW_TYPE_ICON_LINE_WIDTH = 3;
    var ARROW_TYPE_ICON_SHAPES = {
        fill: { rects: [[1, 5.5, 69, 14.5]], heads: [[69, 79, 10, 10]], lines: [], discs: [] },
        pentagon: { rects: [[1, 2.5, 72, 17.5]], heads: [[71.5, 79, 10, 7.5]], lines: [], discs: [] },
        line: { rects: [], heads: [], lines: [[[1, 10], [77, 10], 3], [[69.5, 2.5], [77, 10], [69.5, 17.5], 3]], discs: [] },
        roundLine: {
            rects: [], heads: [],
            lines: [[[2.5, 10], [77, 10], 3], [[69.5, 2.5], [77, 10], [69.5, 17.5], 3]],
            discs: [[2.5, 10], [69.5, 2.5], [69.5, 17.5], [77, 10]]
        },
        /* 両矢印 / double-headed */
        fillBothEnds: { rects: [[11, 5.5, 69, 14.5]], heads: [[69, 79, 10, 10], [11, 1, 10, 10]], lines: [], discs: [] },
        pentagonBothEnds: { rects: [[8, 2.5, 72, 17.5]], heads: [[71.5, 79, 10, 7.5], [8.5, 1, 10, 7.5]], lines: [], discs: [] },
        lineBothEnds: {
            rects: [], heads: [],
            lines: [[[3, 10], [77, 10], 3], [[69.5, 2.5], [77, 10], [69.5, 17.5], 3], [[10.5, 2.5], [3, 10], [10.5, 17.5], 3]],
            discs: []
        },
        roundLineBothEnds: {
            rects: [], heads: [],
            lines: [[[3, 10], [77, 10], 3], [[69.5, 2.5], [77, 10], [69.5, 17.5], 3], [[10.5, 2.5], [3, 10], [10.5, 17.5], 3]],
            discs: [[69.5, 2.5], [69.5, 17.5], [77, 10], [10.5, 2.5], [10.5, 17.5], [3, 10]]
        }
    };
    var ARROW_TYPE_KEYS = ["fill", "pentagon", "line", "roundLine"];

    /**
     * ラジオボタンの代わりに、矢印の種類を絵で描いたボタンを縦に並べる（SmartStrokeSettings のよく使う矢印と同じ見た目）。
     * 向き（逆向き・両矢印かどうか）は組で1つの typeState に持ち、絵も向きに合わせて描く
     * @param {Group} parent - 追加先
     * @param {string} selectedKey - 初期選択の種類
     * @param {function(): void} onSelect - 選び直したとき・向きを変えたときに呼ぶ
     * @returns {Group[]} 追加したボタン（.value・.arrowType・.typeState を持つ）
     */
    function addArrowTypeIcons(parent, selectedKey, onSelect) {
        var iconColumn = parent.add("group");
        iconColumn.orientation = "column";
        iconColumn.alignChildren = ["left", "top"];
        iconColumn.spacing = TYPE_ICON_SPACING;
        var typeIcons = [];
        var typeState = { isReversed: false, isBothEnds: false };
        for (var i = 0; i < ARROW_TYPE_KEYS.length; i++) {
            typeIcons.push(addArrowTypeIcon(iconColumn, ARROW_TYPE_KEYS[i], typeIcons, onSelect));
            typeIcons[i].typeState = typeState;
            typeIcons[i].value = (ARROW_TYPE_KEYS[i] === selectedKey);
        }
        return typeIcons;
    }

    /**
     * 種類のボタンを1つ作る。押すと同じ組のほかのボタンを外し、onSelect を呼ぶ。
     * option（Alt）＋クリックでは、そのボタンを選んだうえで矢印の向きを逆にし、
     * ⌘＋option（Ctrl＋Alt）＋クリックでは両矢印のオン／オフを切り替える
     * @param {Group} iconColumn - 追加先の列
     * @param {string} arrowType - 種類（"fill" / "pentagon" / "line" / "roundLine"）
     * @param {Group[]} typeIcons - 同じ組のボタン（排他にする）
     * @param {function(): void} onSelect - 選び直したときに呼ぶ（ボタンの描き直しはこちらで行う）
     * @returns {Group} ボタン
     */
    function addArrowTypeIcon(iconColumn, arrowType, typeIcons, onSelect) {
        var typeIcon = iconColumn.add("group");
        typeIcon.preferredSize = TYPE_ICON_SIZE;
        typeIcon.minimumSize = TYPE_ICON_SIZE;
        typeIcon.maximumSize = TYPE_ICON_SIZE;
        typeIcon.helpTip = [
            getLabel("button.arrowType." + arrowType),
            getLabel("tooltip.arrowType." + arrowType),
            getLabel("tooltip.reverse"),
            getLabel("tooltip.bothEnds")
        ].join("\n");
        typeIcon.arrowType = arrowType;
        typeIcon.value = false;
        typeIcon.onDraw = function () { drawArrowTypeIcon(typeIcon); };
        typeIcon.addEventListener("mousedown", function (mouseEvent) {
            var isAltClick = !!(mouseEvent && mouseEvent.altKey);
            var isCommandAltClick = isAltClick && !!(mouseEvent.metaKey || mouseEvent.ctrlKey);
            if (typeIcon.value && !isAltClick) return;
            if (isCommandAltClick) typeIcon.typeState.isBothEnds = !typeIcon.typeState.isBothEnds;
            /* 両矢印は向きを逆にしても同じ形なので、反転は切り替えない / reversing a double-headed arrow changes nothing */
            else if (isAltClick && !typeIcon.typeState.isBothEnds) typeIcon.typeState.isReversed = !typeIcon.typeState.isReversed;
            /* 描き直しは onSelect 側でまとめて行う / onSelect redraws all buttons */
            for (var i = 0; i < typeIcons.length; i++) typeIcons[i].value = (typeIcons[i] === typeIcon);
            onSelect();
        });
        return typeIcon;
    }

    /**
     * 選ばれている種類を返す
     * @param {Group[]} typeIcons - addArrowTypeIcons() で作ったボタン
     * @returns {string} 種類。どれも選ばれていなければ先頭
     */
    function getCheckedArrowType(typeIcons) {
        for (var i = 0; i < typeIcons.length; i++) {
            if (typeIcons[i].value) return typeIcons[i].arrowType;
        }
        return typeIcons[0].arrowType;
    }

    /**
     * 種類のボタンを描く（選択中は灰色の地と濃い枠、そうでなければ白の地と薄い枠。ダークUIでは明暗を反転）
     * @param {Group} typeIcon - addArrowTypeIcon() で作ったボタン
     * @returns {void}
     */
    function drawArrowTypeIcon(typeIcon) {
        var iconGraphics = typeIcon.graphics;
        var isDark = isDarkUI();
        var isDimmed = !isStepperEnabledInTree(typeIcon);
        var inkLevel = isDark ? 0.65 : 0.45; /* 絵は真っ黒・真っ白より抑える / keep the ink softer than pure black or white */
        /* 枠は選択中だけ濃くする / the frame is strong only while selected */
        var frameLevel = typeIcon.value ? (isDark ? 0.85 : 0.25) : (isDark ? 0.4 : 0.75);
        var groundLevel = typeIcon.value ? (isDark ? 0.33 : 0.9) : (isDark ? 0.2 : 1);
        var inkColor = [inkLevel, inkLevel, inkLevel, isDimmed ? 0.4 : 1];
        var groundColor = [groundLevel, groundLevel, groundLevel, isDimmed ? 0.4 : 1];
        var frameColor = [frameLevel, frameLevel, frameLevel, isDimmed ? 0.4 : 1];
        var iconWidth = TYPE_ICON_SIZE[0];
        var iconHeight = TYPE_ICON_SIZE[1];

        /* 地と枠 / ground and frame */
        iconGraphics.newPath();
        iconGraphics.rectPath(0, 0, iconWidth, iconHeight);
        iconGraphics.fillPath(iconGraphics.newBrush(iconGraphics.BrushType.SOLID_COLOR, groundColor));
        iconGraphics.newPath();
        iconGraphics.moveTo(0.5, 0.5);
        iconGraphics.lineTo(iconWidth - 0.5, 0.5);
        iconGraphics.lineTo(iconWidth - 0.5, iconHeight - 0.5);
        iconGraphics.lineTo(0.5, iconHeight - 0.5);
        iconGraphics.lineTo(0.5, 0.5);
        iconGraphics.strokePath(iconGraphics.newPen(iconGraphics.PenType.SOLID_COLOR, frameColor, 1));

        var typeState = typeIcon.typeState;
        drawArrowTypeShape(iconGraphics, ARROW_TYPE_ICON_SHAPES[typeIcon.arrowType + (typeState.isBothEnds ? "BothEnds" : "")],
            [TYPE_ICON_INSET, TYPE_ICON_INSET, iconWidth - TYPE_ICON_INSET * 2, iconHeight - TYPE_ICON_INSET * 2], inkColor, typeState.isReversed && !typeState.isBothEnds);
    }

    /**
     * 矢印の絵を、縦横比を保って範囲の中央に描く。
     * onDraw の多角形は塗れないので、三角形は細い長方形の並び、丸型線端は円で組む
     * @param {ScriptUIGraphics} iconGraphics - 描画先
     * @param {Object} iconShape - ARROW_TYPE_ICON_SHAPES の要素
     * @param {number[]} drawArea - 描く範囲 [左, 上, 幅, 高さ]
     * @param {number[]} inkColor - [r, g, b, a]
     * @param {boolean} isReversed - 左右反転して描くなら true
     * @returns {void}
     */
    function drawArrowTypeShape(iconGraphics, iconShape, drawArea, inkColor, isReversed) {
        var designSize = ARROW_TYPE_ICON_DESIGN_SIZE;
        var iconScale = Math.min(drawArea[2] / designSize[0], drawArea[3] / designSize[1]);
        var originX = drawArea[0] + (drawArea[2] - designSize[0] * iconScale) / 2;
        var originY = drawArea[1] + (drawArea[3] - designSize[1] * iconScale) / 2;
        var i, k;

        /**
         * 絵の x 座標を画面の x 座標にする（逆向きなら左右反転）
         * @param {number} designX - 絵の座標系の x
         * @returns {number} 画面の x
         */
        function toScreenX(designX) {
            return originX + (isReversed ? designSize[0] - designX : designX) * iconScale;
        }

        /**
         * 絵の座標系の長方形をパスに足す（反転しても左上・幅・高さが正になるようにする）
         * @param {number} designLeft - 左（右との大小は問わない）
         * @param {number} designTop - 上
         * @param {number} designRight - 右
         * @param {number} designBottom - 下
         * @returns {void}
         */
        function addDesignRect(designLeft, designTop, designRight, designBottom) {
            var screenLeft = Math.min(toScreenX(designLeft), toScreenX(designRight));
            iconGraphics.rectPath(screenLeft, originY + designTop * iconScale,
                Math.abs(designRight - designLeft) * iconScale, (designBottom - designTop) * iconScale);
        }

        iconGraphics.newPath();
        for (i = 0; i < iconShape.rects.length; i++) {
            var shapeRect = iconShape.rects[i];
            addDesignRect(shapeRect[0], shapeRect[1], shapeRect[2], shapeRect[3]);
        }
        for (i = 0; i < iconShape.heads.length; i++) {
            var headShape = iconShape.heads[i];
            addArrowHeadPath(iconGraphics, toScreenX(headShape[0]), toScreenX(headShape[1]),
                originY + headShape[2] * iconScale, headShape[3] * iconScale);
        }
        var discRadius = ARROW_TYPE_ICON_LINE_WIDTH * iconScale / 2;
        for (i = 0; i < iconShape.discs.length; i++) {
            var discCenter = iconShape.discs[i];
            iconGraphics.ellipsePath(toScreenX(discCenter[0]) - discRadius, originY + discCenter[1] * iconScale - discRadius,
                discRadius * 2, discRadius * 2);
        }
        iconGraphics.fillPath(iconGraphics.newBrush(iconGraphics.BrushType.SOLID_COLOR, inkColor));

        for (i = 0; i < iconShape.lines.length; i++) {
            var shapeLine = iconShape.lines[i];
            /* 折れ線は1本ずつ newPath から描く（続けると前の線に積み重なる） / one path per polyline */
            iconGraphics.newPath();
            for (k = 0; k < shapeLine.length - 1; k++) {
                var pointX = toScreenX(shapeLine[k][0]);
                var pointY = originY + shapeLine[k][1] * iconScale;
                if (k === 0) iconGraphics.moveTo(pointX, pointY);
                else iconGraphics.lineTo(pointX, pointY);
            }
            iconGraphics.strokePath(iconGraphics.newPen(iconGraphics.PenType.SOLID_COLOR, inkColor, shapeLine[shapeLine.length - 1] * iconScale));
        }
    }

    // =========================================
    // ダイアログ / Dialog
    // =========================================

    /**
     * 対象に正方形が含まれるかを返す
     * @param {Array} rectangles - 対象の長方形・罫線
     * @returns {boolean} 正方形が1つでもあれば true
     */
    function hasSquare(rectangles) {
        for (var i = 0; i < rectangles.length; i++) {
            if (isSquarePath(rectangles[i])) return true;
        }
        return false;
    }

    /**
     * 線の矢印の線幅の初期値を、線の単位で返す。罫線ならその線幅、それ以外は短辺の DEFAULT_LINE_PERCENT ％
     * （入力欄は小数2桁まで。インチなど大きい単位でも 0 に丸まらないよう下限で止める）
     * @param {PathItem} firstTarget - 1つ目の対象
     * @param {{pointsPerUnit: number}} strokeUnit - 線の単位（getUnitInfo("strokeUnits")）
     * @returns {number} 線幅（線の単位）
     */
    function getDefaultLineWidth(firstTarget, strokeUnit) {
        var isRuleWithStroke = !firstTarget.closed && firstTarget.stroked && firstTarget.strokeWidth > 0;
        var widthInPoints = isRuleWithStroke ? firstTarget.strokeWidth : getArrowAxis(firstTarget).thickness * DEFAULT_LINE_PERCENT / 100;
        return Math.max(0.01, Math.round(ptToUnit(widthInPoints, strokeUnit) * 100) / 100);
    }

    /**
     * 正方形の方向（水平／垂直）のラジオボタンを、項目名の右に縦に並べる。
     * ラジオは同じ親の中だけ排他なので、2つを1つのグループに入れる
     * @param {Panel} parent - 追加先
     * @param {function(): void} onSwitch - 切り替えたときに呼ぶ
     * @returns {{row: Group, horizontalRadio: RadioButton, verticalRadio: RadioButton}} 行とラジオボタン
     */
    function addSquareAxisRadios(parent, onSwitch) {
        var squareAxisRow = parent.add("group");
        setupRow(squareAxisRow, "left", STEPPER_FIELD_SPACING);
        squareAxisRow.alignChildren = ["left", "top"];
        squareAxisRow.add("statictext", undefined, labelText("fieldLabel.squareAxis"));
        var radioColumn = squareAxisRow.add("group");
        radioColumn.orientation = "column";
        radioColumn.alignChildren = ["left", "top"];
        radioColumn.spacing = SQUARE_AXIS_RADIO_SPACING;
        var horizontalRadio = radioColumn.add("radiobutton", undefined, getLabel("radio.squareAxis.horizontal"));
        var verticalRadio = radioColumn.add("radiobutton", undefined, getLabel("radio.squareAxis.vertical"));
        horizontalRadio.value = true;
        horizontalRadio.onClick = verticalRadio.onClick = onSwitch;
        squareAxisRow.helpTip = horizontalRadio.helpTip = verticalRadio.helpTip = getLabel("tooltip.squareAxis");
        return { row: squareAxisRow, horizontalRadio: horizontalRadio, verticalRadio: verticalRadio };
    }

    /**
     * 項目名の列の幅だけ字下げしたチェックボックスを足す（入力欄の左端にそろえる）
     * @param {Panel} parent - 追加先
     * @param {string} labelKey - 文言の LABELS のパス
     * @param {string} tooltipKey - ツールチップの LABELS のパス
     * @param {boolean} initialValue - 初期値
     * @returns {Checkbox} チェックボックス
     */
    function addIndentedCheckbox(parent, labelKey, tooltipKey, initialValue) {
        var checkboxRow = parent.add("group");
        setupRow(checkboxRow, "left", STEPPER_FIELD_SPACING);
        checkboxRow.add("statictext", undefined, "").preferredSize.width = LABEL_WIDTH;
        var indentedCheckbox = checkboxRow.add("checkbox", undefined, getLabel(labelKey));
        indentedCheckbox.value = initialValue;
        indentedCheckbox.helpTip = getLabel(tooltipKey);
        return indentedCheckbox;
    }

    /**
     * 矢印の種類・太さ・高さ・角度・方向を指定するダイアログボックスを表示する
     * @param {Array} rectangles - 対象の長方形（プレビューに使う）
     * @returns {Object|null} arrowType・shaftRatio（塗り）・strokeWidth（線）・heightRatio・tipAngle（塗り・ホームベース）・isReversed・isBothEnds・isSquareVertical。キャンセルなら null
     */
    function showArrowDialog(rectangles) {
        var arrowPreview = createArrowPreview(rectangles);
        /* 線幅は環境設定の線の単位で入力する / stroke widths use the stroke units from Preferences */
        var strokeUnit = getUnitInfo("strokeUnits");
        /* 白フチのオフセットは定規の単位で入力する / the white outline offset uses ruler units */
        var rulerUnit = getUnitInfo();
        /* 塗りと線で太さを別々に覚え、切り替えたら戻す（塗りは％、線は線の単位。線の2種類は線幅を共有）
           remember the thickness for fill and stroke separately (% for fill, stroke units shared by both stroke types) */
        var thicknessByKind = { fill: DEFAULT_FILL_PERCENT, stroke: getDefaultLineWidth(rectangles[0], strokeUnit) };
        var thicknessFormats = {
            percent: { step: 1, unit: "%", min: 1, max: 100 },
            /* cm・インチなど 1 単位が大きいときは 0.1 刻み / step by 0.1 when one unit is large (cm, in) */
            strokeWidth: { step: unitToPt(1, strokeUnit) >= 2 ? 0.1 : 1, unit: " " + strokeUnit.label, min: 0.01, max: ptToUnit(1000, strokeUnit) }
        };
        /* 1つ目が罫線なら、線の矢印で始める / for a rule, start with the stroked arrow */
        var currentType = rectangles[0].closed ? "fill" : "line";

        var arrowDialog = new Window("dialog", getLabel("dialog.title"));
        setupWindow(arrowDialog);

        /* 左に［種類］パネル、右に［オプション］パネル / Type panel on the left, Options panel on the right */
        var columnsRow = arrowDialog.add("group");
        columnsRow.orientation = "row";
        columnsRow.alignChildren = ["left", "top"];
        columnsRow.spacing = COLUMN_SPACING;

        /* 種類のボタンと両矢印・反転のアイコン / the type buttons and direction toggles */
        var typePanel = columnsRow.add("panel", undefined, getLabel("panel.arrowType"));
        setupPanel(typePanel);
        typePanel.alignChildren = ["left", "top"];
        /* 種類のボタンと、その下の両矢印・反転のアイコン。列はパネルの幅いっぱいにして、アイコンを左右中央に置く
           the type buttons and the toggles below them; the column spans the panel so the toggles sit centered */
        var typeColumn = typePanel.add("group");
        typeColumn.orientation = "column";
        typeColumn.alignment = ["fill", "top"];
        typeColumn.alignChildren = ["left", "top"];
        typeColumn.spacing = TYPE_ICON_SPACING + DIRECTION_TOGGLE_TOP_MARGIN;
        var typeIcons = addArrowTypeIcons(typeColumn, currentType, switchType);
        var typeState = typeIcons[0].typeState;

        var directionRow = typeColumn.add("group");
        setupRow(directionRow, "center", TYPE_ICON_SPACING);
        var bothEndsToggle = addLinkToggle(directionRow, typeState.isBothEnds, function () {
            typeState.isBothEnds = bothEndsToggle.value;
            syncDirectionToggles();
            refreshPreview();
        }, DIRECTION_TOGGLE_SIZE, LINK_CHAIN_RATIO);
        bothEndsToggle.helpTip = getLabel("tooltip.bothEndsToggle");
        var reverseToggle = addSwapToggle(directionRow, typeState.isReversed, function () {
            typeState.isReversed = reverseToggle.value;
            syncDirectionToggles();
            refreshPreview();
        }, DIRECTION_TOGGLE_SIZE);
        reverseToggle.helpTip = getLabel("tooltip.reverseToggle");

        /* 正方形の方向は［種類］パネルの一番下 / the square axis goes at the bottom of the Type panel */
        var squareAxisRadios = addSquareAxisRadios(typePanel, refreshPreview);
        squareAxisRadios.row.enabled = hasSquare(rectangles);

        /* 右のカラムに［オプション］と［白フチ］のパネルを縦に積む / the right column stacks the Options and White Outline panels */
        var rightColumn = columnsRow.add("group");
        rightColumn.orientation = "column";
        rightColumn.alignChildren = ["fill", "top"];
        rightColumn.spacing = COLUMN_SPACING;
        rightColumn.margins = 0;

        /* 太さ・高さ・角度・先端補正・分割・拡張 / thickness, height, angle, tip adjustment and expand */
        var optionsPanel = rightColumn.add("panel", undefined, getLabel("panel.options"));
        setupPanel(optionsPanel);
        optionsPanel.alignChildren = ["left", "top"];

        /* 線の種類では、太さを変えると白フチのオフセットも太さの半分に合わせる / for the stroke types, the white outline offset follows half the thickness */
        var thicknessInput = addPreviewField("fieldLabel.thickness", "tooltip.thickness", {
            text: thicknessByKind.fill + thicknessFormats.percent.unit,
            step: thicknessFormats.percent.step, min: thicknessFormats.percent.min,
            max: thicknessFormats.percent.max, unit: thicknessFormats.percent.unit
        }, followThicknessWithWhiteEdgeOffset);
        applyThicknessFormat();
        var heightInput = addPreviewField("fieldLabel.height", "tooltip.height", {
            text: DEFAULT_HEIGHT_PERCENT + "%", step: 1, min: 1, max: 500, unit: "%"
        });
        var tipAngleInput = addPreviewField("fieldLabel.tipAngle", "tooltip.tipAngle", {
            text: DEFAULT_TIP_ANGLE + "°", step: 1, min: 1, max: 89, unit: "°"
        });

        /* 分割・拡張そのものは確定時だけ行うが、先端補正は分割・拡張に連動してプレビューに出るので描き直す
           expanding happens only on OK, but the tip adjustment follows it and shows in the preview, so redraw */
        var expandAppearanceCheckbox = addIndentedCheckbox(optionsPanel, "checkbox.expandAppearance", "tooltip.expandAppearance", false);
        expandAppearanceCheckbox.onClick = refreshPreview;

        /* 白フチ・オフセット・角の形状 / white outline, offset and joins */
        var whiteEdgePanel = rightColumn.add("panel", undefined, getLabel("panel.whiteEdge"));
        setupPanel(whiteEdgePanel);
        whiteEdgePanel.alignChildren = ["left", "top"];
        var whiteEdgeControls = addWhiteEdgeControls(whiteEdgePanel);
        var whiteEdgeCheckbox = whiteEdgeControls.checkbox;
        /* 線の白フチは分割・拡張したパスに付けるので、オンにしたら分割・拡張もオンにする
           the stroked arrows' outline goes on the expanded path, so turning it on also turns on Expand Appearance */
        whiteEdgeCheckbox.onClick = function () {
            if (whiteEdgeCheckbox.value) expandAppearanceCheckbox.value = true;
            syncFieldStates();
            refreshPreview();
        };
        for (var joinIndex = 0; joinIndex < whiteEdgeControls.joinRadios.length; joinIndex++) whiteEdgeControls.joinRadios[joinIndex].onClick = refreshPreview;
        syncFieldStates();

        var buttonRow = addButtonRow(arrowDialog);
        /* アウトライン表示を切り替えた回数が奇数なら、閉じるときにもう一度切り替えて戻す / an odd number of toggles is undone on close */
        var outlineToggleCount = 0;
        var outlineViewButton = buttonRow.leftGroup.add("button", undefined, getLabel("button.outlineView"));
        outlineViewButton.helpTip = getLabel("tooltip.outlineView");
        outlineViewButton.onClick = function () {
            app.executeMenuCommand("preview");
            outlineToggleCount++;
            app.redraw();
        };
        buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        /* 幅にかかわらず右寄せにするので alignRightOnlyButtonRow は呼ばない / always right-aligned, so alignRightOnlyButtonRow is not called */

        /**
         * ［オプション］パネルに、値を変えるとプレビューを描き直す数値欄を足す
         * @param {string} labelKey - 項目名の LABELS のパス
         * @param {string} tooltipKey - ツールチップの LABELS のパス
         * @param {Object} fieldOptions - text・step・min・max・unit（addSteppedField() と同じ）
         * @param {function(): void} [beforeRefresh] - 値が変わってプレビューを描き直す前に呼ぶ
         * @returns {EditText} 入力欄
         */
        function addPreviewField(labelKey, tooltipKey, fieldOptions, beforeRefresh) {
            fieldOptions.label = labelText(labelKey);
            fieldOptions.labelWidth = LABEL_WIDTH;
            fieldOptions.characters = FIELD_CHARACTERS;
            fieldOptions.onStep = function () {
                if (beforeRefresh) beforeRefresh();
                refreshPreview();
            };
            var numberInput = addSteppedField(optionsPanel, fieldOptions);
            numberInput.helpTip = getLabel(tooltipKey);
            redrawPreviewOnChange(numberInput, beforeRefresh);
            return numberInput;
        }

        /**
         * ［白フチ］パネルの中身（白フチのチェックボックス・オフセット・角の形状）を足す。
         * オフセットは定規の単位で、初めの種類に合わせた値（線は線幅の1/2、塗りは短辺の1/10）で始める
         * @param {Panel} parent - ［白フチ］パネル
         * @returns {{checkbox: Checkbox, offsetInput: EditText, joinRow: Group, joinRadios: RadioButton[]}} 作った部品
         */
        function addWhiteEdgeControls(parent) {
            var checkboxRow = parent.add("group");
            setupRow(checkboxRow, "left", STEPPER_FIELD_SPACING);
            checkboxRow.add("statictext", undefined, "").preferredSize.width = WHITE_EDGE_LABEL_WIDTH;
            var edgeCheckbox = checkboxRow.add("checkbox", undefined, getLabel("checkbox.whiteEdge"));
            edgeCheckbox.helpTip = getLabel("tooltip.whiteEdge");

            var offsetInput = addSteppedField(parent, {
                label: labelText("fieldLabel.whiteEdgeOffset"), labelWidth: WHITE_EDGE_LABEL_WIDTH,
                characters: FIELD_CHARACTERS, onStep: refreshPreview,
                text: formatStepperNumber(toRulerValue(getDefaultWhiteEdgeOffset())) + " " + rulerUnit.label,
                step: unitToPt(1, rulerUnit) >= 2 ? 0.1 : 1, min: 0, max: ptToUnit(1000, rulerUnit), unit: " " + rulerUnit.label
            });
            offsetInput.helpTip = getLabel("tooltip.whiteEdgeOffset");
            redrawPreviewOnChange(offsetInput);

            /* ラジオは同じ親の中だけ排他なので、縦に並べる列に2つとも入れる / radios are exclusive only within one parent, so both go in one column */
            var joinRow = parent.add("group");
            setupRow(joinRow, "left", STEPPER_FIELD_SPACING);
            joinRow.alignChildren = ["left", "top"];
            var joinLabel = joinRow.add("statictext", undefined, labelText("fieldLabel.whiteEdgeJoin"));
            joinLabel.preferredSize.width = WHITE_EDGE_LABEL_WIDTH;
            joinLabel.justify = "right";
            var joinRadioColumn = joinRow.add("group");
            joinRadioColumn.orientation = "column";
            joinRadioColumn.alignChildren = ["left", "top"];
            joinRadioColumn.spacing = WHITE_EDGE_JOIN_RADIO_SPACING;
            var joinRadios = [];
            for (var i = 0; i < WHITE_EDGE_JOIN_TYPES.length; i++) {
                joinRadios.push(joinRadioColumn.add("radiobutton", undefined, getLabel("radio.whiteEdgeJoin." + WHITE_EDGE_JOIN_TYPES[i])));
                joinRadios[i].helpTip = getLabel("tooltip.whiteEdgeJoin");
            }
            selectWhiteEdgeJoinForType(joinRadios, currentType);
            joinRow.helpTip = getLabel("tooltip.whiteEdgeJoin");
            return { checkbox: edgeCheckbox, offsetInput: offsetInput, joinRow: joinRow, joinRadios: joinRadios };
        }

        /**
         * 両矢印・反転のアイコンと種類のボタンの絵を、今の向きに合わせて描き直す（両矢印のときは反転をディム）
         * @returns {void}
         */
        function syncDirectionToggles() {
            setLinkToggleValue(bothEndsToggle, typeState.isBothEnds);
            setLinkToggleValue(reverseToggle, typeState.isReversed);
            setLinkToggleEnabled(reverseToggle, !typeState.isBothEnds);
            for (var i = 0; i < typeIcons.length; i++) redrawStepperGroup(typeIcons[i]);
        }

        /**
         * 確定時に分割・拡張するかを返す（［分割・拡張］か［白フチ］がオン）
         * @returns {boolean} 分割・拡張するなら true
         */
        function isExpandAppearanceOn() {
            return expandAppearanceCheckbox.value || whiteEdgeCheckbox.value;
        }

        /**
         * 白フチのオフセットの初期値（pt）を返す。線の種類は太さ（線幅）の半分、塗りの種類は長方形の短辺の WHITE_EDGE_RATIO
         * @returns {number} オフセット（pt）
         */
        function getDefaultWhiteEdgeOffset() {
            if (isStrokeArrowType(currentType)) return unitToPt(parseFloat(thicknessInput.text), strokeUnit) / 2;
            return getArrowAxis(rectangles[0]).thickness * WHITE_EDGE_RATIO;
        }

        /**
         * pt を定規の単位の値（小数2桁）にする
         * @param {number} points - 長さ（pt）
         * @returns {number} 定規の単位の値
         */
        function toRulerValue(points) {
            return Math.round(ptToUnit(points, rulerUnit) * 100) / 100;
        }

        /**
         * 白フチのオフセットの欄に値（pt）を書き込む
         * @param {number} points - オフセット（pt）
         * @returns {void}
         */
        function writeWhiteEdgeOffset(points) {
            var offsetInput = whiteEdgeControls.offsetInput;
            writeSteppedValue(offsetInput, toRulerValue(points), offsetInput.stepperGroup.stepOptions);
        }

        /**
         * 線の種類のとき、白フチのオフセットを太さの半分に合わせる（塗りの種類では何もしない）
         * @returns {void}
         */
        function followThicknessWithWhiteEdgeOffset() {
            if (isStrokeArrowType(currentType)) writeWhiteEdgeOffset(getDefaultWhiteEdgeOffset());
        }

        /**
         * 入力欄の直接入力でもプレビューを描き直す（部品の onChange による値の正規化のあとに呼ぶ）
         * @param {EditText} numberInput - addSteppedField() で作った入力欄
         * @param {function(): void} [beforeRefresh] - 正規化のあと、描き直す前に呼ぶ
         * @returns {void}
         */
        function redrawPreviewOnChange(numberInput, beforeRefresh) {
            var normalizeInput = numberInput.onChange;
            numberInput.onChange = function () {
                normalizeInput();
                if (beforeRefresh) beforeRefresh();
                refreshPreview();
            };
        }

        /**
         * 選ばれた種類に切り替え、その種類で覚えている太さを入力欄に戻す（塗りは％、線は線の単位に切り替える）
         * @returns {void}
         */
        function switchType() {
            var checkedType = getCheckedArrowType(typeIcons);
            /* option＋クリックで向きだけ変えたときは、太さの欄はそのまま / keep the field when only the direction changed */
            if (checkedType !== currentType) {
                thicknessByKind[getThicknessKind(currentType)] = parseFloat(thicknessInput.text);
                currentType = checkedType;
                applyThicknessFormat();
                selectWhiteEdgeJoinForType(whiteEdgeControls.joinRadios, currentType);
                writeWhiteEdgeOffset(getDefaultWhiteEdgeOffset());
            }
            /* option＋クリックで向きが変わったときのため / the click may have changed the direction */
            syncDirectionToggles();
            syncFieldStates();
            refreshPreview();
        }

        /**
         * 今の種類で使う欄だけを有効にする（塗りは太さ・高さ・角度、ホームベースは角度だけ、線は太さ・高さ・先端補正・分割・拡張）。
         * 白フチがオンのあいだ、分割・拡張はオンのままディムする。白フチのオフセット・角の形状は白フチがオンのときだけ使う
         * @returns {void}
         */
        function syncFieldStates() {
            var isPentagon = (currentType === "pentagon");
            setSteppedFieldEnabled(thicknessInput, !isPentagon);
            setSteppedFieldEnabled(heightInput, !isPentagon);
            setSteppedFieldEnabled(tipAngleInput, isPentagon || currentType === "fill");
            expandAppearanceCheckbox.enabled = isStrokeArrowType(currentType) && !whiteEdgeCheckbox.value;
            setSteppedFieldEnabled(whiteEdgeControls.offsetInput, whiteEdgeCheckbox.value);
            whiteEdgeControls.joinRow.enabled = whiteEdgeCheckbox.value;
        }

        /**
         * 種類から太さの区分を返す（線の2種類は線幅を共有する。ホームベースは太さを使わないので塗りの値を見せておく）
         * @param {string} arrowType - 種類（"fill" / "pentagon" / "line" / "roundLine"）
         * @returns {string} "fill" または "stroke"
         */
        function getThicknessKind(arrowType) {
            return isStrokeArrowType(arrowType) ? "stroke" : "fill";
        }

        /**
         * 太さの入力欄を今の種類の単位・範囲に切り替え、その区分で覚えている値を入れる
         * @returns {void}
         */
        function applyThicknessFormat() {
            var thicknessKind = getThicknessKind(currentType);
            var thicknessFormat = (thicknessKind === "fill") ? thicknessFormats.percent : thicknessFormats.strokeWidth;
            var stepOptions = thicknessInput.stepperGroup.stepOptions;
            stepOptions.step = thicknessFormat.step;
            stepOptions.unit = thicknessFormat.unit;
            stepOptions.min = thicknessFormat.min;
            stepOptions.max = thicknessFormat.max;
            writeSteppedValue(thicknessInput, thicknessByKind[thicknessKind], stepOptions);
        }

        /**
         * 今の指定を返す
         * @returns {Object} arrowType・shaftRatio（塗り。短辺に対する比率）・strokeWidth（線。pt）・heightRatio（短辺に対する比率）・tipAngle（塗り・ホームベース。度）・isReversed・isBothEnds・isSquareVertical・isWhiteEdge・whiteEdgeStyle（offset（pt）・joinType）・isTipAdjust（線）・isExpandAppearance（線）
         */
        function getArrowOptions() {
            var thicknessValue = parseFloat(thicknessInput.text);
            return {
                arrowType: currentType,
                shaftRatio: thicknessValue / 100,
                strokeWidth: unitToPt(thicknessValue, strokeUnit),
                heightRatio: parseFloat(heightInput.text) / 100,
                tipAngle: parseFloat(tipAngleInput.text),
                isReversed: typeState.isReversed,
                isBothEnds: typeState.isBothEnds,
                isSquareVertical: squareAxisRadios.verticalRadio.value,
                isWhiteEdge: whiteEdgeCheckbox.value,
                whiteEdgeStyle: {
                    offset: unitToPt(parseFloat(whiteEdgeControls.offsetInput.text), rulerUnit),
                    joinType: getCheckedWhiteEdgeJoin(whiteEdgeControls.joinRadios)
                },
                /* 線の白フチは分割・拡張が前提。先端補正は分割・拡張するときだけ行う / the stroked outline requires expanding; the tip adjustment goes with expanding */
                isTipAdjust: isExpandAppearanceOn(),
                isExpandAppearance: isExpandAppearanceOn()
            };
        }

        /**
         * ↑↓キーで種類を1つ前・次に切り替える（両端で止まる）。数値欄にカーソルがあるときは、その欄の増減に任せる
         * @param {KeyboardEvent} keyEvent - キーボードイベント
         * @returns {void}
         */
        function switchTypeByArrowKey(keyEvent) {
            if (keyEvent.keyName !== "Up" && keyEvent.keyName !== "Down") return;
            if (keyEvent.target && keyEvent.target.type === "edittext") return;
            var currentIndex = 0;
            for (var i = 0; i < typeIcons.length; i++) {
                if (typeIcons[i].value) currentIndex = i;
            }
            var nextIndex = Math.max(0, Math.min(typeIcons.length - 1, currentIndex + (keyEvent.keyName === "Down" ? 1 : -1)));
            keyEvent.preventDefault();
            if (nextIndex === currentIndex) return;
            for (var j = 0; j < typeIcons.length; j++) typeIcons[j].value = (j === nextIndex);
            switchType();
        }

        /**
         * プレビューを今の値で描き直す（プレビューは常にオン）
         * @returns {void}
         */
        function refreshPreview() {
            arrowPreview.show(getArrowOptions());
            app.redraw();
        }

        refreshPreview();
        /* 開いた直後は数値欄にカーソルを置かず、↑↓で種類を切り替えられるようにする / no field is focused at first, so ↑↓ switch the type */
        arrowDialog.addEventListener("keydown", switchTypeByArrowKey);

        addVersionFooter(arrowDialog);
        prepareDialogWindow(arrowDialog, SCRIPT_NAME);
        var dialogResult = arrowDialog.show();
        if (outlineToggleCount % 2 === 1) app.executeMenuCommand("preview");

        var arrowOptions = getArrowOptions();
        arrowPreview.clear();
        app.redraw();
        return (dialogResult === 1) ? arrowOptions : null;
    }

    // =========================================
    // 分割後のパスの整形 / Path cleanup after expanding
    // =========================================

    // パスの読み書き / Path data

    /**
     * 選択からパスを集める（グループ・複合パスの中も含む）
     * @param {Array} pageItems - 対象のページアイテム
     * @param {PathItem[]} foundPaths - 集めたパスの格納先
     * @returns {void}
     */
    function collectPaths(pageItems, foundPaths) {
        for (var i = 0; i < pageItems.length; i++) {
            var pageItem = pageItems[i];
            if (pageItem.typename === "PathItem") {
                foundPaths.push(pageItem);
            } else if (pageItem.typename === "GroupItem") {
                collectPaths(pageItem.pageItems, foundPaths);
            } else if (pageItem.typename === "CompoundPathItem") {
                collectPaths(pageItem.pathItems, foundPaths);
            }
        }
    }

    /**
     * パスのポイントを読み取る
     * @param {PathItem} pathItem - 対象のパス
     * @returns {Object[]} ポイント情報 {anchor, leftDirection, rightDirection, pointType} の配列
     */
    function readPathNodes(pathItem) {
        var pathPoints = pathItem.pathPoints;
        var pathNodes = [];
        for (var i = 0; i < pathPoints.length; i++) {
            pathNodes.push({
                anchor: pathPoints[i].anchor,
                leftDirection: pathPoints[i].leftDirection,
                rightDirection: pathPoints[i].rightDirection,
                pointType: pathPoints[i].pointType
            });
        }
        return pathNodes;
    }

    /**
     * ポイント情報でパスを作り直す
     * @param {PathItem} pathItem - 対象のパス
     * @param {Object[]} pathNodes - ポイント情報の配列（readPathNodes() と同じ形）
     * @returns {void}
     */
    function writePathNodes(pathItem, pathNodes) {
        var anchors = [];
        for (var i = 0; i < pathNodes.length; i++) anchors.push(pathNodes[i].anchor);
        pathItem.setEntirePath(anchors);
        var pathPoints = pathItem.pathPoints;
        for (var j = 0; j < pathNodes.length; j++) {
            pathPoints[j].pointType = pathNodes[j].pointType;
            pathPoints[j].leftDirection = pathNodes[j].leftDirection;
            pathPoints[j].rightDirection = pathNodes[j].rightDirection;
        }
    }

    /**
     * ポイント情報を複製する
     * @param {Object} pathNode - ポイント情報
     * @returns {Object} 複製
     */
    function copyPathNode(pathNode) {
        return { anchor: pathNode.anchor, leftDirection: pathNode.leftDirection, rightDirection: pathNode.rightDirection, pointType: pathNode.pointType };
    }

    // 丸型線端・ラウンド結合の円弧の作り直し / Rebuilding round cap and join arcs

    /**
     * 2点間の距離
     * @param {number[]} firstPoint - [x, y]
     * @param {number[]} secondPoint - [x, y]
     * @returns {number} 距離
     */
    function getPointDistance(firstPoint, secondPoint) {
        return getVectorLength(getEdgeVector(firstPoint, secondPoint));
    }

    /**
     * 中心から見た点の角度
     * @param {number[]} point - [x, y]
     * @param {Object} circle - {centerX, centerY}
     * @returns {number} ラジアン
     */
    function getAngleFromCenter(point, circle) {
        return Math.atan2(point[1] - circle.centerY, point[0] - circle.centerX);
    }

    /**
     * 円上の角度の位置に、接線方向の方向線を持つスムーズポイントを作る
     * @param {Object} circle - {centerX, centerY, radius}
     * @param {number} angle - 角度（ラジアン）
     * @param {number} handleLength - 方向線の長さ（符号で向きが変わる）
     * @param {number[]} [anchor] - アンカーの位置（省略時は円上の点）
     * @returns {Object} ポイント情報
     */
    function buildCircleNode(circle, angle, handleLength, anchor) {
        var dx = -Math.sin(angle) * handleLength;
        var dy = Math.cos(angle) * handleLength;
        var anchorPoint = anchor || [circle.centerX + circle.radius * Math.cos(angle), circle.centerY + circle.radius * Math.sin(angle)];
        return {
            anchor: anchorPoint,
            leftDirection: [anchorPoint[0] - dx, anchorPoint[1] - dy],
            rightDirection: [anchorPoint[0] + dx, anchorPoint[1] + dy],
            pointType: PointType.SMOOTH
        };
    }

    /**
     * 線の矢印のグループから、分割前の線の頂点を集める（丸型線端・ラウンド結合の円弧の中心）
     * @param {GroupItem} arrowGroup - 線の矢印のグループ
     * @returns {Array} 頂点 [[x, y], …]
     */
    function collectLineVertices(arrowGroup) {
        var linePaths = [];
        collectPaths([arrowGroup], linePaths);
        var vertices = [];
        for (var i = 0; i < linePaths.length; i++) {
            for (var j = 0; j < linePaths[i].pathPoints.length; j++) vertices.push(linePaths[i].pathPoints[j].anchor);
        }
        return vertices;
    }

    /**
     * 分割・拡張した丸型線端の矢印のパスで、円弧の部分を既知の中心と半径で作り直す。
     * 合体した外形の円弧は、どれも分割前の線の頂点を中心とする半径（線幅の1/2）の円で、外へふくらむ。
     * 両端のアンカーが同じ頂点から半径の距離にあるセグメントを円弧とみなし（分割で崩れた曲線や弦になった直線も含む）、
     * 同じ中心のセグメントが続く区間をまとめて、パスの向きに回る90°以下の円弧に置き換える。それ以外のセグメントはそのまま残す
     * @param {PathItem} pathItem - 分割後のパス（クローズパス）
     * @param {Array} arcCenters - 円弧の中心の候補（線の頂点） [[x, y], …]
     * @param {number} arcRadius - 円弧の半径（pt）
     * @returns {void}
     */
    function rebuildRoundArcs(pathItem, arcCenters, arcRadius) {
        if (!pathItem.closed) return;
        var pathNodes = readPathNodes(pathItem);
        var nodeCount = pathNodes.length;
        if (nodeCount < 2) return;
        var allowance = arcRadius * ARC_CENTER_TOLERANCE_RATIO;
        /* セグメント i（アンカー i → i+1）の円弧の中心。円弧でなければ null / center of segment i, or null when it is not an arc */
        var segmentCenters = [];
        var hasArc = false;
        for (var i = 0; i < nodeCount; i++) {
            segmentCenters.push(findSharedArcCenter(pathNodes[i].anchor, pathNodes[(i + 1) % nodeCount].anchor, arcCenters, arcRadius, allowance));
            if (segmentCenters[i]) hasArc = true;
        }
        if (!hasArc) return;
        /* 区間の切れ目から始める（全部が同じ円なら作り直さない） / start at a run boundary; leave a path that is one whole circle */
        var firstSegment = -1;
        for (var j = 0; j < nodeCount; j++) {
            if (segmentCenters[j] !== segmentCenters[(j + nodeCount - 1) % nodeCount]) {
                firstSegment = j;
                break;
            }
        }
        if (firstSegment < 0) return;

        var turnSign = getPathTurnSign(pathNodes);
        var resultNodes = [copyPathNode(pathNodes[firstSegment])];
        var segmentOffset = 0;
        while (segmentOffset < nodeCount) {
            var segmentIndex = (firstSegment + segmentOffset) % nodeCount;
            var arcCenter = segmentCenters[segmentIndex];
            var runLength = 1;
            while (arcCenter && segmentOffset + runLength < nodeCount
                && segmentCenters[(segmentIndex + runLength) % nodeCount] === arcCenter) runLength++;
            var endNode = copyPathNode(pathNodes[(segmentIndex + runLength) % nodeCount]);
            var isClosingSegment = (segmentOffset + runLength === nodeCount);
            if (arcCenter) {
                var arcNodes = buildArcRunNodes(resultNodes[resultNodes.length - 1], endNode, arcCenter, arcRadius, turnSign);
                resultNodes[resultNodes.length - 1].rightDirection = arcNodes[0].rightDirection;
                for (var k = 1; k < arcNodes.length - 1; k++) resultNodes.push(arcNodes[k]);
                endNode.leftDirection = arcNodes[arcNodes.length - 1].leftDirection;
            }
            /* 最後のセグメントは先頭のアンカーに戻るので、先頭の左の方向線だけ書き換える / the closing segment returns to the first anchor */
            if (isClosingSegment) {
                resultNodes[0].leftDirection = endNode.leftDirection;
            } else {
                resultNodes.push(endNode);
            }
            segmentOffset += runLength;
        }
        writePathNodes(pathItem, resultNodes);
    }

    /**
     * 2つのアンカーがどちらも半径の距離にある頂点を探す
     * @param {number[]} firstAnchor - [x, y]
     * @param {number[]} secondAnchor - [x, y]
     * @param {Array} arcCenters - 頂点 [[x, y], …]
     * @param {number} arcRadius - 半径（pt）
     * @param {number} allowance - 許容差（pt）
     * @returns {number[]|null} 見つかった頂点（arcCenters の要素そのもの）。なければ null
     */
    function findSharedArcCenter(firstAnchor, secondAnchor, arcCenters, arcRadius, allowance) {
        /* 同じ位置のアンカーどうし（長さ 0 のセグメント）は円弧にしない / skip zero-length segments */
        if (getPointDistance(firstAnchor, secondAnchor) < TOLERANCE) return null;
        for (var i = 0; i < arcCenters.length; i++) {
            if (Math.abs(getPointDistance(firstAnchor, arcCenters[i]) - arcRadius) > allowance) continue;
            if (Math.abs(getPointDistance(secondAnchor, arcCenters[i]) - arcRadius) > allowance) continue;
            return arcCenters[i];
        }
        return null;
    }

    /**
     * パスの回る向きを、アンカーの多角形の符号付き面積で返す
     * @param {Object[]} pathNodes - ポイント情報
     * @returns {number} 反時計回りなら 1、時計回りなら -1
     */
    function getPathTurnSign(pathNodes) {
        var signedArea = 0;
        for (var i = 0; i < pathNodes.length; i++) {
            var currentPoint = pathNodes[i].anchor;
            var nextPoint = pathNodes[(i + 1) % pathNodes.length].anchor;
            signedArea += currentPoint[0] * nextPoint[1] - nextPoint[0] * currentPoint[1];
        }
        return (signedArea >= 0) ? 1 : -1;
    }

    /**
     * 始点から終点まで、中心のまわりをパスの向きに回る円弧を、90°以下に分けたポイント列にする。
     * 両端は元のアンカー位置を使い、方向線だけ円の接線に合わせる
     * @param {Object} startNode - 始点のポイント
     * @param {Object} endNode - 終点のポイント
     * @param {number[]} arcCenter - 中心 [x, y]
     * @param {number} arcRadius - 半径（pt）
     * @param {number} turnSign - 回る向き（反時計回り 1、時計回り -1）
     * @returns {Object[]} ポイント情報（先頭は始点、末尾は終点）
     */
    function buildArcRunNodes(startNode, endNode, arcCenter, arcRadius, turnSign) {
        var circle = { centerX: arcCenter[0], centerY: arcCenter[1], radius: arcRadius };
        var startAngle = getAngleFromCenter(startNode.anchor, circle);
        /* パスの向きに回った角度（0〜360°） / angle swept in the path's direction (0–360°) */
        var sweep = (getAngleFromCenter(endNode.anchor, circle) - startAngle) * turnSign;
        while (sweep <= 0) sweep += 2 * Math.PI;
        while (sweep > 2 * Math.PI) sweep -= 2 * Math.PI;
        sweep *= turnSign;
        /* 当てはめの誤差で90°の倍数をわずかに超えても1つ増えないよう、少しの超過は許す / allow a little overshoot */
        var pieceCount = Math.max(1, Math.ceil(Math.abs(sweep) / (Math.PI / 2) - ARC_SPLIT_ALLOWANCE));
        var angleStep = sweep / pieceCount;
        var handleLength = 4 / 3 * Math.tan(angleStep / 4) * arcRadius;
        var arcNodes = [];
        for (var i = 0; i <= pieceCount; i++) {
            /* 両端は元のアンカー。ExtendScript は入れ子の三項演算子を誤評価するので if で分ける / ends keep the original anchors; nested ternaries misevaluate in ExtendScript */
            /* var は周をまたいで値が残るので、毎回 undefined から始める（中間は円上の点） / var keeps its value across iterations, so reset it */
            var anchor = undefined;
            if (i === 0) {
                anchor = startNode.anchor;
            } else if (i === pieceCount) {
                anchor = endNode.anchor;
            }
            arcNodes.push(buildCircleNode(circle, startAngle + angleStep * i, handleLength, anchor));
        }
        return arcNodes;
    }

    /**
     * 線の矢印を1つずつ［アピアランスを分割］し、曲線の部分を90°以下の円弧に置き換えてアンカーポイントを減らす。
     * 白フチの指定を渡すと、分割後のパスの背面に白フチを付ける（効果を掛けた直後は画面を更新してから実行する）
     * @param {PageItem[]} arrows - convertToArrow() でできた矢印
     * @param {number} roundRadius - 丸型線端・ラウンド結合の円弧の半径（線幅の1/2。pt）。線端なしなら 0
     * @param {{offset: number, joinType: string}|null} edgeStyle - 白フチのオフセット（pt）と角の形状。null なら付けない
     * @returns {PageItem[]} 分割後のオブジェクト（白フチ付きなら矢印ごとのグループ）
     */
    function expandArrows(arrows, roundRadius, edgeStyle) {
        var expandedItems = [];
        for (var i = 0; i < arrows.length; i++) {
            /* 線端・結合の円弧の中心は分割前の線の頂点 / the cap and join arcs are centered on the lines' vertices */
            var arcCenters = roundRadius > 0 ? collectLineVertices(arrows[i]) : [];
            selectOnly([arrows[i]]);
            app.executeMenuCommand("expandStyle");
            var resultItems = [];
            for (var j = 0; j < app.activeDocument.selection.length; j++) resultItems.push(app.activeDocument.selection[j]);
            /* 白フチは整理したパスから複製する / the outline is copied from the simplified paths */
            var expandedPaths = [];
            collectPaths(resultItems, expandedPaths);
            /* 線端なしは直線だけなので整形しない / butt-capped arrows are all straight, so leave them */
            for (var k = 0; ENABLE_PATH_CLEANUP && roundRadius > 0 && k < expandedPaths.length; k++) {
                rebuildRoundArcs(expandedPaths[k], arcCenters, roundRadius);
            }
            if (edgeStyle) {
                expandedItems.push(addWhiteEdgeBehind(resultItems, edgeStyle));
            } else {
                for (var m = 0; m < resultItems.length; m++) expandedItems.push(resultItems[m]);
            }
        }
        return expandedItems;
    }

    // =========================================
    // メイン / Main
    // =========================================

    (function () {
        if (app.documents.length === 0) {
            alert(getLabel("alert.noDocument"));
            return;
        }

        /* プレビューは選択を入れ替え・元を隠すので、キャンセル時に戻せるよう選択を控える
           the preview changes the selection and hides the sources, so keep the selection to restore on Cancel */
        var originalSelection = [];
        var selectedItems = app.activeDocument.selection;
        for (var j = 0; j < selectedItems.length; j++) originalSelection.push(selectedItems[j]);

        var rectangles = collectRectangles(originalSelection, []);
        if (rectangles.length === 0) {
            alert(getLabel("alert.noRectangle"));
            return;
        }

        var arrowOptions = showArrowDialog(rectangles);
        if (arrowOptions === null) {
            app.activeDocument.selection = originalSelection;
            return;
        }

        /* 確定は元の長方形をそのまま使う / commit on the original rectangles */
        var arrows = [];
        for (var i = 0; i < rectangles.length; i++) {
            arrows.push(convertToArrow(rectangles[i], arrowOptions));
        }
        if (arrowOptions.isExpandAppearance && isStrokeArrowType(arrowOptions.arrowType)) {
            var roundRadius = (arrowOptions.arrowType === "roundLine") ? arrowOptions.strokeWidth / 2 : 0;
            arrows = expandArrows(arrows, roundRadius, arrowOptions.isWhiteEdge ? arrowOptions.whiteEdgeStyle : null);
        }
        app.activeDocument.selection = arrows;
    })();

})();
