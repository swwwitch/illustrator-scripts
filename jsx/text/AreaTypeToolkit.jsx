#target illustrator
#targetengine "AreaTypeToolkitEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.AreaTypeToolkit
Meta-Default-language=ja
Name=エリア内文字ツールキット
Name[en]=Area type toolkit
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.7.7
Release-Date=2026-03-03
Tags=text,テキスト
X-com.swwwitch-Script-Name=AreaTypeToolkit
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AreaTypeToolkit.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AreaTypeToolkit.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/nfd6cc5e13654
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/AreaTypeToolkit.jsx
Description-BEGIN
[ja]
ポイント文字・パス上文字・図形からエリア内文字をつくり、そのまま体裁（サイズ・行送り・先頭ベースライン・行揃え・インデントなど）を調整します。エリア内文字を囲み罫とポイント文字に分離することもできます。
[en]
Builds area text from point text, text on a path, or a shape, and adjusts its formatting — size, leading, first baseline, justification, indents and more — in the same pass. It can also separate Area Type into a frame and point text.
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
    "Version": "1.7.7",
    "Name": "エリア内文字ツールキット",
    "X-com.swwwitch-Script-Name": "AreaTypeToolkit",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AreaTypeToolkit.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AreaTypeToolkit.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/nfd6cc5e13654",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/AreaTypeToolkit.jsx"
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

    /* 「選択した図形にダミーテキスト」で流し込むダミー文字 / Dummy text for "Dummy text in selected shape" */
    var DUMMY_TEXT_JA = "今日は15:00から予定外のミーティングがありました。疲れを癒すため、夕方に近くのカフェWAVEで、お気に入りの抹茶ラテを楽しみました。短い休憩でしたが、心が“ほっと”しました。";
    var DUMMY_TEXT_EN = "An unplanned meeting popped up at 3:00 PM today. To reset, I stopped by a nearby café for a matcha latte. It was a short break, but it helped me breathe and refocus.";

    /* ダミーテキストの優先フォント候補とサイズ / Preferred fonts and size for dummy text */
    var DUMMY_FONT_JA = ["HiraginoSans-W3", "Hiragino Sans W3"];
    var DUMMY_FONT_EN = ["MyriadPro-Regular", "Myriad Pro Regular", "MyriadPro", "Myriad"];
    var DUMMY_FONT_SIZE = 10;

    /* 日本語の組版の初期値（テキスト側で未設定のときに使う）/ Defaults for Japanese composition (used when the text has none set) */
    var DEFAULT_KINSOKU = "Soft_v2";   /* 弱い禁則 v2 / Loose v2 */
    var DEFAULT_MOJIKUMI_INDEX = 6;    /* ベタ組み / Solid */

    /* 種別プリセット（本文／見出し／メニュー／ボタン）。ラジオを押すと行送り・行揃え・禁則・文字組み・自動カーニング・タブをまとめて設定する。
       resetInsets はインデントを0、オフセットをOFFにする
       Role presets (Body / Heading / Menu / Button): one click sets leading, justification, kinsoku, mojikumi, auto kerning and tabs.
       resetInsets zeroes the indents and turns the offset off */
    var ROLE_PRESETS = {
        body: { leadingPercent: 160, justifyId: "lastLineLeft", kinsoku: "Soft_v2", mojikumiIndex: 6, kerning: "mono", alignId: "top", tabMode: "clear" },
        heading: { leadingPercent: 120, justifyId: "left", kinsoku: "Soft_v2", mojikumiIndex: 5, kerning: "metrics", alignId: "top", tabMode: "clear" },
        menu: { leadingPercent: 150, justifyId: "right", kinsoku: "Soft_v2", mojikumiIndex: 5, kerning: "metrics", alignId: "top", tabMode: "leader" },
        button: { leadingPercent: 110, justifyId: "center", kinsoku: "Soft_v2", mojikumiIndex: 5, kerning: "metrics", alignId: "center", tabMode: "clear", resetInsets: true }
    };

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

    /* 日英ラベル定義（カテゴリ別）/ Japanese-English labels grouped by category */
    var LABELS = {
        dialog: {
            title: { ja: "エリア内文字を調整", en: "Adjust Area Type" },
            convertTitle: { ja: "エリア内文字に変換", en: "Convert to Area Type" },
            separateTitle: { ja: "テキストを分離", en: "Separate Text" }
        },
        panel: {
            createMethod: { ja: "作成方法", en: "Creation method" },
            role: { ja: "種別", en: "Role" },
            frameHandling: { ja: "枠の処理", en: "Frame handling" },
            textHandling: { ja: "テキストの処理", en: "Text handling" },
            leading: { ja: "行送り", en: "Leading" },
            justification: { ja: "行揃え", en: "Justification" },
            textAlign: { ja: "垂直方向の配置", en: "Vertical alignment" },
            fontSize: { ja: "フォントサイズ", en: "Font size" },
            frameSize: { ja: "フレームサイズ", en: "Frame size" },
            indent: { ja: "インデント", en: "Indent" },
            kerningComposition: { ja: "カーニングと組版", en: "Kerning and composition" },
            offset: { ja: "オフセット", en: "Offset" }
        },
        radio: {
            strokeBlack: { ja: "枠を1pt黒に", en: "Frame: 1pt black" },
            hidePath: { ja: "枠を塗り・線なしに", en: "Frame: unpainted" },
            removePath: { ja: "枠を削除", en: "Delete frame" },
            keepPathStyle: { ja: "枠のスタイルを保持", en: "Frame: keep its style" },
            roleBody: { ja: "本文", en: "Body" },
            roleHeading: { ja: "見出し", en: "Heading" },
            roleMenu: { ja: "メニュー", en: "Menu" },
            roleButton: { ja: "ボタン", en: "Button" },
            kernMetrics: { ja: "メトリクス", en: "Metrics" },
            kernMono: { ja: "和文等幅", en: "Metrics - Roman Only" },
            kernOptical: { ja: "オプティカル", en: "Optical" },
            styleSimple: { ja: "シンプル", en: "Simple" },
            styleButton: { ja: "ボタン風", en: "Button style" },
            useShape: { ja: "選択した図形に流し込む", en: "Pour into selected shape" },
            useShapeDummy: { ja: "選択した図形にダミーテキスト", en: "Dummy text in selected shape" }
        },
        iconButton: {
            justifyLeft: { ja: "左揃え", en: "Left" },
            justifyCenter: { ja: "中央揃え", en: "Center" },
            justifyRight: { ja: "右揃え", en: "Right" },
            justifyLastLineLeft: { ja: "均等配置（最終行左揃え）", en: "Justify (last line left)" },
            justifyAllLines: { ja: "両端揃え", en: "Justify all lines" },
            alignTop: { ja: "上揃え", en: "Top" },
            alignCenter: { ja: "中央揃え", en: "Center" },
            alignBottom: { ja: "下揃え", en: "Bottom" },
            alignJustify: { ja: "均等配置", en: "Justify" }
        },
        dropdown: {
            firstBaselineAscent: { ja: "アセント", en: "Ascent" },
            firstBaselineCapHeight: { ja: "キャップハイト", en: "Cap Height" },
            firstBaselineLeading: { ja: "行送り", en: "Leading" },
            firstBaselineXHeight: { ja: "xハイト", en: "x Height" },
            firstBaselineEmBoxHeight: { ja: "仮想ボディの高さ", en: "Em Box Height" },
            firstBaselineFixed: { ja: "固定", en: "Fixed" },
            firstBaselineLegacy: { ja: "レガシー", en: "Legacy" },
            kinsokuNone: { ja: "なし", en: "None" },
            kinsokuHard: { ja: "強い禁則", en: "Strict" },
            kinsokuSoft: { ja: "弱い禁則", en: "Loose" },
            kinsokuSoftV2: { ja: "弱い禁則 v2", en: "Loose v2" },
            mojikumiNone: { ja: "なし", en: "None" },
            mojikumiLineEndFullHalf: { ja: "行末約物全角/半角", en: "Line-end punct full/half" },
            mojikumiPunctHalf: { ja: "約物半角", en: "Half-width punctuation" },
            mojikumiLineEndHalf: { ja: "行末約物半角", en: "Line-end punct half" },
            mojikumiLineEndFull: { ja: "行末約物全角", en: "Line-end punct full" },
            mojikumiPunctFull: { ja: "約物全角", en: "Full-width punctuation" },
            mojikumiTight: { ja: "ツメ組み", en: "Tight" },
            mojikumiSolid: { ja: "ベタ組み", en: "Solid" }
        },
        checkbox: {
            autoSize: { ja: "自動サイズ調整", en: "Auto-size" },
            resolveOverset: { ja: "文字あふれを解消", en: "Clear overset" },
            forceLineBreaks: { ja: "見かけの改行を強制改行に変換", en: "Convert visual line breaks to hard returns" },
            removeLineBreaks: { ja: "改行・強制改行を削除", en: "Remove returns and line breaks" }
        },
        button: {
            convert: { ja: "変換", en: "Convert" },
            shrinkToFit: { ja: "文字あふれ解消", en: "Clear overset" },
            fitFontSize: { ja: "枠にフィット", en: "Fit to frame" },
            separateText: { ja: "テキストを分離...", en: "Separate text..." },
            ok: { ja: "OK", en: "OK" },
            cancel: { ja: "キャンセル", en: "Cancel" }
        },
        fieldLabel: {
            leadingPercent: { ja: "行送り", en: "Leading" },
            leadingEffective: { ja: "実寸", en: "Actual" },
            width: { ja: "幅", en: "Width" },
            height: { ja: "高さ", en: "Height" },
            charsPerLine: { ja: "文字" },  /* 日本語UIだけ / Japanese UI only */
            autoKern: { ja: "自動カーニング", en: "Auto kerning" },
            kinsoku: { ja: "禁則", en: "Kinsoku" },
            mojikumi: { ja: "文字組み", en: "Mojikumi" },
            indentLeft: { ja: "左", en: "Left" },
            indentRight: { ja: "右", en: "Right" },
            firstBaseline: { ja: "先頭ベースラインの位置", en: "First Baseline" },
            firstBaselineMin: { ja: "最小", en: "Min" }
        },
        tooltip: {
            styleSimple: {
                ja: "ポイント文字の実寸＋1ptの長方形をフレームにします。",
                en: "Uses a rectangle the size of the point text plus 1pt as the frame."
            },
            styleButton: {
                ja: "幅1.2倍・高さ1.8倍の長方形をフレームにし、行揃えとテキストの配置を中央にします。",
                en: "Uses a rectangle 1.2x wide and 1.8x tall, with the text centered both ways."
            },
            useShape: {
                ja: "選択した図形を複製してフレームにし、選択したテキストを流し込みます。複数組を選べます。",
                en: "Duplicates each selected shape as a frame and pours the selected text into it. Several pairs at once."
            },
            useShapeDummy: {
                ja: "選択した図形自体をエリア内文字にして、ダミー文字を流し込みます。",
                en: "Turns each selected shape itself into Area Type and fills it with dummy text."
            },
            shrinkToFit: {
                ja: "あふれが消えるまでフォントサイズを縮小します。改行を含むテキストには使えません。サイズが混在していると1つのサイズに揃います。",
                en: "Shrinks the font until the overset clears. Not available for text with line breaks. Mixed sizes are flattened to a single size."
            },
            fitFontSize: {
                ja: "あふれるまで拡大してから縮小し、枠いっぱいに収めます。改行を含むテキストには使えません。",
                en: "Grows until it oversets, then shrinks to fill the frame. Not available for text with line breaks."
            },
            autoSize: {
                ja: "エリア内文字の自動サイズ調整。クリックするとその場で反映されます。ONのまま［文字あふれ解消］［枠にフィット］を押すと、いったんOFFにして実行し、またONに戻します。",
                en: "Area Type auto-sizing. Applied as soon as you click. Clear overset and Fit to frame switch it off for the pass and back on afterwards."
            },
            leading: {
                ja: "自動行送り量（%）。実寸＝フォントサイズ×%。実寸に入力すると%を逆算します。固定行送りのテキストでは空で開きます。",
                en: "Auto-leading amount in %. Actual = font size x %. Enter an actual value to back-calculate the %. Empty for text with a fixed leading."
            },
            textAlign: {
                ja: "フレーム内でのテキストの縦位置。クリックするとその場で反映されます。",
                en: "Vertical placement inside the frame. Applied as soon as you click."
            },
            charsPerLine: {  /* 日本語UIだけ / Japanese UI only */
                ja: "1行の文字数から幅を逆算します。種別が見出し・メニュー・ボタンのときは使えません。"
            },
            roleBody: {
                ja: "本文向けの設定をまとめて適用します（行送り160%・均等配置（最終行左揃え）・弱い禁則 v2・ベタ組み・和文等幅・上揃え）。タブ設定は削除します。",
                en: "Applies the body-text preset (160% leading, justify with last line left, top alignment). Tab stops are cleared."
            },
            roleHeading: {
                ja: "見出し向けの設定をまとめて適用します（行送り120%・左揃え・弱い禁則 v2・ツメ組み・メトリクス・上揃え）。タブ設定は削除します。",
                en: "Applies the heading preset (120% leading, left, top alignment). Tab stops are cleared."
            },
            roleMenu: {
                ja: "メニュー向けの設定をまとめて適用します（行送り150%・右揃え・弱い禁則 v2・ツメ組み・メトリクス・上揃え）。各段落に右揃えタブ（リーダー「...」／400pt）を設定します。行揃えを変えると指定が解除され、タブ設定も削除されます。",
                en: "Applies the menu preset (150% leading, right, top alignment) and sets a right-aligned tab with a leader at 400pt on every paragraph. Changing the justification drops this role and clears the tab stops."
            },
            roleButton: {
                ja: "ボタン向けの設定をまとめて適用します（行送り110%・中央揃え・弱い禁則 v2・ツメ組み・メトリクス・中央揃え（垂直方向）・インデント0・オフセットOFF）。タブ設定は削除します。",
                en: "Applies the button preset (110% leading, center, vertically centered, zero indents, offset off). Tab stops are cleared."
            },
            autoKern: {
                ja: "自動カーニングを全文字に適用します。メトリクスではOpenTypeのプロポーショナルメトリクスをON、和文等幅・オプティカルではOFFにします。設定が混在しているときは未選択で、そのままなら変更しません。",
                en: "Applies auto kerning to every character. Metrics turns OpenType Proportional Metrics on; Metrics - Roman Only and Optical turn it off. With mixed settings nothing is selected and nothing is changed."
            },
            kinsoku: {
                ja: "段落の禁則処理（なし／強い禁則／弱い禁則など）をまとめて適用します。",
                en: "Applies a kinsoku (line-break) set to the paragraphs (None / Strict / Loose and so on)."
            },
            mojikumi: {
                ja: "文字組みアキ量設定を全段落に適用します。設定が混在しているときは選択が空になり、そのままなら変更しません。",
                en: "Applies a mojikumi spacing set to every paragraph. With mixed settings the menu opens empty and nothing is changed."
            },
            linkIndents: { ja: "左インデントの値を右にも適用します。", en: "Applies the left indent value to the right as well." },
            offset: {
                ja: "エリア内文字オプションの「間隔」（テキストと枠のあいだ）を設定します。［テキストを分離...］では、この分だけ囲み罫を外側に広げます。",
                en: "Sets the inset spacing between the text and the frame (Area Type Options). Separate text... grows the rectangle outward by the same amount."
            },
            firstBaseline: {
                ja: "エリア内文字オプションの「先頭ベースラインの位置」と「最小」を設定します。触らなければ元の設定のまま変更しません。",
                en: "Sets First Baseline and Min (Area Type Options). Left as is unless you change them."
            },
            keepPathStyle: {
                ja: "エリア内文字の枠（パス）を、塗り・線ごとそのまま残します。形も元のまま（長方形に置き換えず、オフセット分も広げません）。",
                en: "Keeps the Area Type's own path with its fill and stroke, in its original shape (not replaced by a rectangle, not grown by the offset)."
            },
            separateText: {
                ja: "エリア内文字を、枠（パス）とポイント文字に分解します。枠の処理は次のダイアログボックスで選びます。選択したエリア内文字をまとめて処理します。",
                en: "Breaks Area Type apart into a frame path plus point text. The next dialog picks how the frame is handled. Every selected Area Type frame is processed at once."
            },
            resolveOverset: {
                ja: "あふれている文字が隠れたまま分離されないよう、枠の高さを全文が収まる高さまで広げてから分解します。あふれていないフレームには何もしません。",
                en: "Grows the frame until the whole text fits before separating, so no overset character is left hidden. Frames without overset are untouched."
            },
            forceLineBreaks: {
                ja: "エリア内文字で折り返していた位置に改行を入れ、見た目の行分けをポイント文字でも保ちます。OFFにすると段落ごとに1行につながります。",
                en: "Inserts a return where the Area Type wrapped, so the point text keeps the same line breaks. When off, each paragraph becomes a single long line."
            },
            removeLineBreaks: {
                ja: "改行と強制改行をすべて削除し、1行のポイント文字にします。ONのあいだ［見かけの改行を強制改行に変換］は使えません。",
                en: "Removes every return and forced line break, so the point text becomes a single line. While on, Convert visual line breaks is unavailable."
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
            selectText: {
                ja: "ポイント文字・パス上文字・エリア内文字・図形を選択してください。",
                en: "Select point type, type on a path, Area Type, or a shape."
            },
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            lineBreakNotSupported: {
                ja: "改行を含むテキストには対応していません。改行のないテキストを選択してください。",
                en: "Text containing line breaks is not supported. Select text without line breaks."
            },
            convertFailed: {
                ja: "変換できる対象がありませんでした。ポイント文字や閉じたパスを選択してください。",
                en: "Nothing could be converted. Select point text or a closed path."
            },
            separateFailed: {
                ja: "分離できるエリア内文字がありませんでした。ロックや非表示になっていないか確認してください。",
                en: "No Area Type could be separated. Check whether the frames are locked or hidden."
            },
            actionFailed: { ja: "アクションを読み込めませんでした。", en: "Could not load the action." }
        }
    };

    // =========================================
    // 単位 / Units
    // =========================================

    /* 単位テーブル（配列の添字が rulerType コードと一致：0=in, 1=mm, 2=pt …）/ Unit table; the array index equals the rulerType code */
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
     * 設定キーごとの単位情報を取得する
     * @param {string} prefKey - 環境設定キー（省略時は "rulerType"）
     * @returns {{code: number, label: string, pointsPerUnit: number}} 単位情報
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

    // -----------------------------------------
    // ∧∨付きの数値欄 / Number fields with steppers
    // -----------------------------------------
    /**
     * 左に∧∨を付けた数値欄を追加する（下限0。増減後の処理は setFieldStepCallback() で入れる）
     * @param {Group} parentGroup - 追加先
     * @param {string} initialText - 欄の初期値
     * @param {string} [unitLabel] - 欄の中に表示する単位（例 "mm"。省略すると単位なし）
     * @returns {EditText} 追加した数値欄（∧∨は .stepperGroup、設定は .stepOptions で参照できる）
     */
    function addSteppedEditText(parentGroup, initialText, unitLabel) {
        var stepOptions = { min: 0 }; /* 負の値は受け付けない / no negatives */
        /* 単位は欄の中に「12 mm」の形で出す / The unit sits inside the field, as in "12 mm" */
        if (unitLabel) { stepOptions.unit = " " + unitLabel; }
        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var stepperFieldGroup = parentGroup.add("group");
        stepperFieldGroup.orientation = "row";
        stepperFieldGroup.alignChildren = ["left", "center"];
        stepperFieldGroup.spacing = 0;
        stepperFieldGroup.margins = 0;
        var numberField;
        var numberStepper = addStepper(stepperFieldGroup, function () { return numberField; }, stepOptions);
        numberField = stepperFieldGroup.add("edittext", undefined, (initialText !== "" && unitLabel) ? initialText + stepOptions.unit : initialText);
        numberField.stepOptions = stepOptions;
        numberField.stepperGroup = numberStepper;
        bindSteppedArrowKeys(numberField, numberStepper);
        /* 数値だけ入力したときも単位を付け直す（ステップボタン部品は式や換算のときしか書き戻さない）
           Re-append the unit after a bare number; the stepper part only rewrites expressions and conversions */
        if (unitLabel) {
            numberField.addEventListener("change", function () {
                if (/^\s*-?(\d+\.?\d*|\.\d+)\s*$/.test(numberField.text)) { setFieldNumber(numberField, parseFloat(numberField.text)); }
            });
        }
        return numberField;
    }

    /**
     * ∧∨・↑↓キーで値を変えたあとに呼ぶ処理を登録する
     * @param {EditText} numberField - addSteppedEditText() で作った数値欄
     * @param {Function} onStepCallback - 値を変えたあとに呼ぶ処理
     * @returns {void}
     */
    function setFieldStepCallback(numberField, onStepCallback) {
        numberField.stepOptions.onStep = function () { onStepCallback(); };
    }

    /**
     * 数値欄に値を書き込む（欄の単位を付ける。空文字ならそのまま空にする）
     * @param {EditText} numberField - addSteppedEditText() で作った数値欄
     * @param {number|string} value - 書き込む値
     * @returns {void}
     */
    function setFieldNumber(numberField, value) {
        if (value === "" || value === null || isNaN(value)) {
            numberField.text = "";
            return;
        }
        numberField.text = formatStepperNumber(Number(value)) + (numberField.stepOptions.unit || "");
    }

    /**
     * 数値欄の有効／無効を∧∨ごと切り替える（∧∨は自作描画なので描き直してディム表示をそろえる）
     * @param {EditText} numberField - addSteppedEditText() で作った数値欄
     * @param {boolean} isEnabled - 有効にするなら true
     * @returns {void}
     */
    function setSteppedEditTextEnabled(numberField, isEnabled) {
        numberField.enabled = isEnabled;
        numberField.stepperGroup.enabled = isEnabled;
        redrawSteppersIn(numberField.stepperGroup);
    }

    // =========================================
    // パネルレイアウト / Panel layout
    // =========================================

    /* 禁則・文字組みポップアップの幅 / Width of the kinsoku and mojikumi popups */
    var JP_DROPDOWN_WIDTH = 140;
    /* 日本語UIだけの項目（カーニングと組版パネル・［　］文字欄）を出すか。英語UIでは禁則・文字組みに触らず、
       欧文は字幅が一定でなく字詰めの計算が合わないため出さない
       Whether to show the Japanese-UI-only controls (kerning and composition panel, chars-per-line field). The English UI
       leaves kinsoku and mojikumi alone, and Roman glyph widths vary, so the chars-per-line math does not hold */
    var SHOW_JA_ONLY_CONTROLS = (uiLang === "ja");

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

    var ICON_BUTTON_SIZE = 26;             /* 行揃え・配置のアイコンボタンの一辺 / side of the icon buttons */
    var SMALL_FIELD_CHARACTERS = 6;        /* 数値欄の文字数（単位込み）/ width of a number field, unit included */
    var SIZE_FIELD_CHARACTERS = 7;         /* 幅・高さ欄の文字数（単位込み）/ width of the width and height fields, unit included */
    var ROW_GAP_HEIGHT = 5;                /* 行のあいだの空き / gap between rows */

    /**
     * ラジオ群から1つだけを選択状態にする（null ならすべて外す）
     * @param {RadioButton[]} radioButtons - ラジオボタンの配列
     * @param {RadioButton|null} targetRadio - 選択するラジオボタン
     * @returns {void}
     */
    function selectRadio(radioButtons, targetRadio) {
        for (var i = 0; i < radioButtons.length; i++) {
            radioButtons[i].value = (radioButtons[i] === targetRadio);
        }
    }

    /**
     * ラジオ群にクリック時の排他制御を割り当てる（パネルをまたいでも1つだけ選ばれるように）
     * @param {RadioButton[]} radioButtons - ラジオボタンの配列
     * @param {Function} [onSelect] - 選んだあとに呼ぶ処理（引数は選んだラジオボタン）
     * @returns {void}
     */
    function bindExclusiveRadios(radioButtons, onSelect) {
        for (var i = 0; i < radioButtons.length; i++) {
            (function (clickedRadio) {
                clickedRadio.onClick = function () {
                    selectRadio(radioButtons, clickedRadio);
                    if (typeof onSelect === "function") { onSelect(clickedRadio); }
                };
            })(radioButtons[i]);
        }
    }

    // =========================================
    // アイコンボタン（行揃え／テキストの配置）/ Icon buttons (justification and text alignment)
    //   UnifiedTypePalette.jsx（原典は Keep_TextPosition.jsx）から移植
    //   Ported from UnifiedTypePalette.jsx (originally Keep_TextPosition.jsx)
    // =========================================

    /* 行揃えの選択肢（id・ラベル・Justification 値・アイコン種別・ショートカット）
       Justification options (id, label, Justification value, icon type, shortcut key) */
    var JUSTIFY_OPTIONS = [
        { id: "left", labelKey: "iconButton.justifyLeft", value: Justification.LEFT, icon: "left", shortcut: "L" },
        { id: "center", labelKey: "iconButton.justifyCenter", value: Justification.CENTER, icon: "center", shortcut: "C" },
        { id: "right", labelKey: "iconButton.justifyRight", value: Justification.RIGHT, icon: "right", shortcut: "R" },
        { id: "lastLineLeft", labelKey: "iconButton.justifyLastLineLeft", value: Justification.FULLJUSTIFYLASTLINELEFT, icon: "justifyLeft", shortcut: "J" },
        { id: "allLines", labelKey: "iconButton.justifyAllLines", value: Justification.FULLJUSTIFY, icon: "justifyAll", shortcut: "F" }
    ];

    /**
     * 行揃え id から Justification 値を引く
     * @param {string} justifyId - 行揃え id
     * @returns {Justification} Justification 値（見つからなければ LEFT）
     */
    function getJustificationValue(justifyId) {
        for (var i = 0; i < JUSTIFY_OPTIONS.length; i++) {
            if (JUSTIFY_OPTIONS[i].id === justifyId) return JUSTIFY_OPTIONS[i].value;
        }
        return Justification.LEFT;
    }

    /**
     * Justification 値から行揃え id を引く
     * @param {Justification} justificationValue - Justification 値
     * @returns {string} 行揃え id（見つからなければ "left"）
     */
    function getJustificationId(justificationValue) {
        for (var i = 0; i < JUSTIFY_OPTIONS.length; i++) {
            if (JUSTIFY_OPTIONS[i].value === justificationValue) return JUSTIFY_OPTIONS[i].id;
        }
        return "left";
    }

    /* テキストの配置の選択肢（id・ラベル・ダイナミックアクションの値・アイコン種別）
       Text-alignment options (id, label, dynamic-action value, icon type) */
    var ALIGN_OPTIONS = [
        { id: "top", labelKey: "iconButton.alignTop", value: 0, icon: "top" },
        { id: "center", labelKey: "iconButton.alignCenter", value: 1, icon: "center" },
        { id: "bottom", labelKey: "iconButton.alignBottom", value: 2, icon: "bottom" },
        { id: "justify", labelKey: "iconButton.alignJustify", value: 3, icon: "justify" }
    ];

    /**
     * 配置 id からアクションの値を引く
     * @param {string} alignId - 配置 id
     * @returns {number} アクションの値（見つからなければ 0＝上揃え）
     */
    function getAlignmentValue(alignId) {
        for (var i = 0; i < ALIGN_OPTIONS.length; i++) {
            if (ALIGN_OPTIONS[i].id === alignId) return ALIGN_OPTIONS[i].value;
        }
        return 0;
    }

    /**
     * アクションの値から配置 id を引く
     * @param {number|null} alignmentValue - アクションの値
     * @returns {string} 配置 id（見つからなければ "top"）
     */
    function getAlignmentId(alignmentValue) {
        for (var i = 0; i < ALIGN_OPTIONS.length; i++) {
            if (ALIGN_OPTIONS[i].value === alignmentValue) return ALIGN_OPTIONS[i].id;
        }
        return "top";
    }

    /**
     * 環境設定の UI の明るさが明るい側か（0=最暗〜1=最明。0.5 は暗い側に含める）
     * @returns {boolean} 明るい側なら true
     */
    function isLightUI() {
        /* 読めない環境では暗い側として扱う / Treat an unreadable preference as dark */
        try {
            return app.preferences.getRealPreference("uiBrightness") > 0.5;
        } catch (e) {
            return false;
        }
    }

    /**
     * テーマと選択状態に応じたボタンの配色を返す
     * @param {boolean} isLight - 明るい UI か
     * @param {boolean} isActive - 選択中か
     * @returns {{bg: number[], border: number[]|null, line: number[]}} 背景・枠・罫線の色
     */
    function getIconButtonColors(isLight, isActive) {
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
     * 行揃えアイコンの行ごとの線の長さを返す
     * @param {string} iconType - アイコン種別
     * @param {number} longWidth - 長い線の長さ
     * @param {number} shortWidth - 短い線の長さ
     * @returns {number[]} 4行ぶんの線の長さ
     */
    function getJustifyLineWidths(iconType, longWidth, shortWidth) {
        if (iconType === "justifyAll") return [longWidth, longWidth, longWidth, longWidth];
        if (iconType === "justifyLeft") return [longWidth, longWidth, longWidth, shortWidth];
        return [longWidth, shortWidth, longWidth, shortWidth];
    }

    /**
     * 行揃えアイコンの線の開始 X（アイコン種別ごとに左／中央／右）を返す
     * @param {string} iconType - アイコン種別
     * @param {number} buttonWidth - ボタンの幅
     * @param {number} lineWidth - 線の長さ
     * @returns {number} 開始 X
     */
    function getJustifyLineX(iconType, buttonWidth, lineWidth) {
        var sideMargin = 5;
        if (iconType === "right") return buttonWidth - sideMargin - lineWidth;
        if (iconType === "center") return Math.round((buttonWidth - lineWidth) / 2);
        return sideMargin;
    }

    /**
     * 行揃えアイコンの罫線を描く
     * @param {ScriptUIGraphics} graphics - ボタンの graphics
     * @param {string} iconType - アイコン種別
     * @param {number} buttonWidth - ボタンの幅
     * @param {number[]} lineColor - 線の色
     * @returns {void}
     */
    function drawJustifyIconLines(graphics, iconType, buttonWidth, lineColor) {
        var linePen = graphics.newPen(graphics.PenType.SOLID_COLOR, lineColor, 1.2);
        var rowYs = [7, 11, 15, 19];
        var lineWidths = getJustifyLineWidths(iconType, 15, 10);
        for (var i = 0; i < rowYs.length; i++) {
            var lineWidth = lineWidths[i];
            var lineStartX = getJustifyLineX(iconType, buttonWidth, lineWidth);
            graphics.newPath();
            graphics.moveTo(lineStartX, rowYs[i]);
            graphics.lineTo(lineStartX + lineWidth, rowYs[i]);
            graphics.strokePath(linePen);
        }
    }

    /**
     * テキストの配置アイコンの行の Y 位置（上寄せ／中央／下寄せ／均等）を返す
     * @param {string} iconType - アイコン種別
     * @returns {number[]} 3行ぶんの Y 位置
     */
    function getAlignRowYs(iconType) {
        if (iconType === "center") return [9, 13, 17];
        if (iconType === "bottom") return [11, 15, 19];
        if (iconType === "justify") return [7, 13, 19];
        return [7, 11, 15];
    }

    /**
     * テキストの配置アイコンの罫線を描く（幅は3本とも同じで左右中央）
     * @param {ScriptUIGraphics} graphics - ボタンの graphics
     * @param {string} iconType - アイコン種別
     * @param {number} buttonWidth - ボタンの幅
     * @param {number[]} lineColor - 線の色
     * @returns {void}
     */
    function drawAlignIconLines(graphics, iconType, buttonWidth, lineColor) {
        var linePen = graphics.newPen(graphics.PenType.SOLID_COLOR, lineColor, 1.2);
        var lineWidth = 14;
        var lineStartX = Math.round((buttonWidth - lineWidth) / 2);
        var rowYs = getAlignRowYs(iconType);
        for (var i = 0; i < rowYs.length; i++) {
            graphics.newPath();
            graphics.moveTo(lineStartX, rowYs[i]);
            graphics.lineTo(lineStartX + lineWidth, rowYs[i]);
            graphics.strokePath(linePen);
        }
    }

    /**
     * アイコンボタンの背景を描く（描けなければ OS 標準のボタンを描く）
     * @param {ScriptUIGraphics} graphics - ボタンの graphics
     * @param {number} buttonWidth - ボタンの幅
     * @param {number} buttonHeight - ボタンの高さ
     * @param {Object} colors - getIconButtonColors() の戻り値
     * @returns {void}
     */
    function drawIconButtonBackground(graphics, buttonWidth, buttonHeight, colors) {
        try {
            graphics.rectPath(0, 0, buttonWidth, buttonHeight);
            graphics.fillPath(graphics.newBrush(graphics.BrushType.SOLID_COLOR, colors.bg));
            if (colors.border) {
                graphics.rectPath(0, 0, buttonWidth, buttonHeight);
                graphics.strokePath(graphics.newPen(graphics.PenType.SOLID_COLOR, colors.border, 1));
            }
        } catch (e) {
            try { graphics.drawOSControl(); } catch (e0) { }
        }
    }

    /**
     * 行揃えボタンを描く（テーマ・選択状態に対応）
     * @param {Button} iconButton - 描くボタン
     * @param {boolean} isActive - 選択中か
     * @param {boolean} isLight - 明るい UI か
     * @returns {void}
     */
    function drawJustifyIcon(iconButton, isActive, isLight) {
        var colors = getIconButtonColors(isLight, isActive);
        drawIconButtonBackground(iconButton.graphics, iconButton.size[0], iconButton.size[1], colors);
        drawJustifyIconLines(iconButton.graphics, iconButton.iconType, iconButton.size[0], colors.line);
    }

    /**
     * テキストの配置ボタンを描く（テーマ・選択状態に対応）
     * @param {Button} iconButton - 描くボタン
     * @param {boolean} isActive - 選択中か
     * @param {boolean} isLight - 明るい UI か
     * @returns {void}
     */
    function drawAlignIcon(iconButton, isActive, isLight) {
        var colors = getIconButtonColors(isLight, isActive);
        drawIconButtonBackground(iconButton.graphics, iconButton.size[0], iconButton.size[1], colors);
        drawAlignIconLines(iconButton.graphics, iconButton.iconType, iconButton.size[0], colors.line);
    }

    // =========================================
    // カーニングと組版（自動カーニング・禁則・文字組みアキ量設定）/ Kerning and composition (auto kerning, kinsoku and mojikumi)
    //   UnifiedTypePalette.jsx から移植 / Ported from UnifiedTypePalette.jsx
    // =========================================

    /* 自動カーニングの選択肢（和文等幅は欧文だけメトリクス＝METRICSROMANONLY）
       Auto-kerning choices (Metrics - Roman Only is METRICSROMANONLY) */
    var KERNING_CHOICES = [
        { id: "metrics", labelKey: "radio.kernMetrics", value: AutoKernType.AUTO },
        { id: "mono", labelKey: "radio.kernMono", value: AutoKernType.METRICSROMANONLY },
        { id: "optical", labelKey: "radio.kernOptical", value: AutoKernType.OPTICAL }
    ];

    /* 禁則の選択肢（id は paragraphAttributes.kinsoku に渡す値）
       Kinsoku choices (id is the value passed to paragraphAttributes.kinsoku) */
    var KINSOKU_CHOICES = [
        { id: "None", labelKey: "dropdown.kinsokuNone" },
        { id: "Hard", labelKey: "dropdown.kinsokuHard" },
        { id: "Soft", labelKey: "dropdown.kinsokuSoft" },
        { id: "Soft_v2", labelKey: "dropdown.kinsokuSoftV2" }
    ];

    /* 先頭ベースラインの位置の選択肢。FirstBaselineType の名前には BASELINE が付く（7つとも代入・読み戻しを実測済み）。
       素の名前（ASCENT など）は読むだけで例外になるので、念のため名前で引いて無ければ飛ばす
       First-baseline choices. The names carry a BASELINE prefix (all seven measured for set and read-back);
       a bare name such as ASCENT throws on read, so each is looked up by name and skipped if absent */
    var FIRST_BASELINE_CHOICES = buildFirstBaselineChoices([
        { name: "BASELINEASCENT", labelKey: "dropdown.firstBaselineAscent" },
        { name: "BASELINECAPHEIGHT", labelKey: "dropdown.firstBaselineCapHeight" },
        { name: "BASELINELEADING", labelKey: "dropdown.firstBaselineLeading" },
        { name: "BASELINEXHEIGHT", labelKey: "dropdown.firstBaselineXHeight" },
        { name: "BASELINEEMBOXHEIGHT", labelKey: "dropdown.firstBaselineEmBoxHeight" },
        { name: "BASELINEFIXED", labelKey: "dropdown.firstBaselineFixed" },
        { name: "BASELINELEGACY", labelKey: "dropdown.firstBaselineLegacy" }
    ]);

    /**
     * 先頭ベースラインの位置の選択肢を、FirstBaselineType にある名前だけで組み立てる
     * @param {Object[]} candidates - { name, labelKey } の配列
     * @returns {Object[]} { value, labelKey } の配列
     */
    function buildFirstBaselineChoices(candidates) {
        var choices = [];
        for (var i = 0; i < candidates.length; i++) {
            try {
                var enumValue = FirstBaselineType[candidates[i].name];
                if (enumValue !== undefined) { choices.push({ value: enumValue, labelKey: candidates[i].labelKey }); }
            } catch (e) { }
        }
        return choices;
    }

    /* 文字組みアキ量設定の選択肢（index は mojikumiSet の添字。-1 は「なし」）
       Mojikumi choices (index is the mojikumiSet index; -1 means "None") */
    var MOJIKUMI_CHOICES = [
        { index: -1, labelKey: "dropdown.mojikumiNone" },
        { index: 0, labelKey: "dropdown.mojikumiLineEndFullHalf" },
        { index: 1, labelKey: "dropdown.mojikumiPunctHalf" },
        { index: 2, labelKey: "dropdown.mojikumiLineEndHalf" },
        { index: 3, labelKey: "dropdown.mojikumiLineEndFull" },
        { index: 4, labelKey: "dropdown.mojikumiPunctFull" },
        { index: 5, labelKey: "dropdown.mojikumiTight" },
        { index: 6, labelKey: "dropdown.mojikumiSolid" }
    ];

    /* mojikumiSet のうち組み込みの数（これ以降がドキュメントのカスタム設定）
       Number of built-in mojikumi sets (later indexes are the document's custom sets) */
    var MOJIKUMI_BUILTIN_COUNT = 7;
    var customMojikumiAppended = false;

    /**
     * 作業中のドキュメントのカスタム文字組みアキ量設定を選択肢の末尾に足す（1回だけ）
     * mojikumiSet の要素は文字列で、カスタム設定ではそれが表示名になる
     * @returns {void}
     */
    function appendCustomMojikumiChoices() {
        if (customMojikumiAppended) return;
        customMojikumiAppended = true;
        try {
            var mojikumiSets = app.activeDocument.mojikumiSet;
            for (var i = MOJIKUMI_BUILTIN_COUNT; i < mojikumiSets.length; i++) {
                var customName = String(mojikumiSets[i]);
                if (customName !== "") { MOJIKUMI_CHOICES.push({ index: i, label: customName }); }
            }
        } catch (e) { }
    }

    /**
     * 選択肢テーブルからドロップダウン用のラベル配列を作る
     * @param {Object[]} choices - 選択肢テーブル（labelKey、またはそのまま表示する label を持つ）
     * @returns {string[]} 表示言語のラベル
     */
    function buildChoiceLabels(choices) {
        var choiceLabels = [];
        for (var i = 0; i < choices.length; i++) {
            /* カスタム文字組みは設定名をそのまま出す / Custom mojikumi sets show their own name */
            if (choices[i].label !== undefined) {
                choiceLabels.push(choices[i].label);
            } else {
                choiceLabels.push(getLabel(choices[i].labelKey));
            }
        }
        return choiceLabels;
    }

    /**
     * 選択肢テーブルの値に一致する項目をドロップダウンで選ぶ（無ければ未選択のままにする）
     * @param {DropDownList} targetDropdown - 対象のドロップダウン
     * @param {Object[]} choices - 選択肢テーブル
     * @param {string} keyName - 比べるプロパティ名（"id" / "index"）
     * @param {*} matchValue - 選びたい値
     * @returns {void}
     */
    function selectChoiceByValue(targetDropdown, choices, keyName, matchValue) {
        for (var i = 0; i < choices.length; i++) {
            if (choices[i][keyName] === matchValue) { targetDropdown.selection = i; return; }
        }
        targetDropdown.selection = null;
    }

    /* 「なし」を表す文字組み設定名の候補（UI言語で変わるため）/ Names that mean "none" for mojikumi (they vary by UI language) */
    var MOJIKUMI_NONE_NAMES = ["なし", "None"];

    /**
     * 文字組み設定名が「なし」を指すか
     * @param {string} mojikumiName - 文字組み設定名
     * @returns {boolean} 「なし」なら true
     */
    function isMojikumiNoneName(mojikumiName) {
        for (var i = 0; i < MOJIKUMI_NONE_NAMES.length; i++) {
            if (mojikumiName === MOJIKUMI_NONE_NAMES[i]) return true;
        }
        return false;
    }

    /**
     * 段落の文字組みを「なし」にする（設定名の候補を順に試す）
     * @param {TextRange} paragraph - 対象の段落
     * @returns {void}
     */
    function clearParagraphMojikumi(paragraph) {
        for (var i = 0; i < MOJIKUMI_NONE_NAMES.length; i++) {
            /* UI 言語に合わない名前は例外になるので次の候補へ / A name that does not match the UI language throws, so try the next */
            try {
                paragraph.paragraphAttributes.mojikumi = MOJIKUMI_NONE_NAMES[i];
                return;
            } catch (e) { }
        }
    }

    /**
     * 文字組み設定名から mojikumiSet の添字を引く
     * 要素は文字列（組み込みは内部 ID、カスタムは表示名）で .name は無い。
     * 「行末約物半角」(2) は「約物半角」(1) と同じ ID で読み戻るため、先に一致する 1 になる
     * @param {string} mojikumiName - 文字組み設定名（内部 ID またはカスタム設定名）
     * @returns {number} mojikumiSet の添字（見つからなければ -2）
     */
    function findMojikumiIndexByName(mojikumiName) {
        try {
            var mojikumiSets = app.activeDocument.mojikumiSet;
            for (var i = 0; i < mojikumiSets.length; i++) {
                if (String(mojikumiSets[i]) === mojikumiName) return i;
            }
        } catch (e) { }
        return -2;
    }

    /**
     * 先頭段落の文字組み設定を添字で返す
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {number} mojikumiSet の添字（-1＝なし、-2＝不明・混在）
     */
    function getMojikumiIndex(textFrame) {
        var mojikumiAttr;
        try {
            if (textFrame.paragraphs.length === 0) return -2;
            mojikumiAttr = textFrame.paragraphs[0].paragraphAttributes.mojikumi;
        } catch (e) { return -2; }
        if (mojikumiAttr === undefined || mojikumiAttr === null) return -1;
        if (typeof mojikumiAttr === "string") {
            return (mojikumiAttr === "" || isMojikumiNoneName(mojikumiAttr)) ? -1 : findMojikumiIndexByName(mojikumiAttr);
        }
        var mojikumiName;
        /* 文字列以外で返ったときも文字列にして名前として扱う / A non-string value is converted to a string and treated as the name */
        try { mojikumiName = String(mojikumiAttr); } catch (e0) { return -2; }
        if (mojikumiName === "") return -2;
        if (isMojikumiNoneName(mojikumiName)) return -1;
        return findMojikumiIndexByName(mojikumiName);
    }

    /**
     * 先頭段落の禁則処理を id で返す
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {string} 禁則の id（未設定・読めないときは "None"）
     */
    function getKinsokuId(textFrame) {
        try {
            if (textFrame.paragraphs.length === 0) return "None";
            var kinsokuValue = textFrame.paragraphs[0].paragraphAttributes.kinsoku;
            if (kinsokuValue === undefined || kinsokuValue === null || kinsokuValue === "") return "None";
            return String(kinsokuValue);
        } catch (e) {
            return "None";
        }
    }

    /**
     * 全段落に文字組みアキ量設定を適用する（-2＝不明のときは触らない）
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @param {number} mojikumiIndex - mojikumiSet の添字（-1＝なし）
     * @returns {void}
     */
    function applyMojikumiToTextFrame(textFrame, mojikumiIndex) {
        if (mojikumiIndex === undefined || mojikumiIndex === null || mojikumiIndex === -2) return;
        if (mojikumiIndex === -1) {
            for (var i = 0; i < textFrame.paragraphs.length; i++) { clearParagraphMojikumi(textFrame.paragraphs[i]); }
            return;
        }
        var mojikumiValue;
        try { mojikumiValue = app.activeDocument.mojikumiSet[mojikumiIndex]; } catch (e) { return; }
        for (var j = 0; j < textFrame.paragraphs.length; j++) {
            try { textFrame.paragraphs[j].paragraphAttributes.mojikumi = mojikumiValue; } catch (e0) { }
        }
    }

    /**
     * 自動カーニングの現在値を選択肢の id で返す
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {string|null} 選択肢の id（混在・「0」など選択肢に無いときは null）
     */
    function getKerningId(textFrame) {
        var kerningValue;
        /* textRange で読むと混在でも先頭の文字の値が返るため、1文字ずつ比べる
           Reading the whole range returns the first character's value even when mixed, so compare each character */
        try {
            var frameCharacters = textFrame.characters;
            if (!frameCharacters.length) return null;
            kerningValue = String(frameCharacters[0].characterAttributes.kerningMethod);
            for (var j = 1; j < frameCharacters.length; j++) {
                if (String(frameCharacters[j].characterAttributes.kerningMethod) !== kerningValue) return null;
            }
        } catch (e) { return null; }
        for (var i = 0; i < KERNING_CHOICES.length; i++) {
            if (String(KERNING_CHOICES[i].value) === kerningValue) return KERNING_CHOICES[i].id;
        }
        return null;
    }

    /**
     * 自動カーニングを適用する。メトリクスのときだけプロポーショナルメトリクスをON、それ以外はOFF
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @param {string|null} kerningId - 選択肢の id（null なら触らない）
     * @returns {void}
     */
    function applyKerningToTextFrame(textFrame, kerningId) {
        if (!kerningId) return;
        for (var i = 0; i < KERNING_CHOICES.length; i++) {
            if (KERNING_CHOICES[i].id !== kerningId) continue;
            try {
                var charAttrs = textFrame.textRange.characterAttributes;
                charAttrs.kerningMethod = KERNING_CHOICES[i].value;
                charAttrs.proportionalMetrics = (kerningId === "metrics");
            } catch (e) { }
            return;
        }
    }

    /**
     * 禁則処理を適用する（「なし」も含めて設定できる）
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @param {string|null} kinsokuId - 禁則の id（null なら触らない）
     * @returns {void}
     */
    function applyKinsokuToTextFrame(textFrame, kinsokuId) {
        if (!kinsokuId) return;
        try { textFrame.textRange.paragraphAttributes.kinsoku = kinsokuId; } catch (e) { }
    }

    // =========================================
    // パス上文字の前処理 / Path text preprocessing
    // =========================================

    /**
     * パス上文字をポイント文字に置き換える（変換ダイアログの前処理）
     * @param {Document} doc - 対象ドキュメント
     * @param {TextFrame[]} pathTextFrames - パス上文字
     * @returns {TextFrame[]} 作成したポイント文字
     */
    function detachPathTextToPointText(doc, pathTextFrames) {
        var createdPointTexts = [];
        if (!doc || !pathTextFrames || !pathTextFrames.length) return createdPointTexts;

        /* 新しく作ったテキストだけを選べるように、いったん選択を解除する / Deselect so that only the new text ends up selected */
        doc.selection = null;

        for (var i = pathTextFrames.length - 1; i >= 0; i--) {
            var pathText = pathTextFrames[i];
            if (!pathText || pathText.typename !== "TextFrame" || pathText.kind !== TextType.PATHTEXT) continue;
            /* 1件で失敗しても残りを処理する / One failure must not stop the rest */
            try {
                var pointText = replacePathTextWithPointText(doc, pathText);
                if (pointText) { createdPointTexts.push(pointText); }
            } catch (e) { }
        }

        return createdPointTexts;
    }

    /**
     * パス上文字1件をポイント文字に置き換える
     * @param {Document} doc - 対象ドキュメント
     * @param {TextFrame} pathText - パス上文字
     * @returns {TextFrame|null} 作成したポイント文字（パスが無ければ null）
     */
    function replacePathTextWithPointText(doc, pathText) {
        var originalPath = pathText.textPath;
        if (!originalPath) return null;

        var charAttrSnapshots = snapshotCharacterAttributes(pathText);
        var textContents = pathText.contents;
        var justification = pathText.paragraphs.length > 0
            ? pathText.paragraphs[0].paragraphAttributes.justification
            : null;

        var pointText = doc.textFrames.add();

        /* パスの始点にそろえる / Align with the start point of the path */
        if (originalPath.pathPoints.length > 0) {
            var anchorPoint = originalPath.pathPoints[0].anchor;
            pointText.position = [anchorPoint[0], anchorPoint[1]];
        }

        pointText.contents = textContents;
        if (justification !== null && pointText.paragraphs.length > 0) {
            pointText.paragraphs[0].paragraphAttributes.justification = justification;
        }

        /* 既定の線をいったん外し、このあと文字単位で復元する / Clear the default stroke, then restore per character */
        pointText.textRange.characterAttributes.strokeColor = new NoColor();
        pointText.textRange.characterAttributes.strokeWeight = 0;
        restoreCharacterAttributes(pointText, charAttrSnapshots, true);

        pathText.remove(); /* パスも一緒に削除される / the path is removed along with it */
        pointText.selected = true;
        return pointText;
    }

    /**
     * 文字単位の属性を控える
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {Object[]} 1文字ごとの属性
     */
    function snapshotCharacterAttributes(textFrame) {
        var snapshots = [];
        for (var i = 0; i < textFrame.characters.length; i++) {
            var charAttr = textFrame.characters[i].characterAttributes;
            snapshots.push({
                font: charAttr.textFont,
                size: charAttr.size,
                fillColor: charAttr.fillColor,
                strokeColor: charAttr.strokeColor,
                strokeWeight: charAttr.strokeWeight,
                autoLeading: charAttr.autoLeading,
                leading: charAttr.leading,
                baselineShift: charAttr.baselineShift,
                horizontalScale: charAttr.horizontalScale,
                verticalScale: charAttr.verticalScale,
                kerningMethod: charAttr.kerningMethod,
                proportionalMetrics: charAttr.proportionalMetrics
            });
        }
        return snapshots;
    }

    /**
     * 控えた文字属性を書き戻す
     * dropTransforms が true のときは、パス上文字で付いたベースライン移動・拡大縮小を捨てる
     * When dropTransforms is true, the baseline shift and scaling baked in by path text are dropped
     * @param {TextFrame} textFrame - 書き戻す先
     * @param {Object[]} snapshots - snapshotCharacterAttributes() の戻り値
     * @param {boolean} dropTransforms - ベースライン移動・拡大縮小を捨てるか
     * @returns {void}
     */
    function restoreCharacterAttributes(textFrame, snapshots, dropTransforms) {
        var copyCount = Math.min(textFrame.characters.length, snapshots.length);
        for (var i = 0; i < copyCount; i++) {
            var destAttrs = textFrame.characters[i].characterAttributes;
            var srcAttrs = snapshots[i];

            /* 未インストールのフォントは失敗しうるので、他の属性と分けて適用する / An uninstalled font can fail, so it is applied apart from the rest */
            try { destAttrs.textFont = srcAttrs.font; } catch (e0) { }
            try {
                destAttrs.size = srcAttrs.size;
                destAttrs.fillColor = srcAttrs.fillColor;
                destAttrs.strokeColor = srcAttrs.strokeColor;
                destAttrs.strokeWeight = (srcAttrs.strokeColor && srcAttrs.strokeColor.typename === "NoColor") ? 0 : srcAttrs.strokeWeight;
                destAttrs.baselineShift = dropTransforms ? 0 : srcAttrs.baselineShift;
                destAttrs.horizontalScale = dropTransforms ? 100 : srcAttrs.horizontalScale;
                destAttrs.verticalScale = dropTransforms ? 100 : srcAttrs.verticalScale;
                destAttrs.autoLeading = srcAttrs.autoLeading;
                if (!srcAttrs.autoLeading) { destAttrs.leading = srcAttrs.leading; }
            } catch (e1) { }
            /* 自動カーニングとプロポーショナルメトリクス（ほかの属性と分けて、失敗しても続ける）
               Auto kerning and proportional metrics, kept apart so a failure does not stop the rest */
            try {
                destAttrs.kerningMethod = srcAttrs.kerningMethod;
                destAttrs.proportionalMetrics = srcAttrs.proportionalMetrics;
            } catch (e2) { }
        }
    }

    /**
     * 選択中のパス上文字をポイント文字に置き換え、新しい選択を返す
     * @param {Document} doc - 対象ドキュメント
     * @param {PageItem[]} selectedItems - 現在の選択
     * @returns {PageItem[]} 置き換え後の選択（パス上文字が無ければ元の選択）
     */
    function preprocessSelectionForConvertDialog(doc, selectedItems) {
        if (!doc || !selectedItems || !selectedItems.length) return selectedItems;

        /* 削除で参照が無効になる前に振り分ける / Sort before any removal invalidates references */
        var pathTextItems = [], otherItems = [];
        for (var i = 0; i < selectedItems.length; i++) {
            var selectedItem = selectedItems[i];
            if (!selectedItem) continue;
            if (selectedItem.typename === "TextFrame" && selectedItem.kind === TextType.PATHTEXT) { pathTextItems.push(selectedItem); }
            else { otherItems.push(selectedItem); }
        }
        if (!pathTextItems.length) return selectedItems;

        var pointTextItems = detachPathTextToPointText(doc, pathTextItems);
        if (!pointTextItems.length) return selectedItems;

        var nextSelection = otherItems.concat(pointTextItems);
        doc.selection = nextSelection;
        app.redraw();
        return nextSelection;
    }

    // =========================================
    // 文字あふれとフォントサイズ / Overset and font size
    //   AutoFitTextFrame.jsx 参考 / Based on AutoFitTextFrame.jsx
    // =========================================

    /**
     * overflows プロパティを安全に読む
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {boolean|null} あふれていれば true（読めなければ null）
     */
    function getOverflowState(textFrame) {
        try {
            if (textFrame && typeof textFrame.overflows !== "undefined") return !!textFrame.overflows;
        } catch (e) { }
        return null;
    }

    /**
     * 指定行数までに全文字が収まっているかで文字あふれを判定する
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @param {number} [lineLimit] - 見る行数（省略時は1）
     * @returns {boolean} あふれていれば true
     */
    function isTextOverset(textFrame, lineLimit) {
        if (textFrame.lines.length > 0) {
            var charCount = 0;
            lineLimit = (typeof lineLimit === "undefined" || lineLimit === null) ? 1 : Math.floor(lineLimit);
            if (lineLimit < 1) lineLimit = 1;
            if (lineLimit > textFrame.lines.length) lineLimit = textFrame.lines.length;
            for (var i = 0; i < lineLimit; i++) { charCount += textFrame.lines[i].characters.length; }
            return charCount < textFrame.characters.length;
        }
        return textFrame.characters.length > 0;
    }

    /**
     * テキストフレームが文字あふれしているか（エリア内文字は overflows を優先）
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {boolean} あふれていれば true
     */
    function isFrameOverset(textFrame) {
        if (textFrame && textFrame.kind === TextType.AREATEXT) {
            var overflowState = getOverflowState(textFrame);
            if (overflowState !== null) return overflowState;
        }
        /* 行・文字を数えられないときはあふれていないものとして扱う / Treat it as not overset when lines and characters cannot be counted */
        try { return isTextOverset(textFrame, textFrame.lines.length || 1); } catch (e) { return false; }
    }

    /**
     * エリア内文字の枠の高さを返す
     * @param {TextFrame} textFrame - 対象のエリア内文字
     * @returns {number} 高さ（pt。取れなければ 0）
     */
    function getFramePathHeight(textFrame) {
        try { return textFrame.textPath.height || 0; } catch (e) { return 0; }
    }

    /**
     * 改行を含むか
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {boolean} 改行を含めば true
     */
    function hasLineBreak(textFrame) {
        return /[\r\n\u0003\u2028\u2029]/.test(textFrame.contents);
    }

    /**
     * 代表となるフォントサイズを返す（混在しているときは先頭文字の値）
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {number} フォントサイズ（pt。取れなければ 0）
     */
    function getRepresentativeFontSize(textFrame) {
        /* サイズが混在していると textRange のサイズは読めない / A mixed size cannot be read from the whole range */
        try {
            var rangeFontSize = textFrame.textRange.characterAttributes.size;
            if (rangeFontSize > 0) return rangeFontSize;
        } catch (e) { }
        try { return textFrame.characters[0].characterAttributes.size || 0; } catch (e0) { }
        return 0;
    }

    /**
     * 固定行送りのとき、行送り÷フォントサイズの比率を返す
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {{ratio: number}|null} 比率（自動行送り・読めないときは null）
     */
    function getLeadingRatioInfo(textFrame) {
        try {
            var charAttrs = textFrame.textRange.characterAttributes;
            if (charAttrs.autoLeading) return null;
            var fontSize = charAttrs.size, leadingPt = charAttrs.leading;
            if (fontSize > 0 && leadingPt > 0) return { ratio: leadingPt / fontSize };
        } catch (e) { }
        return null;
    }

    /**
     * 比率を保ったまま、新しいフォントサイズに行送りを合わせる
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @param {number} newSize - 新しいフォントサイズ（pt）
     * @param {{ratio: number}|null} leadingRatioInfo - getLeadingRatioInfo() の戻り値
     * @returns {void}
     */
    function applyProportionalLeading(textFrame, newSize, leadingRatioInfo) {
        if (!leadingRatioInfo) return;
        try { textFrame.textRange.characterAttributes.leading = newSize * leadingRatioInfo.ratio; } catch (e) { }
    }

    // 一時アクション（再利用パーツ） / Temporary action (reusable)

    /**
     * 文字列を UTF-8 のバイト列の16進にする（アクション定義の /name・/localizedName 用）
     * @param {string} sourceText - 変換する文字列
     * @returns {string} 16進の文字列（2文字で1バイト）
     */
    function toActionHex(sourceText) {
        var utf8Text = unescape(encodeURIComponent(String(sourceText)));
        var hexText = "";
        for (var i = 0; i < utf8Text.length; i++) {
            var hexByte = utf8Text.charCodeAt(i).toString(16);
            hexText += (hexByte.length < 2 ? "0" : "") + hexByte;
        }
        return hexText;
    }

    /**
     * アクション定義の「/name [ バイト数 16進 ]」の3行を返す
     * @param {string} indent - 行頭の字下げ（"\t" など）
     * @param {string} nameText - 名前
     * @param {string} [fieldName] - 項目名（既定は "name"。"localizedName" など）
     * @returns {string[]} 3行ぶんの配列
     */
    function buildActionNameLines(indent, nameText, fieldName) {
        var nameHex = toActionHex(nameText);
        return [
            indent + "/" + (fieldName || "name") + " [ " + (nameHex.length / 2),
            indent + "\t" + nameHex,
            indent + "]"
        ];
    }

    /**
     * アクション定義を一時ファイルに書き出してセットを読み込む。読み込んだら一時ファイルは消す
     * （読み込んだ時点で解釈済みなので、以降の失敗でファイルが残らない）
     * @param {string} actionSource - アクション定義のテキスト
     * @param {string} setName - アクションセット名
     * @returns {boolean} 読み込めたら true
     */
    function loadTemporaryActionSet(actionSource, setName) {
        var actionFile = new File(Folder.temp + "/" + setName + "_" + new Date().getTime() + ".aia");
        try {
            actionFile.encoding = "UTF-8";
            if (!actionFile.open("w")) throw new Error("cannot open " + actionFile.fsName);
            actionFile.write(actionSource);
            actionFile.close();
            /* 前回の失敗で同じ名前のセットが残っていれば外す / Remove a same-name set left by an earlier failure */
            unloadTemporaryActionSet(setName);
            app.loadAction(actionFile);
            return true;
        } catch (e) {
            $.writeln("loadTemporaryActionSet: " + e);
            return false;
        } finally {
            try { actionFile.close(); } catch (closeError) { /* 閉じ済み / already closed */ }
            try { actionFile.remove(); } catch (removeError) { /* 消せなくても続ける / keep going */ }
        }
    }

    /**
     * 一時アクションのセットを解除する（読み込まれていなくてもエラーにしない）
     * @param {string} setName - アクションセット名
     * @returns {void}
     */
    function unloadTemporaryActionSet(setName) {
        try {
            app.unloadAction(setName, "");
        } catch (e) {
            /* 読み込まれていない / not loaded */
        }
    }

    /**
     * アクション定義を読み込んで1回実行し、解除する。途中で失敗しても解除は必ず試みる
     * @param {string} actionSource - アクション定義のテキスト
     * @param {string} setName - アクションセット名
     * @param {string} actionName - 実行するアクション名
     * @returns {boolean} 実行できたら true
     */
    function runTemporaryAction(actionSource, setName, actionName) {
        if (!loadTemporaryActionSet(actionSource, setName)) return false;
        try {
            app.doScript(actionName, setName);
            return true;
        } catch (e) {
            $.writeln("runTemporaryAction: " + e);
            return false;
        } finally {
            unloadTemporaryActionSet(setName);
        }
    }

    // 一時アクション（再利用パーツ）ここまで / End of the reusable temporary action

    // =========================================
    // ダイナミックアクション / Dynamic actions
    //   スクリプト実行時に読み込み、終了時にアンロードする
    //   Loaded at startup, unloaded on exit
    // =========================================

    var ACTION_SET_AUTO_SIZE = "AreaTypeToolkit_AutoSize";
    var ACTION_SET_ALIGNMENT = "AreaTypeToolkit_Alignment";

    /* 自動サイズ調整のアクション名（1=ON, 2=OFF）/ Auto-size action names (1=ON, 2=OFF) */
    var AUTO_SIZE_ACTIONS = [
        { name: "AutoSizeOn", value: 1 },
        { name: "AutoSizeOff", value: 2 }
    ];

    /* テキストの配置のアクション名（添字＝アクションの値：0=上, 1=中央, 2=下, 3=均等）
       Frame-alignment action names (the index is the action value: 0=top, 1=center, 2=bottom, 3=justify) */
    var ALIGNMENT_ACTIONS = [
        { name: "AlignTop", value: 0 },
        { name: "AlignCenter", value: 1 },
        { name: "AlignBottom", value: 2 },
        { name: "AlignJustify", value: 3 }
    ];

    /**
     * アクション名ブロック /name [ <len> <hex> ] を生成する
     * @param {string} actionName - アクション名またはセット名
     * @returns {string} 名前ブロックの文字列
     */
    function buildActionNameBlock(actionName) {
        var nameHex = toActionHex(actionName);
        return "/name [ " + (nameHex.length / 2) + " " + nameHex.toUpperCase() + " ]";
    }

    /**
     * アクションセット定義（.aia 文字列）を組み立てる
     * @param {string} setName - アクションセット名
     * @param {string} internalName - イベントの内部名
     * @param {string} localizedNameHex - イベントの表示名（"<長さ> <16進>"。空なら省く）
     * @param {number} parameterKey - パラメーターのキー
     * @param {Object[]} actionDefinitions - { name, value } の配列（1件が1アクション）
     * @returns {string} .aia 形式のアクションセット定義
     */
    function buildActionSetAia(setName, internalName, localizedNameHex, parameterKey, actionDefinitions) {
        var aiaText = "/version 3" +
            buildActionNameBlock(setName) +
            "/isOpen 1" +
            "/actionCount " + actionDefinitions.length;

        for (var i = 0; i < actionDefinitions.length; i++) {
            var actionDef = actionDefinitions[i];
            aiaText += "/action-" + (i + 1) + " {" +
                " " + buildActionNameBlock(actionDef.name) +
                " /keyIndex 0" +
                " /colorIndex 0" +
                " /isOpen 1" +
                " /eventCount 1" +
                " /event-1 {" +
                " /useRulersIn1stQuadrant 0" +
                " /internalName (" + internalName + ")" +
                (localizedNameHex ? (" /localizedName [ " + localizedNameHex + " ]") : "") +
                " /isOpen 0" +
                " /isOn 1" +
                " /hasDialog 0" +
                " /parameterCount 1" +
                " /parameter-1 {" +
                " /key " + parameterKey +
                " /showInPalette 4294967295" +
                " /type (integer)" +
                " /value " + actionDef.value +
                " }" +
                " }" +
                "}";
        }
        return aiaText;
    }

    /**
     * 使用するアクションセットを読み込む（スクリプト開始時に1回）。片方でも失敗したら両方外す
     * @returns {boolean} 両方読み込めたら true
     */
    function loadDynamicActions() {
        var isLoaded = loadTemporaryActionSet(buildActionSetAia(
            ACTION_SET_AUTO_SIZE,
            "adobe_SLOAreaTextDialog",
            "33 e382a8e383aae382a2e58685e69687e5ad97e382aae38397e382b7e383a7e383b3",
            1952539754,
            AUTO_SIZE_ACTIONS
        ), ACTION_SET_AUTO_SIZE) && loadTemporaryActionSet(buildActionSetAia(
            ACTION_SET_ALIGNMENT,
            "adobe_frameAlignment",
            "39 e382a8e383aae382a2e58685e69687e5ad97e381aee38395e383ace383bce383a0e695b4e58897",
            1717660782,
            ALIGNMENT_ACTIONS
        ), ACTION_SET_ALIGNMENT);
        if (!isLoaded) unloadDynamicActions();
        return isLoaded;
    }

    /**
     * 読み込んだアクションセットを破棄する（スクリプト終了時）
     * @returns {void}
     */
    function unloadDynamicActions() {
        unloadTemporaryActionSet(ACTION_SET_AUTO_SIZE);
        unloadTemporaryActionSet(ACTION_SET_ALIGNMENT);
    }

    /**
     * フレームサイズ：自動サイズ調整を ON にして文字に合わせて広げる
     * @param {TextFrame} textFrame - 対象のエリア内文字
     * @returns {void}
     */
    function enableFrameAutoSize(textFrame) {
        app.activeDocument.selection = [textFrame];
        runAutoSizeAction(1);
    }

    /**
     * フレームサイズ：自動サイズ調整を OFF にする
     * @param {TextFrame} textFrame - 対象のエリア内文字
     * @returns {void}
     */
    function disableFrameAutoSize(textFrame) {
        app.activeDocument.selection = [textFrame];
        runAutoSizeAction(2);
    }

    /**
     * アクションの値に対応するアクション名を返す
     * @param {Object[]} actionDefinitions - { name, value } の配列
     * @param {number} actionValue - アクションの値
     * @returns {string|null} アクション名（無ければ null）
     */
    function findActionName(actionDefinitions, actionValue) {
        for (var i = 0; i < actionDefinitions.length; i++) {
            if (actionDefinitions[i].value === actionValue) return actionDefinitions[i].name;
        }
        return null;
    }

    /**
     * 自動サイズ調整アクションを実行する（1=ON, 2=OFF）
     * @param {number} autoSizeValue - アクションの値
     * @returns {void}
     */
    function runAutoSizeAction(autoSizeValue) {
        var actionName = findActionName(AUTO_SIZE_ACTIONS, autoSizeValue);
        if (!actionName) return;
        try { app.doScript(actionName, ACTION_SET_AUTO_SIZE, false); } catch (e) { }
    }

    /**
     * テキストの配置アクションを実行する（0=上, 1=中央, 2=下, 3=均等）
     * @param {number} alignmentValue - アクションの値
     * @returns {void}
     */
    function runFrameAlignmentAction(alignmentValue) {
        var actionName = findActionName(ALIGNMENT_ACTIONS, alignmentValue);
        if (!actionName) return;
        try { app.doScript(actionName, ACTION_SET_ALIGNMENT, false); } catch (e) { }
    }

    /**
     * 対象を選択してテキストの配置アクションを実行する（プレビュー中は実行しない）
     * @param {TextFrame} textFrame - 対象のエリア内文字
     * @param {number|null} alignmentValue - アクションの値（null なら触らない）
     * @param {boolean} forPreview - プレビュー中か
     * @returns {void}
     */
    function applyAreaTextFrameAlignment(textFrame, alignmentValue, forPreview) {
        /* app.doScript はプレビュー中にダイアログから呼ぶと不安定なためスキップ / app.doScript is unstable from a dialog during preview */
        if (forPreview) return;
        /* 配置未指定（ユーザーが触っていない）なら、いまの配置をそのままにする
           No alignment requested (the user never touched it), so the current placement is left as is */
        if (alignmentValue === null || alignmentValue === undefined) return;
        /* 選択を付け替えられないときは何もしない / Do nothing when the selection cannot be switched */
        try {
            var doc = app.activeDocument;
            doc.selection = null;
            doc.selection = [textFrame];
            app.redraw(); /* Illustrator に選択状態を確定させる / Let Illustrator commit the selection */
            runFrameAlignmentAction(alignmentValue);
        } catch (e) { }
    }

    // =========================================
    // フォントサイズの自動調整 / Font-size fitting
    // =========================================

    /**
     * フォントサイズとそれに比例した行送りを設定する
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @param {number} fontSize - フォントサイズ（pt）
     * @param {{ratio: number}|null} leadingRatioInfo - getLeadingRatioInfo() の戻り値
     * @returns {void}
     */
    function setFontSizeWithLeading(textFrame, fontSize, leadingRatioInfo) {
        textFrame.textRange.characterAttributes.size = fontSize;
        applyProportionalLeading(textFrame, fontSize, leadingRatioInfo);
    }

    /**
     * あふれが消えるまで縮小する（二分探索：最大 40 回で、あふれない最大のサイズを探す）
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {void}
     */
    function shrinkFontToFit(textFrame) {
        if (textFrame.characters.length <= 0 || !isFrameOverset(textFrame)) return;
        var upperSize = getRepresentativeFontSize(textFrame);
        if (upperSize <= 0) return;
        var leadingRatioInfo = getLeadingRatioInfo(textFrame);
        var lowerSize = 0.1;

        /* 最小サイズでも収まらないなら、極小のまま残さず元のサイズに戻す / If even the minimum oversets, put the original size back */
        setFontSizeWithLeading(textFrame, lowerSize, leadingRatioInfo);
        if (isFrameOverset(textFrame)) {
            setFontSizeWithLeading(textFrame, upperSize, leadingRatioInfo);
            return;
        }

        for (var attempt = 0; attempt < 40; attempt++) {
            var midSize = (lowerSize + upperSize) / 2;
            setFontSizeWithLeading(textFrame, midSize, leadingRatioInfo);
            if (isFrameOverset(textFrame)) {
                upperSize = midSize;
            } else {
                lowerSize = midSize;
            }
            if (upperSize - lowerSize < 0.1) break;
        }

        /* あふれない側（lowerSize）に確定 / Settle on the side that does not overset */
        setFontSizeWithLeading(textFrame, lowerSize, leadingRatioInfo);
    }

    /**
     * 枠にフィットさせる：あふれるまで拡大してから縮小する
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {void}
     */
    function fitFontSizeToFrame(textFrame) {
        if (textFrame.characters.length <= 0) return;
        var originalSize = getRepresentativeFontSize(textFrame);
        if (originalSize <= 0) return;
        var leadingRatioInfo = getLeadingRatioInfo(textFrame);

        /**
         * 元のフォントサイズに戻す
         * @returns {void}
         */
        function restoreOriginalSize() {
            try { setFontSizeWithLeading(textFrame, originalSize, leadingRatioInfo); } catch (e) { }
        }

        /* 自動サイズ調整がONだと枠が文字に追従してあふれないため、拡大が止まらない。
           枠の高さが変わったらそれと判断して中止する。
           With auto-size on the frame follows the text and never oversets, so the growth never stops.
           A change in the frame height means that is happening, so bail out. */
        var initialFrameHeight = getFramePathHeight(textFrame);

        /* あふれが出るまで 2 倍ずつ拡大 / Double the size until it oversets */
        if (!isFrameOverset(textFrame)) {
            var trialSize = originalSize, guardCount = 0;
            while (!isFrameOverset(textFrame) && guardCount < 25) {
                guardCount++;
                trialSize = trialSize * 2;
                if (trialSize > 100000) break;
                try { setFontSizeWithLeading(textFrame, trialSize, leadingRatioInfo); } catch (e) { break; }
                if (Math.abs(getFramePathHeight(textFrame) - initialFrameHeight) > 0.01) {
                    restoreOriginalSize();
                    return;
                }
            }
        }

        /* あふれが出なければ元に戻して終了 / Put it back and stop when it never oversets */
        if (!isFrameOverset(textFrame)) {
            restoreOriginalSize();
            return;
        }

        shrinkFontToFit(textFrame);
    }

    // =========================================
    // タブ設定 / Tab stops
    // =========================================

    /**
     * メニュー用のリーダー罫：各段落に右揃えタブ（リーダー「…」400pt）を設定し、右揃えにする
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {void}
     */
    function applyLeaderTabStops(textFrame) {
        try {
            var tabStop = new TabStopInfo();
            tabStop.position = 400;
            tabStop.alignment = TabStopAlignment.Right;
            tabStop.leader = "…";
            for (var i = 0; i < textFrame.paragraphs.length; i++) {
                var paraAttrs = textFrame.paragraphs[i].paragraphAttributes;
                paraAttrs.tabStops = [tabStop];
                paraAttrs.justification = Justification.RIGHT;
            }
        } catch (e) { }
    }

    /**
     * 段落のタブ設定を削除する
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {void}
     */
    function clearTabStops(textFrame) {
        try {
            for (var i = 0; i < textFrame.paragraphs.length; i++) {
                textFrame.paragraphs[i].paragraphAttributes.tabStops = [];
            }
        } catch (e) { }
    }

    // ============================================================
    // 変換ダイアログ：ポイント文字 → エリア内文字
    // Convert dialog: point text → Area Type
    // ============================================================

    /**
     * 選択にどの種類のオブジェクトが含まれるかを調べる
     * @param {PageItem[]} selectedItems - 選択オブジェクト
     * @returns {{hasPointText: boolean, hasAreaText: boolean, hasPath: boolean}} ポイント文字（パス上文字を含む）・エリア内文字・パスの有無
     */
    function detectSelectionKinds(selectedItems) {
        var selectionKinds = { hasPointText: false, hasAreaText: false, hasPath: false };
        for (var i = 0; i < selectedItems.length; i++) {
            var selectedItem = selectedItems[i];
            if (selectedItem.typename === "TextFrame") {
                if (selectedItem.kind === TextType.POINTTEXT || selectedItem.kind === TextType.PATHTEXT) selectionKinds.hasPointText = true;
                if (selectedItem.kind === TextType.AREATEXT) selectionKinds.hasAreaText = true;
            }
            if (selectedItem.typename === "PathItem" || selectedItem.typename === "CompoundPathItem") {
                selectionKinds.hasPath = true;
            }
        }
        return selectionKinds;
    }

    /**
     * 選択内容に応じて作成方法のラジオを誘導する（使えない方法をディムし、既定を選ぶ）
     * @param {Object} methodRadios - simple / button / useShape / useShapeDummy のラジオボタン
     * @param {Object} selectionKinds - detectSelectionKinds() の戻り値
     * @returns {void}
     */
    function applyConvertMethodGuidance(methodRadios, selectionKinds) {
        var hasPointText = selectionKinds.hasPointText, hasPath = selectionKinds.hasPath;
        if (hasPointText && hasPath) {
            /* テキスト＋図形 → シンプル・ボタン風をディムし、「選択した図形に流し込む」を選ぶ（ダミーテキストも選べる）
               Text plus shape: dim Simple and Button style and pick "Pour into selected shape" (dummy text stays available) */
            methodRadios.simple.enabled = false;
            methodRadios.button.enabled = false;
            methodRadios.useShape.value = true;
        } else if (hasPointText && !hasPath) {
            /* ポイント文字のみ → 図形を使う方法をディム / Point text only: dim the shape-based methods */
            methodRadios.useShape.enabled = false;
            methodRadios.useShapeDummy.enabled = false;
        } else if (!hasPointText && hasPath) {
            /* 図形のみ → 「選択した図形にダミーテキスト」を選び、残りをディム / Shapes only: pick the dummy-text method and dim the rest */
            methodRadios.simple.enabled = false;
            methodRadios.button.enabled = false;
            methodRadios.useShape.enabled = false;
            methodRadios.useShapeDummy.enabled = true;
            methodRadios.useShapeDummy.value = true;
        }
    }

    /**
     * 変換ダイアログを表示し、変換できたら続けて調整ダイアログを開く
     * @param {Document} doc - 対象ドキュメント
     * @param {PageItem[]} selectedItems - 起動時の選択
     * @returns {void}
     */
    function showConvertDialog(doc, selectedItems) {
        var convertDialog = new Window("dialog", getLabel("dialog.convertTitle"));
        setupWindow(convertDialog);

        /* 作成方法のラジオボタン / Creation-method radios */
        var createMethodPanel = convertDialog.add("panel", undefined, getLabel("panel.createMethod"));
        setupPanel(createMethodPanel, 6);

        var radStyleSimple = createMethodPanel.add("radiobutton", undefined, getLabel("radio.styleSimple"));
        var radStyleButton = createMethodPanel.add("radiobutton", undefined, getLabel("radio.styleButton"));
        var radUseShape = createMethodPanel.add("radiobutton", undefined, getLabel("radio.useShape"));
        var radUseShapeDummy = createMethodPanel.add("radiobutton", undefined, getLabel("radio.useShapeDummy"));
        radStyleSimple.value = true;
        radStyleSimple.helpTip = getLabel("tooltip.styleSimple");
        radStyleButton.helpTip = getLabel("tooltip.styleButton");
        radUseShape.helpTip = getLabel("tooltip.useShape");
        radUseShapeDummy.helpTip = getLabel("tooltip.useShapeDummy");

        /* ボタンエリア：中央に［キャンセル］［変換］/ Button area: Cancel and Convert, centered */
        var buttonRow = addButtonRow(convertDialog);
        var btnCancelConvert = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnConvert = buttonRow.rightGroup.add("button", undefined, getLabel("button.convert"), { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);

        applyConvertMethodGuidance({
            simple: radStyleSimple,
            button: radStyleButton,
            useShape: radUseShape,
            useShapeDummy: radUseShapeDummy
        }, detectSelectionKinds(selectedItems));

        bindExclusiveRadios([radStyleSimple, radStyleButton, radUseShape, radUseShapeDummy]);

        /* 変換後に調整ダイアログを開くための控え / What the adjust dialog needs after the conversion */
        var convertedFrames = [];
        var shouldOpenAdjustDialog = false;
        var initialAlignmentValue = null; /* 0=上, 1=中央, 2=下, 3=均等 / 0=top, 1=center, 2=bottom, 3=justify */

        btnConvert.onClick = function () {
            var currentSelection = app.activeDocument.selection;
            if (!currentSelection || currentSelection.length === 0) { return; }
            /* パス上文字の置き換えは、変換を確定してから行う（キャンセル時に元のパス上文字を壊さないため）
               Path text is swapped out only once the conversion is confirmed, so Cancel leaves it intact */
            currentSelection = preprocessSelectionForConvertDialog(doc, currentSelection);
            var createdFrames = convertSelectionToAreaText(doc, currentSelection,
                radStyleSimple.value, radStyleButton.value, !!radUseShape.value, !!radUseShapeDummy.value);
            if (createdFrames.length > 0) {
                convertedFrames = createdFrames;
                /* ボタン風で変換したときは、調整ダイアログのテキストの配置を中央で開く
                   After a Button-style conversion the adjust dialog opens with the placement centered */
                initialAlignmentValue = radStyleButton.value ? 1 : null;
                shouldOpenAdjustDialog = true;
                convertDialog.close(1);
            } else {
                alert(getLabel("alert.convertFailed"));
            }
        };

        btnCancelConvert.onClick = function () { convertDialog.close(0); };

        addVersionFooter(convertDialog);
        prepareDialogWindow(convertDialog, SCRIPT_NAME + "_convert");
        convertDialog.show();

        /* show() はブロッキング。閉じた後に調整ダイアログを開く / show() blocks, so the adjust dialog opens once this one is closed */
        if (shouldOpenAdjustDialog && convertedFrames.length > 0) {
            showAdjustDialog(doc, convertedFrames[0], convertedFrames, initialAlignmentValue);
        }
    }

    // ============================================================
    // エリア内文字への変換 / Conversion to Area Type
    // ============================================================

    /* フレームの起こし方（シンプル＝実寸＋1pt、ボタン風＝幅1.2倍・高さ1.8倍で中央）/ Frame styles (simple: +1pt; button: 1.2x / 1.8x, centered) */
    var AREA_TEXT_STYLE_SIMPLE = { widthScale: 1, heightScale: 1, widthPadPt: 1, heightPadPt: 1, centerOnText: false, centerText: false };
    var AREA_TEXT_STYLE_BUTTON = { widthScale: 1.2, heightScale: 1.8, widthPadPt: 0, heightPadPt: 0, centerOnText: true, centerText: true };

    /**
     * 候補名から使用可能なフォントを返す（無ければ先頭のフォント）
     * @param {string[]} candidateFontNames - フォント名の候補
     * @returns {TextFont|null} 見つかったフォント
     */
    function findAvailableTextFont(candidateFontNames) {
        for (var i = 0; i < candidateFontNames.length; i++) {
            try {
                var candidateFont = app.textFonts.getByName(candidateFontNames[i]);
                if (candidateFont) return candidateFont;
            } catch (e) { /* 無いフォント名は例外になる / getByName throws for a missing font */ }
        }
        return (app.textFonts.length > 0) ? app.textFonts[0] : null;
    }

    /**
     * エリア内文字か
     * @param {PageItem} pageItem - 対象のオブジェクト
     * @returns {boolean} エリア内文字なら true
     */
    function isAreaTextFrame(pageItem) {
        return !!pageItem && pageItem.typename === "TextFrame" && pageItem.kind === TextType.AREATEXT;
    }

    /**
     * 閉じたパスを取り出す（複合パスは先頭のパスを見る）
     * @param {PageItem} pageItem - 対象のオブジェクト
     * @returns {PathItem|null} 閉じたパス（無ければ null）
     */
    function getClosedPathItem(pageItem) {
        if (!pageItem) return null;
        if (pageItem.typename === "PathItem") {
            return pageItem.closed ? pageItem : null;
        }
        if (pageItem.typename === "CompoundPathItem" && pageItem.pathItems.length > 0) {
            var firstPath = pageItem.pathItems[0];
            return (firstPath && firstPath.closed) ? firstPath : null;
        }
        return null;
    }

    /**
     * 閉じたパスを塗り・線なしのエリア内文字フレームにする
     * @param {Document} doc - 対象ドキュメント
     * @param {PathItem} pathItem - 閉じたパス
     * @returns {TextFrame} 作成したエリア内文字
     */
    function createAreaTextFromPath(doc, pathItem) {
        pathItem.filled = false;
        pathItem.stroked = false;
        return doc.textFrames.areaText(pathItem);
    }

    /**
     * 中身が無くなった複合パスの殻を片付ける
     * @param {PageItem} pageItem - 対象のオブジェクト
     * @returns {void}
     */
    function removeEmptyCompoundPath(pageItem) {
        /* エリア内文字にしたあとの複合パスは参照が無効になっていることがある / The compound path may already be invalid after the conversion */
        try {
            if (pageItem && pageItem.typename === "CompoundPathItem" && pageItem.pathItems.length === 0) { pageItem.remove(); }
        } catch (e) { }
    }

    /**
     * 先頭文字のフォントとサイズを読み取る
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {{font: TextFont|null, size: number}} フォントとサイズ（読めなければ null と 0）
     */
    function getFontAndSize(textFrame) {
        try {
            var charAttrs = textFrame.textRange.characterAttributes;
            return { font: charAttrs.textFont, size: charAttrs.size };
        } catch (e) {
            return { font: null, size: 0 };
        }
    }

    /**
     * フォントとサイズを適用する
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @param {{font: TextFont|null, size: number}} fontAndSize - 適用するフォントとサイズ
     * @returns {void}
     */
    function applyFontAndSize(textFrame, fontAndSize) {
        if (!fontAndSize) return;
        var charAttrs = textFrame.textRange.characterAttributes;
        if (fontAndSize.size > 0) { charAttrs.size = fontAndSize.size; }
        /* 未インストールのフォントは適用に失敗しうる / An uninstalled font can fail to apply */
        if (fontAndSize.font) { try { charAttrs.textFont = fontAndSize.font; } catch (e) { } }
    }

    /**
     * 段落に自動行送りを設定する（Illustrator 上は「自動」表示になり、行送りがフォントサイズに追従する）
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @param {number} leadingPercent - 自動行送り量（％。0 以下・NaN なら何もしない）
     * @returns {void}
     */
    function applyAutoLeading(textFrame, leadingPercent) {
        if (!(leadingPercent > 0)) return;
        for (var i = 0; i < textFrame.paragraphs.length; i++) {
            try {
                textFrame.paragraphs[i].paragraphAttributes.autoLeadingAmount = leadingPercent;
                textFrame.paragraphs[i].characterAttributes.autoLeading = true;
            } catch (e) { }
        }
    }

    /**
     * 自動行送りが有効ならその量（％）を返す。固定の行送りなら 0 を返し、欄を空のままにする
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @returns {number} 自動行送り量（％）
     */
    function getAutoLeadingPercent(textFrame) {
        try {
            if (!textFrame.textRange.characterAttributes.autoLeading) return 0;
            if (textFrame.paragraphs.length > 0) {
                return textFrame.paragraphs[0].paragraphAttributes.autoLeadingAmount || 0;
            }
        } catch (e) { }
        return 0;
    }

    /**
     * geometricBounds の中心座標を返す
     * @param {PageItem} pageItem - 対象のオブジェクト
     * @returns {number[]} [x, y]
     */
    function getBoundsCenter(pageItem) {
        var bounds = pageItem.geometricBounds; /* [left, top, right, bottom] */
        return [(bounds[0] + bounds[2]) / 2, (bounds[1] + bounds[3]) / 2];
    }

    /**
     * テキストの中心を含む図形、無ければ中心が最も近い図形を返す（未使用のものだけ）
     * @param {TextFrame} sourceText - 流し込むテキスト
     * @param {PageItem[]} shapeItems - 候補の図形
     * @param {PageItem[]} usedShapes - 使用済みの図形
     * @returns {PageItem|null} 流し込み先の図形
     */
    function findShapeForText(sourceText, shapeItems, usedShapes) {
        var textCenter = getBoundsCenter(sourceText);
        var nearestShape = null, nearestDistance = -1;

        for (var i = 0; i < shapeItems.length; i++) {
            var shapeItem = shapeItems[i];

            var isUsed = false;
            for (var j = 0; j < usedShapes.length; j++) {
                if (usedShapes[j] === shapeItem) { isUsed = true; break; }
            }
            if (isUsed) continue;

            var shapeBounds = shapeItem.geometricBounds;
            if (textCenter[0] >= shapeBounds[0] && textCenter[0] <= shapeBounds[2] &&
                textCenter[1] <= shapeBounds[1] && textCenter[1] >= shapeBounds[3]) {
                return shapeItem;
            }

            var shapeCenter = getBoundsCenter(shapeItem);
            var dx = shapeCenter[0] - textCenter[0], dy = shapeCenter[1] - textCenter[1];
            var distance = dx * dx + dy * dy;
            if (nearestDistance < 0 || distance < nearestDistance) {
                nearestDistance = distance;
                nearestShape = shapeItem;
            }
        }
        return nearestShape;
    }

    /**
     * 選択内容を指定の方法でエリア内文字に変換し、作成したフレームを選択して返す
     * @param {Document} doc - 対象ドキュメント
     * @param {PageItem[]} selectedItems - 変換する選択
     * @param {boolean} useSimple - シンプル
     * @param {boolean} useButton - ボタン風
     * @param {boolean} useShape - 選択した図形に流し込む
     * @param {boolean} useShapeDummy - 選択した図形にダミーテキスト
     * @returns {TextFrame[]} 作成したエリア内文字
     */
    function convertSelectionToAreaText(doc, selectedItems, useSimple, useButton, useShape, useShapeDummy) {
        var createdFrames = [];

        if (useShapeDummy) { createdFrames = fillShapesWithDummyText(doc, selectedItems); }
        else if (useShape) { createdFrames = pourTextsIntoShapes(doc, selectedItems); }
        else if (useSimple) { createdFrames = convertPointTexts(doc, selectedItems, AREA_TEXT_STYLE_SIMPLE); }
        else if (useButton) { createdFrames = convertPointTexts(doc, selectedItems, AREA_TEXT_STYLE_BUTTON); }

        if (createdFrames.length > 0) {
            app.activeDocument.selection = createdFrames;
            app.redraw();
        }
        return createdFrames;
    }

    /**
     * 選択した閉じたパスをエリア内文字にしてダミー文字を流し込む
     * @param {Document} doc - 対象ドキュメント
     * @param {PageItem[]} selectedItems - 選択オブジェクト
     * @returns {TextFrame[]} 作成したエリア内文字
     */
    function fillShapesWithDummyText(doc, selectedItems) {
        var createdFrames = [];
        var dummyText = (uiLang === "ja") ? DUMMY_TEXT_JA : DUMMY_TEXT_EN;
        var dummyFont = findAvailableTextFont((uiLang === "ja") ? DUMMY_FONT_JA : DUMMY_FONT_EN);

        for (var i = 0; i < selectedItems.length; i++) {
            var sourceShape = selectedItems[i];
            var closedPath = getClosedPathItem(sourceShape);
            if (!closedPath) continue;
            /* 種類によってはエリア内文字にできないので、失敗したものは飛ばす / Some shapes cannot become Area Type, so failures are skipped */
            try {
                var dummyFrame = createAreaTextFromPath(doc, closedPath);
                dummyFrame.contents = dummyText;
                applyFontAndSize(dummyFrame, { font: dummyFont, size: DUMMY_FONT_SIZE });
                createdFrames.push(dummyFrame);
                /* 複合パスは先頭のパスだけを枠にするので、空になった殻を残さない / Drop the compound shell left empty */
                removeEmptyCompoundPath(sourceShape);
            } catch (e) { }
        }
        return createdFrames;
    }

    /**
     * 選択テキストを、対応する閉じたパスのエリア内文字に流し込む
     * @param {Document} doc - 対象ドキュメント
     * @param {PageItem[]} selectedItems - 選択オブジェクト（テキストと図形）
     * @returns {TextFrame[]} 作成したエリア内文字
     */
    function pourTextsIntoShapes(doc, selectedItems) {
        var createdFrames = [];
        var sourceTexts = [], shapeItems = [];
        for (var i = 0; i < selectedItems.length; i++) {
            /* 複合パスも図形として受け付ける（変換ダイアログのラジオ判定と合わせる）
               Compound paths count as shapes too, matching how the convert dialog enables the radios */
            if (selectedItems[i].typename === "TextFrame") { sourceTexts.push(selectedItems[i]); }
            else if (getClosedPathItem(selectedItems[i])) { shapeItems.push(selectedItems[i]); }
        }

        var usedShapes = [];
        for (var textIndex = 0; textIndex < sourceTexts.length; textIndex++) {
            var sourceText = sourceTexts[textIndex];
            var targetShape = findShapeForText(sourceText, shapeItems, usedShapes);
            if (!targetShape) continue;
            usedShapes.push(targetShape);
            /* 1組で失敗しても残りを処理する / One failing pair must not stop the rest */
            try {
                var sourceContents = sourceText.contents;
                var fontAndSize = getFontAndSize(sourceText);
                /* 複合パスごと複製してから、その中の閉じたパスを枠にする
                   Duplicate the whole item, then use the closed path inside the copy as the frame */
                var duplicatedShape = targetShape.duplicate();
                var areaFrame = createAreaTextFromPath(doc, getClosedPathItem(duplicatedShape));
                areaFrame.contents = sourceContents;
                applyFontAndSize(areaFrame, fontAndSize);
                removeEmptyCompoundPath(duplicatedShape);
                sourceText.remove();
                targetShape.remove();
                createdFrames.push(areaFrame);
            } catch (e) { }
        }
        return createdFrames;
    }

    /**
     * ポイント文字を、その大きさから起こした長方形のエリア内文字に置き換える
     * @param {Document} doc - 対象ドキュメント
     * @param {PageItem[]} selectedItems - 選択オブジェクト
     * @param {Object} frameStyle - AREA_TEXT_STYLE_SIMPLE / AREA_TEXT_STYLE_BUTTON
     * @returns {TextFrame[]} 作成したエリア内文字
     */
    function convertPointTexts(doc, selectedItems, frameStyle) {
        var createdFrames = [];
        for (var i = selectedItems.length - 1; i >= 0; i--) {
            var pointText = selectedItems[i];
            if (pointText.typename !== "TextFrame" || pointText.kind !== TextType.POINTTEXT) continue;
            /* 1件で失敗しても残りを処理する / One failure must not stop the rest */
            try {
                var frameBox = buildFrameBox(pointText.geometricBounds, frameStyle);
                var textContents = pointText.contents;
                var fontAndSize = getFontAndSize(pointText);

                var frameRect = doc.pathItems.rectangle(frameBox.top, frameBox.left, frameBox.width, frameBox.height);
                var areaFrame = createAreaTextFromPath(doc, frameRect);
                areaFrame.contents = textContents;
                applyFontAndSize(areaFrame, fontAndSize);

                if (frameStyle.centerText) {
                    areaFrame.textRange.paragraphAttributes.justification = Justification.CENTER;
                    /* DOM の verticalAlignment はエリア内文字で効かないことがあるため、
                       調整ダイアログと同じダイナミックアクション（adobe_frameAlignment）で中央に寄せる
                       The DOM's verticalAlignment can fail on Area Type, so the same dynamic action as the adjust dialog centers it */
                    applyAreaTextFrameAlignment(areaFrame, 1, false);
                }

                createdFrames.push(areaFrame);
                pointText.remove();
            } catch (e) { }
        }
        return createdFrames;
    }

    /**
     * スタイル定義からフレーム矩形の位置とサイズを求める
     * @param {number[]} bounds - 元テキストの geometricBounds
     * @param {Object} frameStyle - AREA_TEXT_STYLE_SIMPLE / AREA_TEXT_STYLE_BUTTON
     * @returns {{top: number, left: number, width: number, height: number}} 矩形
     */
    function buildFrameBox(bounds, frameStyle) {
        var origWidth = bounds[2] - bounds[0], origHeight = bounds[1] - bounds[3];
        var width = origWidth * frameStyle.widthScale + frameStyle.widthPadPt;
        var height = origHeight * frameStyle.heightScale + frameStyle.heightPadPt;
        return {
            top: frameStyle.centerOnText ? bounds[1] + (height - origHeight) / 2 : bounds[1],
            left: frameStyle.centerOnText ? bounds[0] - (width - origWidth) / 2 : bounds[0],
            width: width,
            height: height
        };
    }

    /**
     * 段落の行揃え・インデント・行送り・禁則・文字組み・タブを適用する
     * @param {TextFrame} textFrame - 対象のテキストフレーム
     * @param {Object} adjustSettings - readAdjustmentSettings() の戻り値
     * @returns {void}
     */
    function applyParagraphSettings(textFrame, adjustSettings) {
        try {
            var paraAttrs = textFrame.textRange.paragraphAttributes;
            paraAttrs.justification = adjustSettings.justification;
            paraAttrs.leftIndent = adjustSettings.leftIndentPt;
            paraAttrs.rightIndent = adjustSettings.rightIndentPt;
        } catch (e) { }
        applyAutoLeading(textFrame, adjustSettings.leadingPercent);
        applyKerningToTextFrame(textFrame, adjustSettings.kerning);
        applyKinsokuToTextFrame(textFrame, adjustSettings.kinsoku);
        applyMojikumiToTextFrame(textFrame, adjustSettings.mojikumiIndex);
        if (adjustSettings.tabMode === "leader") { applyLeaderTabStops(textFrame); }
        else if (adjustSettings.tabMode === "clear") { clearTabStops(textFrame); }
    }

    // ============================================================
    // 分離ダイアログ：エリア内文字 → 囲み罫＋ポイント文字
    // Separate dialog: Area Type → rectangle plus point text
    // ============================================================

    /**
     * 分離できるエリア内文字か（ロック・非表示のものは対象外）
     * @param {PageItem} pageItem - 対象のオブジェクト
     * @returns {boolean} 分離できれば true
     */
    function isSeparableAreaTextFrame(pageItem) {
        /* 削除済みの参照などはプロパティを読むと例外になる / A stale reference throws on any property read */
        try {
            if (!isAreaTextFrame(pageItem)) return false;
            if (pageItem.locked || pageItem.hidden) return false;
            var ownerLayer = pageItem.layer;
            if (ownerLayer && (ownerLayer.locked || !ownerLayer.visible)) return false;
        } catch (e) { return false; }
        return true;
    }

    /**
     * あふれた文字が隠れないよう、枠の高さを収まる最小の高さまで広げる
     * 入れ子のダイアログから app.doScript を呼ばずに済むよう、自動サイズ調整アクションは使わない
     * The auto-size action is avoided here, so nothing calls app.doScript from a nested dialog
     * @param {TextFrame} areaTextFrame - 対象のエリア内文字
     * @returns {void}
     */
    function resolveFrameOverset(areaTextFrame) {
        if (!isFrameOverset(areaTextFrame)) return;

        var textPath = areaTextFrame.textPath;

        var startHeight = getFramePathHeight(areaTextFrame);
        if (!(startHeight > 0)) return;

        var growStep = getRepresentativeFontSize(areaTextFrame) * 2;
        if (!(growStep > 0)) growStep = 24;

        /**
         * その高さにしてもあふれが残るか
         * @param {number} frameHeight - 試す高さ（pt）
         * @returns {boolean} あふれが残れば true（高さを変えられなければ true）
         */
        function isOversetAtHeight(frameHeight) {
            try { textPath.height = frameHeight; } catch (e0) { return true; }
            return isFrameOverset(areaTextFrame);
        }

        /* 収まる高さが見つかるまで、伸ばす量を倍にしながら広げる / Grow with a doubling step until a height that fits turns up */
        var oversetHeight = startHeight, fittedHeight = 0;
        for (var attempt = 0; attempt < 24; attempt++) {
            var candidateHeight = oversetHeight + growStep;
            if (!isOversetAtHeight(candidateHeight)) { fittedHeight = candidateHeight; break; }
            oversetHeight = candidateHeight;
            growStep *= 2;
        }
        if (!fittedHeight) {
            /* どこまで広げても収まらないときは元の高さに戻す / Put the original height back when nothing ever fits */
            try { textPath.height = startHeight; } catch (e1) { }
            return;
        }

        /* 収まる範囲で最小の高さに詰める（1pt刻みまで）/ Narrow down to the shortest height that still fits (within 1pt) */
        while (fittedHeight - oversetHeight > 1) {
            var midHeight = (fittedHeight + oversetHeight) / 2;
            if (isOversetAtHeight(midHeight)) { oversetHeight = midHeight; }
            else { fittedHeight = midHeight; }
        }
        try { textPath.height = fittedHeight; } catch (e2) { }
    }

    /**
     * 改行として扱う文字か
     * @param {string} character - 1文字
     * @returns {boolean} 改行なら true
     */
    function isLineBreakChar(character) {
        /* \u0003 は Illustrator の強制改行 / \u0003 is Illustrator's forced line break */
        return character === "\r" || character === "\n" || character === "\u0003" || character === "\u2028" || character === "\u2029";
    }

    /**
     * 折り返し位置で行末に残るスペースか（欧文スペース・タブ）
     * @param {string} character - 1文字
     * @returns {boolean} スペースなら true
     */
    function isWrapSpaceChar(character) {
        return character === " " || character === "\t";
    }

    /**
     * 改行・強制改行を取り除いた文字列と、それに合わせた文字属性を返す
     * @param {string} sourceText - 元の文字列
     * @param {Object[]} snapshots - snapshotCharacterAttributes() の戻り値（文字列と1対1）
     * @returns {{contents: string, snapshots: Object[]}} 改行を除いた文字列と文字属性
     */
    function removeLineBreakChars(sourceText, snapshots) {
        var joinedText = "", keptSnapshots = [];
        for (var i = 0; i < sourceText.length; i++) {
            if (isLineBreakChar(sourceText.charAt(i))) continue;
            joinedText += sourceText.charAt(i);
            if (i < snapshots.length) { keptSnapshots.push(snapshots[i]); }
        }
        return { contents: joinedText, snapshots: keptSnapshots };
    }

    /**
     * エリア内文字の親（レイヤーまたはグループ）を返す。取れなければドキュメント
     * @param {Document} doc - 対象ドキュメント
     * @param {PageItem} pageItem - 対象のオブジェクト
     * @returns {Layer|GroupItem|Document} パスとテキストを追加できる親
     */
    function getOwnerContainer(doc, pageItem) {
        try {
            var parentContainer = pageItem.parent;
            if (parentContainer && parentContainer.pathItems && parentContainer.textFrames) return parentContainer;
        } catch (e) { }
        return doc;
    }

    /**
     * 折り返し位置に強制改行を入れた文字列と、1文字ごとの元インデックスを返す
     * @param {TextFrame} areaTextFrame - 対象のエリア内文字
     * @returns {{contents: string, sourceIndices: number[]}|null} 変換後の文字列と元インデックス（折り返しが無ければ null）
     */
    function buildForcedLineBreakText(areaTextFrame) {
        var sourceText, frameLines;
        try {
            sourceText = areaTextFrame.contents;
            frameLines = areaTextFrame.lines;
        } catch (e) { return null; }
        if (!sourceText || !frameLines || frameLines.length < 2) return null;

        var brokenText = "", sourceIndices = [], position = 0;
        for (var i = 0; i < frameLines.length && position < sourceText.length; i++) {
            var lineLength = frameLines[i].characters.length;
            var lineStartLength = brokenText.length;
            for (var j = 0; j < lineLength && position < sourceText.length; j++) {
                brokenText += sourceText.charAt(position);
                sourceIndices.push(position);
                position++;
            }
            if (position >= sourceText.length) break;

            /* すでに改行で終わっている行はそのまま。折り返しだけを強制改行に置き換える
               A line that already ends in a return is left alone; only the wraps become hard returns */
            if (isLineBreakChar(sourceText.charAt(position - 1))) continue;
            if (isLineBreakChar(sourceText.charAt(position))) {
                brokenText += sourceText.charAt(position);
                sourceIndices.push(position);
                position++;
            } else {
                /* 折り返し位置に残ったスペースは削る（ポイント文字では行揃えの幅に数えられ、中央・右揃えがずれるため）
                   Drop the spaces left at the wrap: point type counts them in the line width, which shifts centered and right-aligned lines */
                var breakSourceIndex = position - 1;
                while (brokenText.length > lineStartLength && isWrapSpaceChar(brokenText.charAt(brokenText.length - 1))) {
                    brokenText = brokenText.slice(0, -1);
                    breakSourceIndex = sourceIndices.pop();
                }
                brokenText += "\r";
                sourceIndices.push(breakSourceIndex);
            }
        }

        /* 文字あふれで lines に出てこない分を、そのまま末尾に足す
           Overset characters never show up in lines, so they are appended as they are */
        while (position < sourceText.length) {
            brokenText += sourceText.charAt(position);
            sourceIndices.push(position);
            position++;
        }
        return { contents: brokenText, sourceIndices: sourceIndices };
    }

    /**
     * 強制改行を入れた文字列に合わせて、控えた文字属性を並べ直す
     * @param {Object[]} snapshots - snapshotCharacterAttributes() の戻り値
     * @param {number[]} sourceIndices - 1文字ごとの元インデックス
     * @returns {Object[]} 並べ直した文字属性
     */
    function remapCharacterSnapshots(snapshots, sourceIndices) {
        if (!snapshots.length) return snapshots;
        var remappedSnapshots = [];
        for (var i = 0; i < sourceIndices.length; i++) {
            var sourceIndex = sourceIndices[i];
            if (sourceIndex < 0) sourceIndex = 0;
            if (sourceIndex >= snapshots.length) sourceIndex = snapshots.length - 1;
            remappedSnapshots.push(snapshots[sourceIndex]);
        }
        return remappedSnapshots;
    }

    /**
     * 囲み罫の見た目を「枠の処理」に合わせる（削除したときは null を返す）
     * @param {PathItem} frameRect - 囲み罫
     * @param {Object} adjustSettings - strokeBlack / hidePath / removePath を持つ設定
     * @returns {PathItem|null} 残した囲み罫
     */
    function applyFrameHandling(frameRect, adjustSettings) {
        if (adjustSettings.strokeBlack) {
            var blackColor = new CMYKColor();
            blackColor.cyan = 0; blackColor.magenta = 0; blackColor.yellow = 0; blackColor.black = 100;
            frameRect.strokeColor = blackColor;
            frameRect.strokeWidth = 1;
        } else if (adjustSettings.hidePath) {
            frameRect.stroked = false;
        } else if (adjustSettings.removePath) {
            frameRect.remove();
            return null;
        }
        return frameRect;
    }

    /* 枠のパス（TextPath）から写す塗り・線の属性 / Paint attributes copied from the frame's TextPath */
    var FRAME_PATH_PAINT_KEYS = [
        "filled", "fillColor", "fillOverprint", "evenodd",
        "stroked", "strokeColor", "strokeWidth", "strokeDashes", "strokeDashOffset",
        "strokeCap", "strokeJoin", "strokeMiterLimit", "strokeOverprint",
        "opacity", "blendingMode"
    ];

    /**
     * エリア内文字の枠を、同じ形・塗り・線のパスとして作り直す
     * アウトライン化しても枠のパスは出てこないため、textPath のパスポイントと属性を写す
     * Outlining never outputs the frame path, so the TextPath's points and paint are copied instead
     * @param {TextFrame} areaTextFrame - 元のエリア内文字
     * @param {Layer|GroupItem|Document} ownerContainer - パスを追加する親
     * @returns {PathItem} 作り直した枠
     */
    function rebuildStyledFramePath(areaTextFrame, ownerContainer) {
        var textPath = areaTextFrame.textPath;
        var sourcePoints = textPath.pathPoints;
        var anchorList = [];
        for (var i = 0; i < sourcePoints.length; i++) { anchorList.push(sourcePoints[i].anchor); }

        var framePath = ownerContainer.pathItems.add();
        framePath.setEntirePath(anchorList);
        for (var j = 0; j < sourcePoints.length; j++) {
            framePath.pathPoints[j].leftDirection = sourcePoints[j].leftDirection;
            framePath.pathPoints[j].rightDirection = sourcePoints[j].rightDirection;
            framePath.pathPoints[j].pointType = sourcePoints[j].pointType;
        }
        framePath.closed = textPath.closed;

        /* 読めない属性（線なしの破線など）は飛ばす / Skip attributes that cannot be read or written */
        for (var k = 0; k < FRAME_PATH_PAINT_KEYS.length; k++) {
            try { framePath[FRAME_PATH_PAINT_KEYS[k]] = textPath[FRAME_PATH_PAINT_KEYS[k]]; } catch (e) { }
        }
        return framePath;
    }

    /**
     * 行揃えに合わせて、ポイント文字の基準点を置く X 座標を返す
     * ポイント文字は左揃えなら基準点から右へ、中央揃えなら基準点を中心に、右揃えなら基準点から左へ組まれる
     * Point type sets text rightward from the anchor when left-aligned, around it when centered, leftward when right-aligned
     * @param {number[]} frameBounds - 元の枠の geometricBounds
     * @param {number} insetPt - 枠の間隔（pt）
     * @param {Justification} justification - ポイント文字の行揃え
     * @returns {number} 基準点の X 座標
     */
    function getPointAnchorX(frameBounds, insetPt, justification) {
        if (justification === Justification.CENTER || justification === Justification.FULLJUSTIFYLASTLINECENTER) {
            return (frameBounds[0] + frameBounds[2]) / 2;
        }
        if (justification === Justification.RIGHT || justification === Justification.FULLJUSTIFYLASTLINERIGHT) {
            return frameBounds[2] - insetPt;
        }
        return frameBounds[0] + insetPt;
    }

    /**
     * エリア内文字の1行目のベースラインの高さ（Y座標）を実測する
     * 複製をポイント文字に変換し、その anchor を読む（先頭ベースラインの位置・間隔・垂直方向の揃えを反映）
     * convertAreaObjectToPointObject() は null を返すので、変換後のオブジェクトは参照の差分で探す
     * The duplicate is converted to point type and its anchor is read; the method returns null,
     * so the converted object is found as the one reference that was not there before
     * @param {TextFrame} areaTextFrame - 元のエリア内文字
     * @returns {number|null} ベースラインの Y 座標（測れなければ null）
     */
    function measureFirstBaselineY(areaTextFrame) {
        var ownerContainer = areaTextFrame.parent;
        var duplicatedFrame = areaTextFrame.duplicate();
        var knownFrames = [];
        for (var i = 0; i < ownerContainer.textFrames.length; i++) { knownFrames.push(ownerContainer.textFrames[i]); }

        /* あふれた文字の確認アラートを出さない / Keep the overset warning from popping up */
        var savedInteractionLevel = app.userInteractionLevel;
        app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;
        var isConverted = true;
        try { duplicatedFrame.convertAreaObjectToPointObject(); } catch (eConvert) { isConverted = false; }
        app.userInteractionLevel = savedInteractionLevel;
        if (!isConverted) {
            /* 変換できなければ複製を片付ける / Clean up the duplicate when it cannot be converted */
            try { duplicatedFrame.remove(); } catch (eRemove) { }
            return null;
        }

        for (var j = 0; j < ownerContainer.textFrames.length; j++) {
            var candidateFrame = ownerContainer.textFrames[j];
            var isKnown = false;
            for (var k = 0; k < knownFrames.length; k++) {
                if (knownFrames[k] === candidateFrame) { isKnown = true; break; }
            }
            if (isKnown) continue;
            /* 読めなくても変換後の文字は必ず消す / Always remove the converted text, even when the anchor cannot be read */
            var baselineY = null;
            try { baselineY = candidateFrame.anchor[1]; } catch (eAnchor) { baselineY = null; }
            candidateFrame.remove();
            return baselineY;
        }
        return null;
    }

    /**
     * エリア内文字を、囲み罫とポイント文字に分解し、できたオブジェクトを返す
     * できたオブジェクトは元のレイヤー・グループの、元の重ね順の位置に置く
     * The new objects stay in the original layer or group, at the original stacking position
     * @param {Document} doc - 対象ドキュメント
     * @param {TextFrame} areaTextFrame - 分解するエリア内文字
     * @param {Object} adjustSettings - 調整ダイアログの設定に、枠とテキストの処理を足したもの
     * @returns {PageItem[]} 作成したポイント文字と囲み罫
     */
    function separateAreaTextFrame(doc, areaTextFrame, adjustSettings) {
        /* 枠の大きさを読む前に解決しておく（囲み罫と行の分かれ方を実際の文字量に合わせるため）
           Resolved before the size is read, so the rectangle and the line breaks match the real amount of text */
        if (adjustSettings.resolveOverset) { resolveFrameOverset(areaTextFrame); }

        var frameBounds = areaTextFrame.geometricBounds;
        var areaInsetPt = areaTextFrame.spacing || 0;

        /* 削除する前に、文字ごとの書式と1行目のベースラインの位置を控える
           Snapshot the per-character formatting and the first baseline before the frame goes away */
        var charAttrSnapshots = snapshotCharacterAttributes(areaTextFrame);
        var firstLineOffset = getRepresentativeFontSize(areaTextFrame);
        /* 変換は DOM 側で失敗しうる。測れなければ従来の位置合わせに任せる / The conversion can fail in the DOM; then the rough placement stands */
        /* 1行も枠に入っていない（全文があふれている）ときは測れない / Nothing to measure when not a single line fits the frame */
        var firstBaselineY = null;
        if (areaTextFrame.lines.length > 0) {
            try { firstBaselineY = measureFirstBaselineY(areaTextFrame); } catch (eBaseline) { firstBaselineY = null; }
        }
        var pointTextContents = areaTextFrame.contents;

        /* 見かけの改行を強制改行に変換する（文字属性も同じ並びに合わせる）
           Turn the visual wraps into hard returns, keeping the attributes lined up with them */
        if (adjustSettings.removeLineBreaks) {
            /* 改行・強制改行を削除して1行にする（強制改行への変換とは併用しない）
               Remove the returns for a single line (never combined with the hard-return conversion) */
            var joinedText = removeLineBreakChars(pointTextContents, charAttrSnapshots);
            pointTextContents = joinedText.contents;
            charAttrSnapshots = joinedText.snapshots;
        } else if (adjustSettings.forceLineBreaks) {
            var brokenText = buildForcedLineBreakText(areaTextFrame);
            if (brokenText) {
                pointTextContents = brokenText.contents;
                charAttrSnapshots = remapCharacterSnapshots(charAttrSnapshots, brokenText.sourceIndices);
            }
        }

        var ownerContainer = getOwnerContainer(doc, areaTextFrame);
        var frameRect = createSeparatedFrame(areaTextFrame, ownerContainer, frameBounds, adjustSettings);

        /* ひとまず枠の左上に置き、書式を戻した後で元の位置に合わせる / Placed at the frame's top left for now, aligned once the formatting is back */
        var pointTextFrame = ownerContainer.textFrames.add();
        pointTextFrame.contents = pointTextContents;
        pointTextFrame.position = [frameBounds[0] - adjustSettings.spacingPt, frameBounds[1] + adjustSettings.spacingPt - firstLineOffset];

        /* 元の重ね順に差し込む（囲み罫の上にポイント文字）/ Slot both in at the original depth, text above the rectangle */
        try {
            frameRect.moveBefore(areaTextFrame);
            pointTextFrame.moveBefore(frameRect);
        } catch (eOrder) { }

        /* 既定の線をいったん外し、このあと文字単位で復元する（空のテキストでは書き込めないことがある）
           Clear the default stroke, then restore per character (an empty text may refuse the write) */
        try {
            pointTextFrame.textRange.characterAttributes.strokeColor = new NoColor();
            pointTextFrame.textRange.characterAttributes.strokeWeight = 0;
        } catch (e0) { }
        restoreCharacterAttributes(pointTextFrame, charAttrSnapshots, false);

        areaTextFrame.remove();

        var createdItems = [pointTextFrame];
        var keptFrameRect = adjustSettings.keepPathStyle ? frameRect : applyFrameHandling(frameRect, adjustSettings);
        if (keptFrameRect) { createdItems.push(keptFrameRect); }

        applyParagraphSettings(pointTextFrame, adjustSettings);
        /* 文字サイズと行揃えを適用した後に合わせる / Aligned once the sizes and justification are applied */
        if (firstBaselineY !== null) { alignPointTextToOriginal(pointTextFrame, frameBounds, areaInsetPt, firstBaselineY); }
        return createdItems;
    }

    /**
     * 分離後の枠を作る。［枠のスタイルを保持］なら元の枠を作り直し、それ以外はオフセット分だけ外側に広げた長方形
     * @param {TextFrame} areaTextFrame - 元のエリア内文字
     * @param {Layer|GroupItem|Document} ownerContainer - 枠を追加する親
     * @param {number[]} frameBounds - 元の枠の geometricBounds
     * @param {Object} adjustSettings - spacingPt / keepPathStyle を持つ設定
     * @returns {PathItem} 作った枠
     */
    function createSeparatedFrame(areaTextFrame, ownerContainer, frameBounds, adjustSettings) {
        /* 枠のスタイルを保持：元の形・塗り・線のまま（長方形を作らず、オフセット分も広げない）
           Keep the frame's style: the original shape and paint (no rectangle, not grown by the offset) */
        if (adjustSettings.keepPathStyle) { return rebuildStyledFramePath(areaTextFrame, ownerContainer); }
        var spacingPt = adjustSettings.spacingPt;
        var left = frameBounds[0] - spacingPt, top = frameBounds[1] + spacingPt;
        var right = frameBounds[2] + spacingPt, bottom = frameBounds[3] - spacingPt;
        var frameRect = ownerContainer.pathItems.rectangle(top, left, right - left, top - bottom);
        frameRect.filled = false;
        frameRect.stroked = true;
        return frameRect;
    }

    /**
     * ポイント文字の基準点を、元のエリア内文字の1行目の位置にそろえる
     * anchor は読み取り専用なので translate で動かす。X は行揃えで決まる枠の左端・中央・右端
     * anchor is read-only, so translate moves it; X is the frame's left, center or right, by justification
     * @param {TextFrame} pointTextFrame - 分離してできたポイント文字
     * @param {number[]} frameBounds - 元の枠の geometricBounds
     * @param {number} areaInsetPt - 元の枠の間隔（pt）
     * @param {number} firstBaselineY - 元の1行目のベースラインの Y 座標
     * @returns {void}
     */
    function alignPointTextToOriginal(pointTextFrame, frameBounds, areaInsetPt, firstBaselineY) {
        /* 空のテキストには段落が無い / Empty text has no paragraph to read */
        if (!pointTextFrame.paragraphs.length) return;
        var pointAnchor = pointTextFrame.anchor;
        var anchorX = getPointAnchorX(frameBounds, areaInsetPt, pointTextFrame.paragraphs[0].paragraphAttributes.justification);
        pointTextFrame.translate(anchorX - pointAnchor[0], firstBaselineY - pointAnchor[1]);
    }

    /**
     * 「テキストを分離」ダイアログ。1つでも分離できたら true を返す
     * adjustSettings は調整ダイアログから受け取り、枠とテキストの処理だけを足して使う
     * adjustSettings comes from the adjust dialog; only the frame and text handling is added here
     * @param {Document} doc - 対象ドキュメント
     * @param {TextFrame[]} areaTextFrames - 分離するエリア内文字
     * @param {Object} adjustSettings - readAdjustmentSettings() の戻り値
     * @returns {boolean} 1つでも分離できたら true
     */
    function showSeparateTextDialog(doc, areaTextFrames, adjustSettings) {
        var separateDialog = new Window("dialog", getLabel("dialog.separateTitle"));
        setupWindow(separateDialog);

        var frameHandlingPanel = separateDialog.add("panel", undefined, getLabel("panel.frameHandling"));
        setupPanel(frameHandlingPanel, 6);
        var radStrokeBlack = frameHandlingPanel.add("radiobutton", undefined, getLabel("radio.strokeBlack"));
        var radHidePath = frameHandlingPanel.add("radiobutton", undefined, getLabel("radio.hidePath"));
        var radRemovePath = frameHandlingPanel.add("radiobutton", undefined, getLabel("radio.removePath"));
        var radKeepPathStyle = frameHandlingPanel.add("radiobutton", undefined, getLabel("radio.keepPathStyle"));
        radKeepPathStyle.helpTip = getLabel("tooltip.keepPathStyle");
        radStrokeBlack.value = true;
        bindExclusiveRadios([radStrokeBlack, radHidePath, radRemovePath, radKeepPathStyle]);

        /* テキストの処理：あふれの解決、折り返しの強制改行化、改行の削除
           Text handling: resolving the overset, turning the wraps into hard returns, removing the returns */
        var textHandlingPanel = separateDialog.add("panel", undefined, getLabel("panel.textHandling"));
        setupPanel(textHandlingPanel, 6);
        var chkResolveOverset = textHandlingPanel.add("checkbox", undefined, getLabel("checkbox.resolveOverset"));
        var chkForceLineBreaks = textHandlingPanel.add("checkbox", undefined, getLabel("checkbox.forceLineBreaks"));
        var chkRemoveLineBreaks = textHandlingPanel.add("checkbox", undefined, getLabel("checkbox.removeLineBreaks"));
        chkResolveOverset.helpTip = getLabel("tooltip.resolveOverset");
        chkForceLineBreaks.helpTip = getLabel("tooltip.forceLineBreaks");
        chkRemoveLineBreaks.helpTip = getLabel("tooltip.removeLineBreaks");
        chkResolveOverset.value = true;
        chkForceLineBreaks.value = true;
        chkRemoveLineBreaks.value = false;
        /* 改行を削除するなら、折り返しに改行を入れる処理は使えない / Removing the returns rules out inserting them at the wraps */
        chkRemoveLineBreaks.onClick = function () { chkForceLineBreaks.enabled = !chkRemoveLineBreaks.value; };

        /* ボタンエリア：右寄せで［キャンセル］［OK］/ Button area: Cancel and OK, right-aligned */
        var buttonRow = addButtonRow(separateDialog);
        var btnCancelSeparate = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        var btnRunSeparate = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });

        var didSeparate = false;

        btnRunSeparate.onClick = function () {
            adjustSettings.strokeBlack = radStrokeBlack.value;
            adjustSettings.hidePath = radHidePath.value;
            adjustSettings.removePath = radRemovePath.value;
            adjustSettings.keepPathStyle = radKeepPathStyle.value;
            adjustSettings.resolveOverset = chkResolveOverset.value;
            adjustSettings.removeLineBreaks = chkRemoveLineBreaks.value;
            adjustSettings.forceLineBreaks = chkForceLineBreaks.value && !chkRemoveLineBreaks.value;

            /* 分離するとオブジェクトが置き換わるので後ろから処理する
               Each frame is replaced as it goes, so the list is walked from the back */
            var createdItems = [];
            for (var i = areaTextFrames.length - 1; i >= 0; i--) {
                var areaTextFrame = areaTextFrames[i];
                if (!isSeparableAreaTextFrame(areaTextFrame)) continue;
                /* 1フレームで失敗しても残りを処理できるようにする / One failing frame must not stop the rest */
                try {
                    createdItems = createdItems.concat(separateAreaTextFrame(doc, areaTextFrame, adjustSettings));
                    didSeparate = true;
                } catch (e) { }
            }

            /* 何も分離できなかったときは、選択も触らずダイアログを開いたままにする
               When nothing could be separated, the selection is left alone and the dialog stays open */
            if (!didSeparate) { alert(getLabel("alert.separateFailed")); return; }

            /* 削除済みの参照が選択に残らないよう、できたオブジェクトを選び直す
               Re-select what was created, so the deleted frames do not linger in the selection */
            try { doc.selection = createdItems.length ? createdItems : null; } catch (e2) { }
            app.redraw();
            separateDialog.close(1);
        };
        btnCancelSeparate.onClick = function () { separateDialog.close(0); };

        alignRightOnlyButtonRow(buttonRow);
        prepareDialogWindow(separateDialog, SCRIPT_NAME + "_separate");
        separateDialog.show();
        return didSeparate;
    }

    // ============================================================
    // 調整ダイアログの組み立て / Building the adjust dialog
    // ============================================================

    /**
     * 行揃え・テキストの配置のアイコンボタンを1つ追加する（描画は呼び出し側で onDraw に付ける）
     * @param {Panel} parentPanel - 追加先のパネル
     * @param {string} helpTipText - ツールチップ
     * @param {string} iconType - アイコン種別
     * @returns {Button} 追加したボタン
     */
    function addIconButton(parentPanel, helpTipText, iconType) {
        var iconButton = parentPanel.add("button", undefined, "");
        iconButton.helpTip = helpTipText;
        iconButton.preferredSize = [ICON_BUTTON_SIZE, ICON_BUTTON_SIZE];
        iconButton.minimumSize = [ICON_BUTTON_SIZE, ICON_BUTTON_SIZE];
        iconButton.maximumSize = [ICON_BUTTON_SIZE, ICON_BUTTON_SIZE];
        iconButton.iconType = iconType;
        return iconButton;
    }

    /**
     * ラベル・数値欄・単位を並べた行を追加する
     * @param {Group} parentGroup - 追加先
     * @param {string} labelString - 行ラベル（空文字なら字下げ用の空きラベル）
     * @param {number|null} labelWidth - 行ラベルの幅（null なら指定しない）
     * @param {string} initialText - 欄の初期値
     * @param {number} fieldCharacters - 欄の文字数
     * @param {string} unitText - 単位
     * @param {boolean} [unitOutside] - true なら単位を欄の外に置く（既定は欄の中）
     * @returns {Object} { row, label, field, unitLabel }（unitLabel は欄の外に置いたときだけ）
     */
    function addNumberRow(parentGroup, labelString, labelWidth, initialText, fieldCharacters, unitText, unitOutside) {
        var fieldRow = parentGroup.add("group");
        var rowLabel = fieldRow.add("statictext", undefined, labelString);
        if (labelWidth !== null) { rowLabel.preferredSize.width = labelWidth; }
        var numberField = addSteppedEditText(fieldRow, initialText, unitOutside ? "" : unitText);
        numberField.characters = fieldCharacters;
        var unitLabel = unitOutside ? fieldRow.add("statictext", undefined, unitText) : null;
        return { row: fieldRow, label: rowLabel, field: numberField, unitLabel: unitLabel };
    }

    /**
     * ラベル文字列のうち一番長いものの幅を測る（statictext の内側の余白を足す）
     * @param {Object} container - 測るのに使うコンテナ（同じフォントのもの）
     * @param {string[]} labelStrings - ラベル文字列
     * @returns {number} ラベルの幅（px）
     */
    function measureLabelWidth(container, labelStrings) {
        var maxWidth = 0;
        for (var i = 0; i < labelStrings.length; i++) {
            var textWidth = container.graphics.measureString(labelStrings[i])[0];
            if (textWidth > maxWidth) maxWidth = textWidth;
        }
        return Math.ceil(maxWidth) + 4;
    }

    /**
     * 右カラム：種別（本文／見出し／メニュー／ボタン）パネルを追加する。2行×2列（本文・見出し／メニュー・ボタン）に並べる。
     * 列ごとのグループに分けて縦をそろえる（排他は bindExclusiveRadios で取る）
     * @param {Object} dialogControls - コントロールの格納先
     * @param {Group} parentColumn - 追加先の列
     * @returns {void}
     */
    function addRolePanel(dialogControls, parentColumn) {
        var rolePanel = parentColumn.add("panel", undefined, getLabel("panel.role"));
        setupPanel(rolePanel, 4);
        rolePanel.orientation = "row";
        rolePanel.alignChildren = ["left", "top"];
        var leftRoleColumn = rolePanel.add("group");
        leftRoleColumn.orientation = "column";
        leftRoleColumn.alignChildren = "left";
        leftRoleColumn.spacing = 4;
        var rightRoleColumn = rolePanel.add("group");
        rightRoleColumn.orientation = "column";
        rightRoleColumn.alignChildren = "left";
        rightRoleColumn.spacing = 4;
        dialogControls.radRoleBody = leftRoleColumn.add("radiobutton", undefined, getLabel("radio.roleBody"));
        dialogControls.radRoleMenu = leftRoleColumn.add("radiobutton", undefined, getLabel("radio.roleMenu"));
        dialogControls.radRoleHeading = rightRoleColumn.add("radiobutton", undefined, getLabel("radio.roleHeading"));
        dialogControls.radRoleButton = rightRoleColumn.add("radiobutton", undefined, getLabel("radio.roleButton"));
        dialogControls.radRoleBody.helpTip = getLabel("tooltip.roleBody");
        dialogControls.radRoleHeading.helpTip = getLabel("tooltip.roleHeading");
        dialogControls.radRoleMenu.helpTip = getLabel("tooltip.roleMenu");
        dialogControls.radRoleButton.helpTip = getLabel("tooltip.roleButton");
        dialogControls.roleRadios = [dialogControls.radRoleBody, dialogControls.radRoleHeading, dialogControls.radRoleMenu, dialogControls.radRoleButton];
    }

    /**
     * 右カラム：行送り（実寸と自動行送り量％）パネルを追加する
     * @param {Object} dialogControls - コントロールの格納先
     * @param {Group} parentColumn - 追加先の列
     * @param {string} leadingUnitLabel - 行送りの単位の表示名
     * @param {string} rulerLabel - 定規の単位の表示名（先頭ベースラインの最小）
     * @returns {void}
     */
    function addLeadingPanel(dialogControls, parentColumn, leadingUnitLabel, rulerLabel) {
        var leadingPanel = parentColumn.add("panel", undefined, getLabel("panel.leading"));
        setupPanel(leadingPanel, 6);
        /* ラベルは一番長い文字列の実測幅にそろえる / Labels share the measured width of the longest one */
        var leadingLabelWidth = measureLabelWidth(leadingPanel, [
            labelText("fieldLabel.leadingEffective"), labelText("fieldLabel.leadingPercent"), labelText("fieldLabel.firstBaselineMin")
        ]);
        /* 実寸・行送り・最小のラベルは右揃え / The Actual, Leading and Min labels are right-aligned */
        var leadingEffectiveRow = addNumberRow(leadingPanel, labelText("fieldLabel.leadingEffective"), leadingLabelWidth, "", SMALL_FIELD_CHARACTERS, leadingUnitLabel);
        leadingEffectiveRow.label.justify = "right";
        dialogControls.etLeadingEffective = leadingEffectiveRow.field;
        var leadingPercentRow = addNumberRow(leadingPanel, labelText("fieldLabel.leadingPercent"), leadingLabelWidth, "", SMALL_FIELD_CHARACTERS, "%");
        leadingPercentRow.label.justify = "right";
        dialogControls.etLeadingPercent = leadingPercentRow.field;
        leadingPanel.helpTip = getLabel("tooltip.leading");
        dialogControls.etLeadingPercent.helpTip = leadingPanel.helpTip;
        dialogControls.etLeadingEffective.helpTip = leadingPanel.helpTip;

        /* 先頭ベースラインの位置と最小 / First baseline and its minimum */
        var firstBaselineGap = leadingPanel.add("group");
        firstBaselineGap.preferredSize.height = ROW_GAP_HEIGHT;
        dialogControls.firstBaselineDropdown = addLabeledDropdown(leadingPanel, "fieldLabel.firstBaseline", FIRST_BASELINE_CHOICES, "tooltip.firstBaseline");
        var firstBaselineMinRow = addNumberRow(leadingPanel, labelText("fieldLabel.firstBaselineMin"), leadingLabelWidth, "0", SMALL_FIELD_CHARACTERS, rulerLabel);
        firstBaselineMinRow.label.justify = "right";
        dialogControls.etFirstBaselineMin = firstBaselineMinRow.field;
        firstBaselineMinRow.label.helpTip = getLabel("tooltip.firstBaseline");
        dialogControls.etFirstBaselineMin.helpTip = firstBaselineMinRow.label.helpTip;
    }

    /**
     * 右カラム：行揃え（アイコンボタン。ラベルはツールチップで見せる）パネルを追加する
     * @param {Object} dialogControls - コントロールの格納先
     * @param {Group} parentColumn - 追加先の列
     * @param {Object} justifyState - 選択中の id と UI 明暗（onDraw から参照）
     * @returns {void}
     */
    function addJustificationPanel(dialogControls, parentColumn, justifyState) {
        var justificationPanel = parentColumn.add("panel", undefined, getLabel("panel.justification"));
        setupPanel(justificationPanel, 4);
        justificationPanel.orientation = "row";
        justificationPanel.alignChildren = ["center", "center"];

        dialogControls.justifyButtons = [];
        for (var i = 0; i < JUSTIFY_OPTIONS.length; i++) {
            var justifyOption = JUSTIFY_OPTIONS[i];
            var justifyButton = addIconButton(justificationPanel, getLabel(justifyOption.labelKey) + " (" + justifyOption.shortcut + ")", justifyOption.icon);
            justifyButton.justifyId = justifyOption.id;
            justifyButton.onDraw = function () {
                drawJustifyIcon(this, this.justifyId === justifyState.activeId, justifyState.isLight);
            };
            dialogControls.justifyButtons.push(justifyButton);
        }
    }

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

    /**
     * 右カラム：インデント（左右と連動）パネルを追加する
     * @param {Object} dialogControls - コントロールの格納先
     * @param {Group} parentColumn - 追加先の列
     * @param {string} rulerLabel - 定規の単位の表示名
     * @returns {void}
     */
    function addIndentPanel(dialogControls, parentColumn, rulerLabel) {
        var indentPanel = parentColumn.add("panel", undefined, getLabel("panel.indent"));
        setupPanel(indentPanel, 6);
        indentPanel.orientation = "row";
        indentPanel.alignChildren = ["left", "top"];
        var indentFieldsColumn = indentPanel.add("group");
        indentFieldsColumn.orientation = "column";
        indentFieldsColumn.alignChildren = "left";
        /* 左・右のラベルは長いほうの幅にそろえて右揃え / The Left and Right labels share the longer width and are right-aligned */
        var indentLabelWidth = measureLabelWidth(indentPanel, [labelText("fieldLabel.indentLeft"), labelText("fieldLabel.indentRight")]);
        var leftIndentRow = addNumberRow(indentFieldsColumn, labelText("fieldLabel.indentLeft"), indentLabelWidth, "0", SMALL_FIELD_CHARACTERS, rulerLabel);
        leftIndentRow.label.justify = "right";
        dialogControls.etLeftIndent = leftIndentRow.field;
        var rightIndentRow = addNumberRow(indentFieldsColumn, labelText("fieldLabel.indentRight"), indentLabelWidth, "0", SMALL_FIELD_CHARACTERS, rulerLabel);
        rightIndentRow.label.justify = "right";
        dialogControls.etRightIndent = rightIndentRow.field;
        /* 連動のリンクアイコンは2つの欄の右、上下の中央に置く。切り替え後の処理は dialogControls.onLinkIndentsToggle に後から入れる
           The link icon sits right of the two fields, vertically centred; the handler is set later on dialogControls.onLinkIndentsToggle */
        dialogControls.linkIndentsToggle = addLinkToggle(indentPanel, true, function () {
            if (dialogControls.onLinkIndentsToggle) { dialogControls.onLinkIndentsToggle(); }
        });
        dialogControls.linkIndentsToggle.alignment = ["left", "center"];
        dialogControls.linkIndentsToggle.helpTip = getLabel("tooltip.linkIndents");
    }

    /**
     * ラベルとドロップダウンを縦に並べて追加する（ドロップダウンはパネル幅いっぱいに広がる）
     * @param {Panel} parentPanel - 追加先のパネル
     * @param {string} labelPath - ラベルのパス
     * @param {Object[]} choices - 選択肢テーブル
     * @param {string} tooltipPath - ツールチップのラベルパス
     * @returns {DropDownList} 追加したドロップダウン
     */
    function addLabeledDropdown(parentPanel, labelPath, choices, tooltipPath) {
        var dropdownLabel = parentPanel.add("statictext", undefined, labelText(labelPath));
        var choiceDropdown = parentPanel.add("dropdownlist", undefined, buildChoiceLabels(choices));
        dropdownLabel.helpTip = getLabel(tooltipPath);
        choiceDropdown.helpTip = dropdownLabel.helpTip;
        return choiceDropdown;
    }

    /**
     * 2カラムの下：カーニングと組版パネルを横幅いっぱいに追加する。1行目に自動カーニング、2行目に禁則と文字組みを並べる
     * @param {Object} dialogControls - コントロールの格納先
     * @param {Window} parentWindow - 追加先のダイアログ
     * @returns {void}
     */
    function addKerningCompositionPanel(dialogControls, parentWindow) {
        var kerningCompositionPanel = parentWindow.add("panel", undefined, getLabel("panel.kerningComposition"));
        setupPanel(kerningCompositionPanel, 4);

        /* 禁則の上に自動カーニング（横並びのラジオ、同じ行グループの中なので排他になる）
           Auto kerning above kinsoku (radios in a row; one group, so they stay exclusive) */
        var kerningRow = kerningCompositionPanel.add("group");
        setupRow(kerningRow, "left", 4);
        var kerningLabel = kerningRow.add("statictext", undefined, labelText("fieldLabel.autoKern"));
        kerningLabel.helpTip = getLabel("tooltip.autoKern");
        dialogControls.kerningRadios = [];
        for (var i = 0; i < KERNING_CHOICES.length; i++) {
            var kerningRadio = kerningRow.add("radiobutton", undefined, getLabel(KERNING_CHOICES[i].labelKey));
            kerningRadio.helpTip = kerningLabel.helpTip;
            dialogControls.kerningRadios.push(kerningRadio);
        }

        var compositionRow = kerningCompositionPanel.add("group");
        setupRow(compositionRow, "left", COLUMN_SPACING);
        dialogControls.kinsokuDropdown = addInlineDropdown(compositionRow, "fieldLabel.kinsoku", KINSOKU_CHOICES, "tooltip.kinsoku");
        selectChoiceByValue(dialogControls.kinsokuDropdown, KINSOKU_CHOICES, "id", DEFAULT_KINSOKU);
        appendCustomMojikumiChoices();
        dialogControls.mojikumiDropdown = addInlineDropdown(compositionRow, "fieldLabel.mojikumi", MOJIKUMI_CHOICES, "tooltip.mojikumi");
        selectChoiceByValue(dialogControls.mojikumiDropdown, MOJIKUMI_CHOICES, "index", DEFAULT_MOJIKUMI_INDEX);
    }

    /**
     * ラベルとドロップダウンを横に並べた1組を追加する
     * @param {Group} parentRow - 追加先の行
     * @param {string} labelPath - ラベルのパス
     * @param {Object[]} choices - 選択肢テーブル
     * @param {string} tooltipPath - ツールチップのラベルパス
     * @returns {DropDownList} 追加したドロップダウン
     */
    function addInlineDropdown(parentRow, labelPath, choices, tooltipPath) {
        var dropdownGroup = parentRow.add("group");
        setupRow(dropdownGroup, "left", 4);
        var dropdownLabel = dropdownGroup.add("statictext", undefined, labelText(labelPath));
        var choiceDropdown = dropdownGroup.add("dropdownlist", undefined, buildChoiceLabels(choices));
        choiceDropdown.preferredSize.width = JP_DROPDOWN_WIDTH;
        dropdownLabel.helpTip = getLabel(tooltipPath);
        choiceDropdown.helpTip = dropdownLabel.helpTip;
        return choiceDropdown;
    }

    /**
     * 左カラム：フォントサイズ（欄と［文字あふれ解消］［枠にフィット］）パネルを追加する
     * @param {Object} dialogControls - コントロールの格納先
     * @param {Group} parentColumn - 追加先の列
     * @param {string} typeUnitLabel - 文字の単位の表示名
     * @returns {void}
     */
    function addFontSizePanel(dialogControls, parentColumn, typeUnitLabel) {
        var fontSizePanel = parentColumn.add("panel", undefined, getLabel("panel.fontSize"));
        setupPanel(fontSizePanel, 6);
        /* パネル名が「フォントサイズ」なので、行のラベルは省く / The panel title already says it, so the row label is dropped */
        var fontSizeRow = fontSizePanel.add("group");
        fontSizeRow.alignment = "left";
        dialogControls.etFontSize = addSteppedEditText(fontSizeRow, "", typeUnitLabel);
        dialogControls.etFontSize.characters = SMALL_FIELD_CHARACTERS;
        /* フォントサイズ欄との間を少し空ける / A little breathing room after the font-size field */
        var fontSizeButtonGap = fontSizePanel.add("group");
        fontSizeButtonGap.preferredSize.height = ROW_GAP_HEIGHT;

        /* 縦並び。ボタンはラベル幅のまま（パネル幅いっぱいに伸ばさない）
           Stacked vertically, each button keeping its label width (not stretched to the panel) */
        var fontSizeButtonRow = fontSizePanel.add("group");
        fontSizeButtonRow.orientation = "column";
        fontSizeButtonRow.alignChildren = ["left", "top"];
        dialogControls.btnShrinkToFit = fontSizeButtonRow.add("button", undefined, getLabel("button.shrinkToFit"));
        dialogControls.btnFitFontSize = fontSizeButtonRow.add("button", undefined, getLabel("button.fitFontSize"));
        dialogControls.btnShrinkToFit.helpTip = getLabel("tooltip.shrinkToFit");
        dialogControls.btnFitFontSize.helpTip = getLabel("tooltip.fitFontSize");
    }

    /**
     * 左カラム：フレームサイズ（幅・1行の文字数・高さ・自動サイズ調整）パネルを追加する
     * @param {Object} dialogControls - コントロールの格納先
     * @param {Group} parentColumn - 追加先の列
     * @param {string} rulerLabel - 定規の単位の表示名
     * @returns {void}
     */
    function addFrameSizePanel(dialogControls, parentColumn, rulerLabel) {
        var frameSizePanel = parentColumn.add("panel", undefined, getLabel("panel.frameSize"));
        setupPanel(frameSizePanel, 6);
        /* 幅・高さのラベルは文字に合わせた幅（長いほうにそろえる）で右揃え
           The width and height labels fit their text (the longer one sets the width) and are right-aligned */
        var frameLabelWidth = measureLabelWidth(frameSizePanel, [labelText("fieldLabel.width"), labelText("fieldLabel.height")]);
        var widthRow = addNumberRow(frameSizePanel, labelText("fieldLabel.width"), frameLabelWidth, "", SIZE_FIELD_CHARACTERS, rulerLabel);
        widthRow.label.justify = "right";
        dialogControls.etWidth = widthRow.field;
        /* 幅の下に字詰め欄（日本語UIのみ）。空きラベルで幅の入力欄と左端をそろえる
           Chars per line goes under the width (Japanese UI only), lined up with the width field via an empty label */
        dialogControls.etCharsPerLine = null;
        dialogControls.charsPerLineRow = null;
        if (SHOW_JA_ONLY_CONTROLS) {
            var charsPerLineRow = addNumberRow(frameSizePanel, "", frameLabelWidth, "", SMALL_FIELD_CHARACTERS, getLabel("fieldLabel.charsPerLine"), true);
            dialogControls.charsPerLineRow = charsPerLineRow.row;
            dialogControls.etCharsPerLine = charsPerLineRow.field;
            charsPerLineRow.unitLabel.helpTip = getLabel("tooltip.charsPerLine");
            dialogControls.etCharsPerLine.helpTip = charsPerLineRow.unitLabel.helpTip;
        }
        var heightRow = addNumberRow(frameSizePanel, labelText("fieldLabel.height"), frameLabelWidth, "", SIZE_FIELD_CHARACTERS, rulerLabel);
        heightRow.label.justify = "right";
        dialogControls.heightRow = heightRow.row;
        dialogControls.etHeight = heightRow.field;
        /* 高さの下に自動サイズ調整（heightRow の外に置く。ONのあいだ heightRow はディムするため）
           Auto-size sits under the height (outside heightRow, which gets dimmed while it is on) */
        var autoSizeGroup = frameSizePanel.add("group");
        autoSizeGroup.margins = [0, 5, 0, 0]; /* 高さ欄との間を空ける / space below the height row */
        dialogControls.chkAutoSize = autoSizeGroup.add("checkbox", undefined, getLabel("checkbox.autoSize"));
        dialogControls.chkAutoSize.helpTip = getLabel("tooltip.autoSize");
    }

    /**
     * 左カラム：オフセット（パネル名で足りるので、チェックボックスのラベルは省く）パネルを追加する
     * @param {Object} dialogControls - コントロールの格納先
     * @param {Group} parentColumn - 追加先の列
     * @param {string} rulerLabel - 定規の単位の表示名
     * @returns {void}
     */
    function addOffsetPanel(dialogControls, parentColumn, rulerLabel) {
        var offsetPanel = parentColumn.add("panel", undefined, getLabel("panel.offset"));
        setupPanel(offsetPanel, 6);
        var spacingRow = offsetPanel.add("group");
        dialogControls.chkSpacing = spacingRow.add("checkbox", undefined, "");
        dialogControls.etSpacing = addSteppedEditText(spacingRow, "0", rulerLabel);
        dialogControls.etSpacing.characters = SMALL_FIELD_CHARACTERS;
        dialogControls.chkSpacing.helpTip = getLabel("tooltip.offset");
        dialogControls.etSpacing.helpTip = dialogControls.chkSpacing.helpTip;
        setSteppedEditTextEnabled(dialogControls.etSpacing, false);
    }

    /**
     * 左カラム：テキストの配置（アイコンボタン。ラベルはツールチップで見せる）パネルを追加する
     * @param {Object} dialogControls - コントロールの格納先
     * @param {Group} parentColumn - 追加先の列
     * @param {Object} alignState - 選択中の id と UI 明暗（onDraw から参照）
     * @returns {void}
     */
    function addTextAlignPanel(dialogControls, parentColumn, alignState) {
        var textAlignPanel = parentColumn.add("panel", undefined, getLabel("panel.textAlign"));
        setupPanel(textAlignPanel, 4);
        textAlignPanel.orientation = "row";
        textAlignPanel.alignChildren = ["center", "center"];
        textAlignPanel.helpTip = getLabel("tooltip.textAlign");

        dialogControls.alignButtons = [];
        for (var i = 0; i < ALIGN_OPTIONS.length; i++) {
            var alignOption = ALIGN_OPTIONS[i];
            var alignButton = addIconButton(textAlignPanel, getLabel(alignOption.labelKey), alignOption.icon);
            alignButton.alignId = alignOption.id;
            alignButton.onDraw = function () {
                drawAlignIcon(this, this.alignId === alignState.activeId, alignState.isLight);
            };
            dialogControls.alignButtons.push(alignButton);
        }
    }

    /**
     * 調整ダイアログを組み立てる（イベントは showAdjustDialog() で付ける）
     * @param {Object} rulerUnit - 定規の単位（getUnitInfo() の結果）
     * @param {Object} textUnit - 文字の単位（getUnitInfo("text/units") の結果）
     * @param {Object} justifyState - 行揃えの選択中 id と UI 明暗
     * @param {Object} alignState - テキストの配置の選択中 id と UI 明暗
     * @returns {Object} ダイアログ本体（window）と各コントロール
     */
    function buildAdjustDialog(rulerUnit, textUnit, justifyState, alignState) {
        var dialogControls = {};
        dialogControls.window = new Window("dialog", getLabel("dialog.title"));
        setupWindow(dialogControls.window);

        /* 2カラムレイアウト（左右カラムは上揃えで横いっぱいに）/ Two-column layout (columns fill width, top-aligned) */
        var columnsGroup = dialogControls.window.add("group");
        columnsGroup.orientation = "row";
        columnsGroup.alignChildren = ["fill", "top"];
        columnsGroup.spacing = COLUMN_SPACING;

        var leftColumn = columnsGroup.add("group");
        leftColumn.orientation = "column";
        leftColumn.alignChildren = "fill";

        var rightColumn = columnsGroup.add("group");
        rightColumn.orientation = "column";
        rightColumn.alignChildren = "fill";

        /* 右カラム：種別・行送り・行揃え・インデント / Right column */
        addRolePanel(dialogControls, rightColumn);
        /* 行送りは文字の単位に従う（級のときは歯）/ Leading follows the type units (H when they are Q) */
        addLeadingPanel(dialogControls, rightColumn, (textUnit.code === 5) ? "H" : textUnit.label, rulerUnit.label);
        addJustificationPanel(dialogControls, rightColumn, justifyState);
        addIndentPanel(dialogControls, rightColumn, rulerUnit.label);

        /* 左カラム：フォントサイズ・フレームサイズ・オフセット・テキストの配置 / Left column */
        addFontSizePanel(dialogControls, leftColumn, textUnit.label);
        addFrameSizePanel(dialogControls, leftColumn, rulerUnit.label);
        addOffsetPanel(dialogControls, leftColumn, rulerUnit.label);
        addTextAlignPanel(dialogControls, leftColumn, alignState);

        /* 2カラムの下：カーニングと組版（日本語UIのみ）/ Below the columns: kerning and composition (Japanese UI only) */
        if (SHOW_JA_ONLY_CONTROLS) { addKerningCompositionPanel(dialogControls, dialogControls.window); }

        /* ボタンエリア：左に［テキストを分離...］、右に［キャンセル］［OK］
           Button area: "Separate text..." on the left, Cancel and OK on the right */
        var buttonRow = addButtonRow(dialogControls.window);
        dialogControls.btnSeparateText = buttonRow.leftGroup.add("button", undefined, getLabel("button.separateText"));
        dialogControls.btnSeparateText.helpTip = getLabel("tooltip.separateText");
        dialogControls.btnCancelAdjust = buttonRow.rightGroup.add("button", undefined, getLabel("button.cancel"), { name: "cancel" });
        dialogControls.btnRun = buttonRow.rightGroup.add("button", undefined, getLabel("button.ok"), { name: "ok" });
        alignRightOnlyButtonRow(buttonRow);

        return dialogControls;
    }

    // ============================================================
    // 調整ダイアログ：エリア内文字の調整 / Adjust dialog: adjusting Area Type
    // ============================================================

    /* 幅・高さの上限（pt）。極端な値で Illustrator が不安定になるのを防ぐ / Upper limit for width and height (pt), keeping Illustrator stable */
    var MAX_FRAME_SIZE_PT = 100000;

    /**
     * 配列やコレクションを、普通の配列に写す
     * @param {Object} itemList - 配列、または length と添字を持つコレクション
     * @returns {Object[]} 写した配列
     */
    function copyItemList(itemList) {
        var copiedItems = [];
        for (var i = 0; i < itemList.length; i++) { copiedItems.push(itemList[i]); }
        return copiedItems;
    }

    /**
     * pt の値を、指定の単位で小数第2位までの数値にする（入力欄の表示用）
     * @param {number} ptValue - pt の値
     * @param {Object} unit - 単位（getUnitInfo() の結果）
     * @returns {number} 指定の単位の値
     */
    function toFieldValue(ptValue, unit) {
        return Math.round(ptToUnit(ptValue, unit) * 100) / 100;
    }

    /**
     * 幅・高さ欄の値を検証して返す（0以下・NaN・極端値を弾いて Illustrator の不安定化を避ける）
     * 不正なときは直前の有効な値に戻す。上限・下限を超えたら丸めて欄も書き換える
     * @param {EditText} sizeField - 幅または高さの欄
     * @param {number|null} lastValidValue - 直前の有効な値（定規の単位）
     * @param {Object} rulerUnit - 定規の単位（getUnitInfo() の結果）
     * @returns {number|null} 有効な値（定規の単位。不正なら null）
     */
    function validateSizeField(sizeField, lastValidValue, rulerUnit) {
        var sizeValue = parseFloat(String(sizeField.text));
        if (isNaN(sizeValue) || !isFinite(sizeValue) || sizeValue <= 0) {
            if (lastValidValue !== null) setFieldNumber(sizeField, lastValidValue);
            return null;
        }
        var maxValue = ptToUnit(MAX_FRAME_SIZE_PT, rulerUnit);
        if (sizeValue > maxValue) {
            sizeValue = maxValue;
            setFieldNumber(sizeField, sizeValue);
        }
        /* 小さすぎる値も事故の元なので下限を設ける / Too small a value is just as risky, so there is a floor too */
        if (sizeValue < 0.01) {
            sizeValue = 0.01;
            setFieldNumber(sizeField, sizeValue);
        }
        return sizeValue;
    }

    /**
     * 調整対象を選択し直し、調整するフレームの一覧を返す
     * 変換ダイアログから受け取った変換結果を確実に対象にする（選択が変わっても崩れないように）。
     * モーダルダイアログ中は selection が変動・取得不能になることがあるため、ここで控えておく
     * The converted frames are pinned as targets, since the selection can shift or become unreadable in a modal dialog
     * @param {TextFrame|null} initialFrame - 値を読み込むフレーム
     * @param {TextFrame[]|null} targetFrames - 変換ダイアログで作ったフレーム
     * @returns {PageItem[]|null} 調整するフレーム（決まらなければ null）
     */
    function collectAdjustTargets(initialFrame, targetFrames) {
        var hasTargetFrames = !!(targetFrames && targetFrames.length);
        if (hasTargetFrames) {
            try { app.activeDocument.selection = targetFrames; } catch (e) { }
        } else if (initialFrame) {
            try { app.activeDocument.selection = [initialFrame]; } catch (e2) { }
        }
        app.redraw();

        if (hasTargetFrames) return targetFrames.slice(0);
        try {
            var currentSelection = app.activeDocument.selection;
            if (currentSelection && currentSelection.length) return copyItemList(currentSelection);
        } catch (e4) { }
        return null;
    }

    /**
     * 調整ダイアログを表示する（プレビューを貼りながら調整し、OK で確定する）
     * @param {Document} doc - 対象ドキュメント
     * @param {TextFrame|null} initialFrame - 値を読み込むフレーム
     * @param {TextFrame[]|null} targetFrames - 変換ダイアログで作ったフレーム（既存のエリア内文字なら null）
     * @param {number|null} initialAlignmentValue - テキストの配置の初期値（null なら上揃えで開く）
     * @returns {void}
     */
    function showAdjustDialog(doc, initialFrame, targetFrames, initialAlignmentValue) {
        var rulerUnit = getUnitInfo("rulerType");
        var textUnit = getUnitInfo("text/units");

        /* 変換したてのフレームかどうか。既存のエリア内文字では、DOM から読み取れない項目
           （テキストの配置・自動サイズ調整）や未設定の項目を、触っていないのに書き換えない
           Whether these frames were just converted. For existing Area Type, settings that cannot be
           read back from the DOM (placement, auto-size) are left alone unless the user touches them */
        var isNewlyConverted = !!(targetFrames && targetFrames.length);

        /* ユーザーが操作した項目 / Which settings the user has touched */
        var userTouched = {
            alignment: isNewlyConverted,
            height: isNewlyConverted,
            kinsoku: isNewlyConverted,
            mojikumi: isNewlyConverted,
            kerning: false,
            firstBaseline: false,
            firstBaselineMin: false
        };

        /* 調整するフレーム（undo 後などは選択から拾い直す）/ Frames to adjust (re-picked from the selection after an undo, etc.) */
        var targetAreaFrames = collectAdjustTargets(initialFrame, targetFrames);

        /* 行揃え・テキストの配置の選択中 id と UI 明暗（onDraw のクロージャから参照）
           Active ids and UI brightness, shared with the onDraw closures */
        var isLightTheme = isLightUI();
        var justifyState = { activeId: "left", isLight: isLightTheme };
        /* ボタン風で変換したときは中央、それ以外は上揃えで開く / Opens centered after a Button-style conversion, otherwise top */
        var alignState = { activeId: getAlignmentId(initialAlignmentValue), isLight: isLightTheme };
        /* 選択中の種別と、それが決めたタブ設定。tabMode が "none" のあいだはタブに触らない
           The active role and the tab setting it chose; tabs are left alone while tabMode is "none" */
        var roleState = { activeId: "", tabMode: "none" };

        var dialogControls = buildAdjustDialog(rulerUnit, textUnit, justifyState, alignState);

        /* 状態 / State */
        var isPreviewActive = false;
        var fontFitMode = "none";
        var currentFontSize = 0;
        var lastValidWidth = null;  /* 定規の単位 / ruler units */
        var lastValidHeight = null; /* 定規の単位 / ruler units */

        /**
         * 現在の選択からエリア内文字だけを拾い直す
         * @returns {void}
         */
        function refreshTargetAreaFrames() {
            /* undo 直後などは選択を読めないことがある / The selection can be unreadable right after an undo */
            try {
                var selectedItems = app.activeDocument.selection;
                var areaFrames = [];
                if (selectedItems && selectedItems.length) {
                    for (var i = 0; i < selectedItems.length; i++) {
                        if (isAreaTextFrame(selectedItems[i])) { areaFrames.push(selectedItems[i]); }
                    }
                }
                targetAreaFrames = areaFrames.length ? areaFrames : null;
            } catch (e) {
                targetAreaFrames = null;
            }
        }

        /**
         * 調整対象を解決する（固定ターゲット優先、無ければ選択）
         * @returns {PageItem[]} 調整するフレーム
         */
        function getTargetAreaFrames() {
            if (!(targetAreaFrames && targetAreaFrames.length)) { refreshTargetAreaFrames(); }
            return (targetAreaFrames && targetAreaFrames.length) ? targetAreaFrames : app.activeDocument.selection;
        }

        /**
         * 幅の欄を検証し、有効なら直前の値として控える
         * @returns {number|null} 有効な幅（定規の単位。不正なら null）
         */
        function validateWidthField() {
            var widthValue = validateSizeField(dialogControls.etWidth, lastValidWidth, rulerUnit);
            if (widthValue !== null) { lastValidWidth = widthValue; }
            return widthValue;
        }

        /**
         * 高さの欄を検証し、有効なら直前の値として控える
         * @returns {number|null} 有効な高さ（定規の単位。不正なら null）
         */
        function validateHeightField() {
            var heightValue = validateSizeField(dialogControls.etHeight, lastValidHeight, rulerUnit);
            if (heightValue !== null) { lastValidHeight = heightValue; }
            return heightValue;
        }

        /**
         * フレームの幅・高さを欄に表示し、直前の有効な値として控える
         * @param {TextFrame} areaFrame - 対象のエリア内文字
         * @returns {void}
         */
        function showFrameSizeInFields(areaFrame) {
            setFieldNumber(dialogControls.etWidth, toFieldValue(areaFrame.textPath.width, rulerUnit));
            setFieldNumber(dialogControls.etHeight, toFieldValue(areaFrame.textPath.height, rulerUnit));
            lastValidWidth = parseFloat(dialogControls.etWidth.text);
            lastValidHeight = parseFloat(dialogControls.etHeight.text);
        }

        /**
         * アイコンボタンを再描画する
         * @param {Button[]} iconButtons - 行揃えまたはテキストの配置のボタン
         * @returns {void}
         */
        function redrawIconButtons(iconButtons) {
            /* 閉じかけのダイアログなどでは再描画できないことがある / Repainting can fail, e.g. while the dialog is closing */
            for (var i = 0; i < iconButtons.length; i++) {
                try { iconButtons[i].notify("onDraw"); } catch (e) { }
            }
            try { dialogControls.window.update(); } catch (e2) { }
        }

        /**
         * メニュー指定を解除し、設定済みのタブも削除する
         * @returns {void}
         */
        function cancelMenuRole() {
            if (roleState.activeId !== "menu") return;
            roleState.activeId = "";
            roleState.tabMode = "clear";
            selectRadio(dialogControls.roleRadios, null);
            updateCharsPerLineEnabled();
        }

        /**
         * 字詰め欄は種別が「本文」のとき（種別を選んでいないときも）だけ使える。見出し・メニュー・ボタンではディム
         * Chars per line is only for Body (or no role); Heading, Menu and Button dim it
         * @returns {void}
         */
        function updateCharsPerLineEnabled() {
            if (!dialogControls.charsPerLineRow) return;
            dialogControls.charsPerLineRow.enabled = (roleState.activeId === "" || roleState.activeId === "body");
        }

        /**
         * 行揃えを選ぶ（メニューの右揃え以外にしたら、メニュー指定を解除する）
         * @param {string} justifyId - 行揃え id
         * @returns {void}
         */
        function setJustification(justifyId) {
            justifyState.activeId = justifyId;
            if (justifyId !== ROLE_PRESETS.menu.justifyId) { cancelMenuRole(); }
            redrawIconButtons(dialogControls.justifyButtons);
        }

        /**
         * 定規の単位の欄を pt にする（数値でなければ 0）
         * @param {EditText} numberField - 対象の欄
         * @returns {number} pt の値
         */
        function fieldToPt(numberField) {
            return unitToPt(parseFloat(numberField.text) || 0, rulerUnit);
        }

        /**
         * 左右インデントとオフセット（間隔）を pt で読む（連動中の右は左と同じ、オフセット OFF なら 0）
         * @returns {{leftIndentPt: number, rightIndentPt: number, spacingPt: number}} インデントと間隔
         */
        function readIndentAndSpacingPt() {
            var leftIndentPt = fieldToPt(dialogControls.etLeftIndent);
            return {
                leftIndentPt: leftIndentPt,
                rightIndentPt: dialogControls.linkIndentsToggle.value ? leftIndentPt : fieldToPt(dialogControls.etRightIndent),
                spacingPt: dialogControls.chkSpacing.value ? fieldToPt(dialogControls.etSpacing) : 0
            };
        }

        /**
         * 幅から差し引く余白（間隔×2＋左右インデント）を返す
         * @returns {number} 余白（pt）
         */
        function getWidthAdjustmentPt() {
            var indentAndSpacing = readIndentAndSpacingPt();
            return 2 * indentAndSpacing.spacingPt + indentAndSpacing.leftIndentPt + indentAndSpacing.rightIndentPt;
        }

        /**
         * 幅とフォントサイズから字詰め欄を更新する
         * @returns {void}
         */
        function updateCharsPerLineField() {
            if (!dialogControls.etCharsPerLine || currentFontSize <= 0) return;
            var widthPt = fieldToPt(dialogControls.etWidth);
            dialogControls.etCharsPerLine.text = Math.round(((widthPt - getWidthAdjustmentPt()) / currentFontSize) * 100) / 100;
        }

        /**
         * 選ばれている自動カーニングの id を返す
         * @returns {string|null} 選択肢の id（未選択なら null）
         */
        function getSelectedKerningId() {
            for (var i = 0; i < dialogControls.kerningRadios.length; i++) {
                if (dialogControls.kerningRadios[i].value) return KERNING_CHOICES[i].id;
            }
            return null;
        }

        /**
         * 自動カーニング・禁則・文字組みの現在値をダイアログに読み込む（自動カーニングは表示だけで、触るまで適用しない）
         * 設定済みならその値を表示して適用対象にする（表示＝実際の設定なので、当ててもフレームは変わらない）。
         * 未設定のときは、変換直後だけ初期値（DEFAULT_KINSOKU / DEFAULT_MOJIKUMI_INDEX）を当て、
         * 既存フレームでは「なし」を表示して勝手に付けない。混在（-2）のときは未選択にして触らない
         * A value that is already set is shown and applied back (a no-op, but it carries over when separating).
         * When nothing is set, the defaults apply to freshly converted frames only; existing frames show "None".
         * @param {TextFrame} sourceFrame - 読み込むフレーム
         * @returns {void}
         */
        function loadCompositionFromFrame(sourceFrame) {
            if (!SHOW_JA_ONLY_CONTROLS) return;
            /* 自動カーニングは表示だけ（触るまで適用しない）/ Auto kerning is only shown; it is applied once touched */
            var frameKerningId = getKerningId(sourceFrame);
            for (var i = 0; i < KERNING_CHOICES.length; i++) {
                dialogControls.kerningRadios[i].value = (KERNING_CHOICES[i].id === frameKerningId);
            }
            var frameKinsoku = getKinsokuId(sourceFrame);
            if (frameKinsoku !== "None") {
                selectChoiceByValue(dialogControls.kinsokuDropdown, KINSOKU_CHOICES, "id", frameKinsoku);
                userTouched.kinsoku = true;
            } else if (!isNewlyConverted) {
                selectChoiceByValue(dialogControls.kinsokuDropdown, KINSOKU_CHOICES, "id", "None");
                userTouched.kinsoku = true;
            }
            var frameMojikumi = getMojikumiIndex(sourceFrame);
            if (frameMojikumi >= 0) {
                selectChoiceByValue(dialogControls.mojikumiDropdown, MOJIKUMI_CHOICES, "index", frameMojikumi);
                userTouched.mojikumi = true;
            } else if (frameMojikumi === -2) {
                dialogControls.mojikumiDropdown.selection = null;
            } else if (!isNewlyConverted) {
                selectChoiceByValue(dialogControls.mojikumiDropdown, MOJIKUMI_CHOICES, "index", -1);
                userTouched.mojikumi = true;
            }
        }

        /**
         * 選択フレームの現在値をダイアログに読み込む
         * @param {TextFrame} sourceFrame - 読み込むフレーム
         * @returns {void}
         */
        function loadValuesFromFrame(sourceFrame) {
            showFrameSizeInFields(sourceFrame);
            currentFontSize = 0;
            try { currentFontSize = sourceFrame.textRange.characterAttributes.size || 0; } catch (e) { }
            if (currentFontSize > 0) { setFieldNumber(dialogControls.etFontSize, toFieldValue(currentFontSize, textUnit)); }
            try {
                var justification = sourceFrame.paragraphs.length > 0
                    ? sourceFrame.paragraphs[0].paragraphAttributes.justification
                    : Justification.LEFT;
                justifyState.activeId = getJustificationId(justification);
            } catch (e) { justifyState.activeId = "left"; }
            try {
                var spacingPt = sourceFrame.spacing || 0;
                setFieldNumber(dialogControls.etSpacing, toFieldValue(spacingPt, rulerUnit));
                dialogControls.chkSpacing.value = (spacingPt !== 0);
                updateSpacingEnabled();
            } catch (e) { }
            try {
                var firstParaAttrs = sourceFrame.paragraphs.length > 0 ? sourceFrame.paragraphs[0].paragraphAttributes : null;
                var leftIndentPt = firstParaAttrs ? (firstParaAttrs.leftIndent || 0) : 0;
                var rightIndentPt = firstParaAttrs ? (firstParaAttrs.rightIndent || 0) : 0;
                setFieldNumber(dialogControls.etLeftIndent, toFieldValue(leftIndentPt, rulerUnit));
                setFieldNumber(dialogControls.etRightIndent, toFieldValue(rightIndentPt, rulerUnit));
                /* 左右が違うテキストは連動を外して開く（右の値を潰さないため）
                   Open with the link off when the two differ, so the right value is not overwritten */
                if (Math.abs(leftIndentPt - rightIndentPt) > 0.01) { setLinkToggleValue(dialogControls.linkIndentsToggle, false); }
            } catch (e) { }
            loadCompositionFromFrame(sourceFrame);
            try {
                selectChoiceByValue(dialogControls.firstBaselineDropdown, FIRST_BASELINE_CHOICES, "value", sourceFrame.firstBaseline);
                setFieldNumber(dialogControls.etFirstBaselineMin, toFieldValue(sourceFrame.firstBaselineMin || 0, rulerUnit));
            } catch (e) { }

            var leadingPercent = getAutoLeadingPercent(sourceFrame);
            setFieldNumber(dialogControls.etLeadingPercent, (leadingPercent > 0) ? Math.round(leadingPercent * 10) / 10 : "");
            updateLeadingEffective();

            updateCharsPerLineField();
        }

        /**
         * ダイアログの入力を1つの設定オブジェクトにまとめる
         * 幅・高さの検証はここで1回だけ行う（不正なら null にして書き込まない）
         * Width and height are validated once here; null means the value is not written back
         * @returns {Object} 調整の設定
         */
        function readAdjustmentSettings() {
            var widthValue = validateWidthField();
            var heightValue = validateHeightField();
            var indentAndSpacing = readIndentAndSpacingPt();

            return {
                shrinkFont: (fontFitMode === "shrink"),
                fitFont: (fontFitMode === "fit"),
                autoSize: dialogControls.chkAutoSize.value,
                tabMode: roleState.tabMode,
                justification: getJustificationValue(justifyState.activeId),
                alignment: userTouched.alignment ? getAlignmentValue(alignState.activeId) : null,
                widthPt: (widthValue !== null) ? unitToPt(widthValue, rulerUnit) : null,
                heightPt: (heightValue !== null && userTouched.height) ? unitToPt(heightValue, rulerUnit) : null,
                leadingPercent: parseFloat(dialogControls.etLeadingPercent.text),
                kerning: (SHOW_JA_ONLY_CONTROLS && userTouched.kerning) ? getSelectedKerningId() : null,
                kinsoku: (SHOW_JA_ONLY_CONTROLS && userTouched.kinsoku && dialogControls.kinsokuDropdown.selection) ? KINSOKU_CHOICES[dialogControls.kinsokuDropdown.selection.index].id : null,
                mojikumiIndex: (SHOW_JA_ONLY_CONTROLS && userTouched.mojikumi && dialogControls.mojikumiDropdown.selection) ? MOJIKUMI_CHOICES[dialogControls.mojikumiDropdown.selection.index].index : -2,
                leftIndentPt: indentAndSpacing.leftIndentPt,
                rightIndentPt: indentAndSpacing.rightIndentPt,
                spacingPt: indentAndSpacing.spacingPt,
                firstBaseline: (userTouched.firstBaseline && dialogControls.firstBaselineDropdown.selection) ? FIRST_BASELINE_CHOICES[dialogControls.firstBaselineDropdown.selection.index].value : null,
                firstBaselineMinPt: userTouched.firstBaselineMin ? fieldToPt(dialogControls.etFirstBaselineMin) : null
            };
        }

        /**
         * エリア内文字のフレームサイズ・行揃え・配置などを適用する
         * @param {TextFrame} areaTextFrame - 対象のエリア内文字
         * @param {Object} adjustSettings - readAdjustmentSettings() の戻り値
         * @param {boolean} forPreview - プレビュー中か
         * @returns {void}
         */
        function adjustAreaTextFrame(areaTextFrame, adjustSettings, forPreview) {
            /* 枠が変形されているなどで大きさを変えられないことがある / The frame size can refuse to change, e.g. on a transformed frame */
            try {
                areaTextFrame.spacing = adjustSettings.spacingPt;
                if (adjustSettings.widthPt !== null) { areaTextFrame.textPath.width = adjustSettings.widthPt; }
                /* 自動サイズ調整ONのあいだは枠が文字に追従するので、高さには触らない
                   While auto-size is on the frame follows the text, so the height is left alone */
                if (adjustSettings.heightPt !== null && !adjustSettings.autoSize) { areaTextFrame.textPath.height = adjustSettings.heightPt; }
            } catch (e) { }
            /* 触った項目だけ書き込む / Only what the user touched is written */
            try {
                if (adjustSettings.firstBaseline !== null) { areaTextFrame.firstBaseline = adjustSettings.firstBaseline; }
                if (adjustSettings.firstBaselineMinPt !== null) { areaTextFrame.firstBaselineMin = adjustSettings.firstBaselineMinPt; }
            } catch (eBaseline) { }

            if (adjustSettings.shrinkFont) { shrinkFontToFit(areaTextFrame); }
            else if (adjustSettings.fitFont) { fitFontSizeToFrame(areaTextFrame); }

            /* プレビュー中は app.doScript 経由の処理を走らせない（不安定化・クラッシュ回避）
               No app.doScript during preview (it destabilizes or crashes Illustrator) */
            if (adjustSettings.autoSize && !forPreview) { enableFrameAutoSize(areaTextFrame); }

            applyParagraphSettings(areaTextFrame, adjustSettings);
            applyAreaTextFrameAlignment(areaTextFrame, adjustSettings.alignment, forPreview);
        }

        /**
         * 対象のエリア内文字すべてに現在の設定を適用する（固定ターゲットを優先して、プレビューが確実に反映されるようにする）
         * @param {boolean} forPreview - プレビュー中か
         * @returns {void}
         */
        function applyAdjustments(forPreview) {
            var adjustSettings = readAdjustmentSettings();

            var savedSelection = copyItemList(app.activeDocument.selection);
            var framesToAdjust = getTargetAreaFrames();

            for (var i = framesToAdjust.length - 1; i >= 0; i--) {
                var areaTextFrame = framesToAdjust[i];
                if (!isAreaTextFrame(areaTextFrame)) continue;
                /* 1フレームで失敗しても残りを処理できるようにする / One failing frame must not stop the rest */
                try { adjustAreaTextFrame(areaTextFrame, adjustSettings, forPreview); } catch (e) { }
            }

            if (savedSelection.length > 0) { app.activeDocument.selection = savedSelection; }
            app.redraw();
        }

        /**
         * 適用中のプレビューを取り消して未適用の状態に戻す
         * @returns {void}
         */
        function revertPreview() {
            if (!isPreviewActive) return;
            /* undo に失敗したときはプレビューが残るので、フラグを倒さず次の機会にやり直す
               A failed undo leaves the preview in place, so the flag stays up for the next attempt */
            try { app.undo(); } catch (e) { return; }
            app.redraw();
            isPreviewActive = false;

            /* undo 後は参照が無効化されるため、対象を取り直す / References go stale after an undo, so re-pick the targets */
            refreshTargetAreaFrames();
        }

        /**
         * プレビューを貼り直す（プレビューは常にON）
         * @returns {void}
         */
        function updatePreview() {
            revertPreview();
            applyAdjustments(true);
            isPreviewActive = true;
        }

        /**
         * 自動サイズ調整ONのあいだは高さ欄を使えなくする（枠が文字に追従して指定できないため）
         * @returns {void}
         */
        function updateHeightEnabled() {
            dialogControls.heightRow.enabled = !dialogControls.chkAutoSize.value;
            redrawSteppersIn(dialogControls.heightRow);
        }

        /**
         * 連動中は右インデント欄を使えなくする（左の値をそのまま使うため）
         * @returns {void}
         */
        function updateRightIndentEnabled() {
            setSteppedEditTextEnabled(dialogControls.etRightIndent, !dialogControls.linkIndentsToggle.value);
        }

        /**
         * オフセット欄の使用可否を更新する
         * @returns {void}
         */
        function updateSpacingEnabled() {
            setSteppedEditTextEnabled(dialogControls.etSpacing, dialogControls.chkSpacing.value);
        }

        /**
         * 実寸の行送り（フォントサイズ×％）の表示を更新する
         * @returns {void}
         */
        function updateLeadingEffective() {
            var fontSize = parseFloat(dialogControls.etFontSize.text);
            var leadingPercent = parseFloat(dialogControls.etLeadingPercent.text);
            setFieldNumber(dialogControls.etLeadingEffective, (isNaN(fontSize) || isNaN(leadingPercent))
                ? "" : Math.round(fontSize * leadingPercent / 100 * 10) / 10);
        }

        /**
         * 先頭ベースラインの最小の変更を反映する
         * @returns {void}
         */
        function onFirstBaselineMinChange() {
            userTouched.firstBaselineMin = true;
            updatePreview();
        }

        /**
         * 行送り％の変更を反映する
         * @returns {void}
         */
        function onLeadingPercentChange() {
            updateLeadingEffective();
            updatePreview();
        }

        /**
         * 実寸の行送りの入力から行送り％を逆算する
         * @returns {void}
         */
        function onLeadingEffectiveChange() {
            var effectiveLeading = parseFloat(dialogControls.etLeadingEffective.text);
            var fontSize = parseFloat(dialogControls.etFontSize.text);
            if (isNaN(effectiveLeading) || isNaN(fontSize) || fontSize <= 0) return;
            setFieldNumber(dialogControls.etLeadingPercent, Math.round((effectiveLeading / fontSize) * 100 * 10) / 10);
            updatePreview();
        }

        /**
         * 対象のエリア内文字ごとにダイナミックアクションを流す
         * アクションは選択に効くので選択を付け替えながら実行し、最後に元の対象へ戻す
         * The action works on the selection, so it is swapped per frame and restored at the end
         * @param {Function} runOnFrame - フレームごとに呼ぶ処理（引数はエリア内文字）
         * @returns {void}
         */
        function runActionOnTargetFrames(runOnFrame) {
            var framesToAdjust = getTargetAreaFrames();
            var restoreSelection = copyItemList(framesToAdjust);

            for (var i = 0; i < framesToAdjust.length; i++) {
                if (isAreaTextFrame(framesToAdjust[i])) { runOnFrame(framesToAdjust[i]); }
            }

            /* 削除済みの参照が混じると選択し直せない / Re-selecting fails when a stale reference is mixed in */
            try { app.activeDocument.selection = restoreSelection; } catch (e) { }
            app.redraw();
        }

        /**
         * 現在のテキストの配置を対象フレームへ本適用する
         * @returns {void}
         */
        function applyTextAlignment() {
            var alignmentValue = getAlignmentValue(alignState.activeId);
            runActionOnTargetFrames(function (areaFrame) {
                applyAreaTextFrameAlignment(areaFrame, alignmentValue, false);
            });
        }

        /**
         * 対象フレームの自動サイズ調整を切り替える
         * @param {boolean} turnOn - ON にするか
         * @returns {void}
         */
        function setAutoSizeOnTargets(turnOn) {
            runActionOnTargetFrames(function (areaFrame) {
                if (turnOn) { enableFrameAutoSize(areaFrame); } else { disableFrameAutoSize(areaFrame); }
            });
        }

        /**
         * フォントサイズ欄の値を対象フレームに適用する
         * プレビュー分を取り消してから本適用する（そうしないと後の undo がサイズ変更を巻き戻す）
         * The preview is reverted first; otherwise a later undo would roll the size change back
         * @returns {void}
         */
        function applyFontSizeFromField() {
            var newSize = unitToPt(parseFloat(dialogControls.etFontSize.text) || 0, textUnit);
            if (newSize <= 0) return;
            revertPreview();
            currentFontSize = newSize;
            var framesToAdjust = getTargetAreaFrames();
            for (var i = 0; i < framesToAdjust.length; i++) {
                if (!isAreaTextFrame(framesToAdjust[i])) continue;
                /* 1フレームで失敗しても残りに適用する / One failing frame must not stop the rest */
                try { framesToAdjust[i].textRange.characterAttributes.size = newSize; } catch (e) { }
            }
            updateCharsPerLineField();
            updateLeadingEffective();
            app.redraw();
            updatePreview();
        }

        /**
         * 幅の変更を検証し、文字数表示とプレビューを更新する
         * @returns {void}
         */
        function onWidthChange() {
            validateWidthField();
            updateCharsPerLineField();
            updatePreview();
        }

        /**
         * 高さの変更を検証してプレビューを更新する（以後、高さを枠へ書き戻す対象にする）
         * @returns {void}
         */
        function onHeightChange() {
            validateHeightField();
            userTouched.height = true;
            updatePreview();
        }

        /**
         * 1行の文字数から幅を逆算する
         * @returns {void}
         */
        function onCharsPerLineChange() {
            if (currentFontSize > 0) {
                var nextWidth = ptToUnit((parseFloat(dialogControls.etCharsPerLine.text) || 0) * currentFontSize + getWidthAdjustmentPt(), rulerUnit);
                if (!isNaN(nextWidth) && isFinite(nextWidth) && nextWidth > 0) {
                    setFieldNumber(dialogControls.etWidth, nextWidth);
                    validateWidthField();
                }
            }
            updatePreview();
        }

        /**
         * インデント・間隔の変更を幅の再計算に回す
         * @returns {void}
         */
        function onIndentOrSpacingChange() {
            if (dialogControls.linkIndentsToggle.value) { dialogControls.etRightIndent.text = dialogControls.etLeftIndent.text; }
            onWidthChange();
        }

        /**
         * 種別プリセットをダイアログに反映して適用する
         * @param {string} roleId - "body" / "heading" / "menu" / "button"
         * @returns {void}
         */
        function applyRolePreset(roleId) {
            var rolePreset = ROLE_PRESETS[roleId];
            if (!rolePreset) return;
            roleState.activeId = roleId;
            roleState.tabMode = rolePreset.tabMode;
            updateCharsPerLineEnabled();
            setFieldNumber(dialogControls.etLeadingPercent, rolePreset.leadingPercent);
            updateLeadingEffective();
            setJustification(rolePreset.justifyId);
            if (SHOW_JA_ONLY_CONTROLS) {
                selectChoiceByValue(dialogControls.kinsokuDropdown, KINSOKU_CHOICES, "id", rolePreset.kinsoku);
                selectChoiceByValue(dialogControls.mojikumiDropdown, MOJIKUMI_CHOICES, "index", rolePreset.mojikumiIndex);
                for (var i = 0; i < KERNING_CHOICES.length; i++) {
                    dialogControls.kerningRadios[i].value = (KERNING_CHOICES[i].id === rolePreset.kerning);
                }
                userTouched.kerning = true;
            }
            alignState.activeId = rolePreset.alignId;
            if (rolePreset.resetInsets) {
                setFieldNumber(dialogControls.etLeftIndent, 0);
                setFieldNumber(dialogControls.etRightIndent, 0);
                dialogControls.chkSpacing.value = false;
                updateSpacingEnabled();
                /* インデント・間隔が変わると幅の検証と文字数表示もやり直す / Indents and spacing feed the width check and chars-per-line */
                validateWidthField();
                updateCharsPerLineField();
            }
            /* 種別はまとめて指定するものなので、関係する項目をすべて適用対象にする / A role sets everything at once, so all of it is applied */
            userTouched.alignment = true;
            userTouched.kinsoku = true;
            userTouched.mojikumi = true;
            redrawIconButtons(dialogControls.alignButtons);

            /* テキストの配置はアクションで適用するため、プレビューを外した状態で流す / Placement runs as an action, so it goes in with the preview off */
            revertPreview();
            applyTextAlignment();
            updatePreview();
        }

        /**
         * 対象フレームの現在の幅・高さを欄に取り込む（自動サイズ調整やフィットで変わるため）
         * @returns {void}
         */
        function refreshFrameSizeFields() {
            var framesToAdjust = getTargetAreaFrames();
            for (var i = 0; i < framesToAdjust.length; i++) {
                if (!isAreaTextFrame(framesToAdjust[i])) continue;
                /* 大きさを読めないときは欄をそのままにする / Leave the fields as they are when the size cannot be read */
                try { showFrameSizeInFields(framesToAdjust[i]); } catch (e) { }
                return;
            }
        }

        /**
         * 対象フレームの現在のフォントサイズを欄に取り込む
         * @returns {void}
         */
        function refreshFontSizeField() {
            var framesToAdjust = getTargetAreaFrames();
            var newSize = 0;
            for (var i = 0; i < framesToAdjust.length; i++) {
                if (isAreaTextFrame(framesToAdjust[i])) {
                    newSize = getRepresentativeFontSize(framesToAdjust[i]);
                    break;
                }
            }
            if (newSize <= 0) return;
            currentFontSize = newSize;
            setFieldNumber(dialogControls.etFontSize, toFieldValue(newSize, textUnit));
            updateCharsPerLineField();
            updateLeadingEffective();
        }

        /**
         * フォントサイズの自動調整を本適用する（プレビュー分は先に取り消す）
         * @param {string} fitMode - "shrink"（文字あふれ解消）/ "fit"（枠にフィット）
         * @returns {void}
         */
        function runFontFit(fitMode) {
            /* 改行があると行数を保ったまま収められず、極端に小さいサイズになるため中止する
               With line breaks the line count cannot be kept, so the size would collapse; stop instead */
            var framesToAdjust = getTargetAreaFrames();
            for (var i = 0; i < framesToAdjust.length; i++) {
                if (isAreaTextFrame(framesToAdjust[i]) && hasLineBreak(framesToAdjust[i])) {
                    alert(getLabel("alert.lineBreakNotSupported"));
                    return;
                }
            }
            revertPreview();

            /* 自動サイズ調整がONだと枠が文字に追従してあふれないため、いったんOFFにしてから実行する。
               ONへ戻すのは applyAdjustments 内（adjustSettings.autoSize）。新しい文字サイズで枠が引き直される。
               With auto-size on the frame follows the text and never oversets, so it is switched off first.
               applyAdjustments turns it back on (adjustSettings.autoSize), redrawing the frame around the new size. */
            if (dialogControls.chkAutoSize.value) { setAutoSizeOnTargets(false); }

            fontFitMode = fitMode;
            applyAdjustments(false);
            fontFitMode = "none";

            /* 縮小・拡大した結果をダイアログにも戻す / Reflect the new size back into the dialog */
            refreshFontSizeField();
            refreshFrameSizeFields();
        }

        /**
         * ［テキストを分離...］：いま見えている調整を本適用してから、分離ダイアログを開く
         * 囲み罫はフレームの現在の大きさから作るため、プレビューを外して確定させておく
         * The rectangle is built from the frame's current size, so the preview is committed first
         * @returns {void}
         */
        function separateTargetFrames() {
            revertPreview();
            applyAdjustments(false);

            /* 選択中のエリア内文字をまとめて渡す（ロック・非表示のものは外す）
               Hand over every selected Area Type frame at once, minus the locked and hidden ones */
            var currentTargets = getTargetAreaFrames();
            var framesToSeparate = [];
            for (var i = 0; i < currentTargets.length; i++) {
                if (isSeparableAreaTextFrame(currentTargets[i])) { framesToSeparate.push(currentTargets[i]); }
            }
            if (!framesToSeparate.length) {
                alert(getLabel("alert.separateFailed"));
                updatePreview();
                return;
            }

            if (showSeparateTextDialog(doc, framesToSeparate, readAdjustmentSettings())) {
                /* 分離するとエリア内文字が無くなるので、調整ダイアログも閉じる / Separating removes the Area Type, so the adjust dialog closes too */
                dialogControls.window.close(1);
            } else {
                /* 分離しなかったときはプレビューを貼り直して調整を続ける / Nothing separated: re-apply the preview and keep adjusting */
                updatePreview();
            }
        }

        /**
         * 数値欄の確定（onChange）とステップボタン・↑↓キーに同じ処理を付ける
         * @param {EditText} numberField - addSteppedEditText() で作った数値欄
         * @param {Function} changeHandler - 値が変わったときの処理
         * @returns {void}
         */
        function bindNumberField(numberField, changeHandler) {
            numberField.onChange = changeHandler;
            setFieldStepCallback(numberField, changeHandler);
        }

        /**
         * 種別・行揃え・垂直方向の配置のボタンと、行揃えのショートカットキーにイベントを付ける
         * @returns {void}
         */
        function bindPresetAndIconEvents() {
            bindExclusiveRadios(dialogControls.roleRadios, function (clickedRadio) {
                if (clickedRadio === dialogControls.radRoleBody) { applyRolePreset("body"); }
                else if (clickedRadio === dialogControls.radRoleHeading) { applyRolePreset("heading"); }
                else if (clickedRadio === dialogControls.radRoleMenu) { applyRolePreset("menu"); }
                else { applyRolePreset("button"); }
            });
            for (var buttonIndex = 0; buttonIndex < dialogControls.justifyButtons.length; buttonIndex++) {
                dialogControls.justifyButtons[buttonIndex].onClick = function () {
                    setJustification(this.justifyId);
                    updatePreview();
                };
            }
            for (var alignButtonIndex = 0; alignButtonIndex < dialogControls.alignButtons.length; alignButtonIndex++) {
                dialogControls.alignButtons[alignButtonIndex].onClick = function () {
                    alignState.activeId = this.alignId;
                    userTouched.alignment = true;
                    redrawIconButtons(dialogControls.alignButtons);
                    /* プレビューを外してから本適用し、あらためてプレビューを貼り直す / Commit with the preview off, then re-apply the preview */
                    revertPreview();
                    applyTextAlignment();
                    updatePreview();
                };
            }
            /* L/C/R/J/F キーで行揃えのボタンを押す / L/C/R/J/F press the justification buttons */
            var justifyShortcutMap = {};
            for (var shortcutIndex = 0; shortcutIndex < JUSTIFY_OPTIONS.length; shortcutIndex++) {
                justifyShortcutMap[JUSTIFY_OPTIONS[shortcutIndex].shortcut] = dialogControls.justifyButtons[shortcutIndex];
            }
            addKeyShortcuts(dialogControls.window, justifyShortcutMap, {
                numericFields: [
                    dialogControls.etLeadingEffective, dialogControls.etLeadingPercent,
                    dialogControls.etLeftIndent, dialogControls.etRightIndent,
                    dialogControls.etFontSize, dialogControls.etWidth,
                    dialogControls.etHeight, dialogControls.etSpacing, dialogControls.etFirstBaselineMin
                ].concat(dialogControls.etCharsPerLine ? [dialogControls.etCharsPerLine] : [])
            });
        }

        /**
         * 自動カーニング・禁則・文字組み・先頭ベースラインの位置にイベントを付ける
         * @returns {void}
         */
        function bindCompositionEvents() {
            if (SHOW_JA_ONLY_CONTROLS) {
                for (var kerningIndex = 0; kerningIndex < dialogControls.kerningRadios.length; kerningIndex++) {
                    dialogControls.kerningRadios[kerningIndex].onClick = function () {
                        userTouched.kerning = true;
                        updatePreview();
                    };
                }
                dialogControls.kinsokuDropdown.onChange = function () {
                    userTouched.kinsoku = true;
                    updatePreview();
                };
                dialogControls.mojikumiDropdown.onChange = function () {
                    userTouched.mojikumi = true;
                    updatePreview();
                };
            }
            dialogControls.firstBaselineDropdown.onChange = function () {
                userTouched.firstBaseline = true;
                updatePreview();
            };
        }

        /**
         * 自動サイズ調整・オフセット・インデントの連動の切り替えにイベントを付ける
         * @returns {void}
         */
        function bindToggleEvents() {
            dialogControls.chkAutoSize.onClick = function () {
                updateHeightEnabled();
                /* プレビューを外してから ON/OFF を本適用し、あらためてプレビューを貼り直す / Commit ON/OFF with the preview off, then re-apply it */
                revertPreview();
                setAutoSizeOnTargets(dialogControls.chkAutoSize.value);
                /* 枠の高さが変わるので、欄の値も追従させる（古い値でプレビューが枠を戻さないように）
                   The frame height changes, so the fields follow (the preview must not push the old size back) */
                refreshFrameSizeFields();
                updatePreview();
            };
            dialogControls.chkSpacing.onClick = function () {
                if (dialogControls.chkSpacing.value) { setFieldNumber(dialogControls.etSpacing, 1); }
                updateSpacingEnabled();
                onIndentOrSpacingChange();
            };
            dialogControls.onLinkIndentsToggle = function () {
                /* 連動中は右を左に追従させるので、右の欄は触れないようにする / While linked the right follows the left, so its field is locked */
                if (dialogControls.linkIndentsToggle.value) { dialogControls.etRightIndent.text = dialogControls.etLeftIndent.text; }
                updateRightIndentEnabled();
                onIndentOrSpacingChange();
            };
        }

        /**
         * 数値欄にイベントを付ける
         * @returns {void}
         */
        function bindNumberFieldEvents() {
            bindNumberField(dialogControls.etFontSize, applyFontSizeFromField);
            bindNumberField(dialogControls.etLeadingPercent, onLeadingPercentChange);
            bindNumberField(dialogControls.etLeadingEffective, onLeadingEffectiveChange);
            bindNumberField(dialogControls.etSpacing, onIndentOrSpacingChange);
            bindNumberField(dialogControls.etFirstBaselineMin, onFirstBaselineMinChange);
            bindNumberField(dialogControls.etWidth, onWidthChange);
            bindNumberField(dialogControls.etHeight, onHeightChange);
            bindNumberField(dialogControls.etLeftIndent, onIndentOrSpacingChange);
            bindNumberField(dialogControls.etRightIndent, onIndentOrSpacingChange);
            if (dialogControls.etCharsPerLine) { bindNumberField(dialogControls.etCharsPerLine, onCharsPerLineChange); }
        }

        /**
         * フォントサイズ調整・テキストを分離・OK・キャンセルのボタンにイベントを付ける
         * @returns {void}
         */
        function bindButtonEvents() {
            dialogControls.btnShrinkToFit.onClick = function () { runFontFit("shrink"); };
            dialogControls.btnFitFontSize.onClick = function () { runFontFit("fit"); };
            dialogControls.btnSeparateText.onClick = separateTargetFrames;
            dialogControls.btnRun.onClick = function () {
                revertPreview();
                applyAdjustments(false);
                dialogControls.window.close(1);
            };
            dialogControls.btnCancelAdjust.onClick = function () {
                revertPreview();
                dialogControls.window.close(0);
            };
        }

        /**
         * 各コントロールにイベントを付ける
         * @returns {void}
         */
        function bindAdjustDialogEvents() {
            bindPresetAndIconEvents();
            bindCompositionEvents();
            bindToggleEvents();
            bindNumberFieldEvents();
            bindButtonEvents();
        }

        bindAdjustDialogEvents();

        /* 初期値の読み込み / Load the initial values */
        if (initialFrame) { loadValuesFromFrame(initialFrame); }

        updateSpacingEnabled();
        updateHeightEnabled();
        updateRightIndentEnabled();

        /* 調整ダイアログを開いた時点からプレビューを反映する / The preview is on from the moment the dialog opens */
        updatePreview();

        /* ［文字あふれ解消］［枠にフィット］だけ、高さを4px詰めて小ぶりにする
           Make the two font-fit buttons a little shorter (4px off the height) */
        /* フッターは layout の前に足す（後だと場所が無く表示されない） / Add the footer before layout, or it has no room and does not show */
        addVersionFooter(dialogControls.window);
        dialogControls.window.layout.layout(true);
        trimButtonHeight(dialogControls.btnShrinkToFit, 4);
        trimButtonHeight(dialogControls.btnFitFontSize, 4);

        prepareDialogWindow(dialogControls.window, SCRIPT_NAME);
        dialogControls.window.show();
    }

    // ============================================================
    // エントリポイント / Entry point
    //   ダイナミックアクションを読み込み、終了時に必ずアンロードする
    //   Load dynamic actions and always unload them on exit
    // ============================================================
    if (app.documents.length === 0) {
        alert(getLabel("alert.noDocument"));
        return;
    }

    var doc = app.activeDocument;
    var docSelection = doc.selection;

    if (!docSelection || docSelection.length === 0) {
        alert(getLabel("alert.selectText"));
        return;
    }

    if (!loadDynamicActions()) {
        alert(getLabel("alert.actionFailed"));
        return;
    }
    try {
        var selectionKinds = detectSelectionKinds(docSelection);

        if (selectionKinds.hasPointText || selectionKinds.hasPath) {
            /* ポイント文字 または 図形 → 変換ダイアログ / Point text or shape → convert dialog */
            showConvertDialog(doc, docSelection);
        } else if (selectionKinds.hasAreaText) {
            /* エリア内文字のみ → 調整ダイアログ / Area text only → adjust dialog */
            var firstAreaFrame = null;
            for (var i = 0; i < docSelection.length; i++) {
                if (isAreaTextFrame(docSelection[i])) {
                    firstAreaFrame = docSelection[i];
                    break;
                }
            }
            showAdjustDialog(doc, firstAreaFrame, null, null);
        } else {
            alert(getLabel("alert.selectText"));
        }
    } finally {
        unloadDynamicActions();
    }

})();
