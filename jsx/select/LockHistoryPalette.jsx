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
Script-ID=com.swwwitch.illustrator.LockHistoryPalette
Meta-Default-language=ja
Name=ロックしたオブジェクトを履歴に残して戻す
Name[en]=Keep a history of what you locked and bring it back
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.0.14
Release-Date=2026-09-23
Tags=selection,選択
X-com.swwwitch-Script-Name=LockHistoryPalette
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/LockHistoryPalette.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/LockHistoryPalette.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n577d8a654ec1
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/select/LockHistoryPalette.jsx
Description-BEGIN
[ja]
パレットの［ロック］でオブジェクトをロックすると、そのまとまりを履歴に1件として記録し、
あとからその単位だけ解除できます。記録は各オブジェクトのタグに書き込まれ、ドキュメントに保存されます。
[en]
Locking objects with the palette's Lock button records that batch as one history entry, so you can
release just that batch later. The record is written into each object's tag and stored in the document.
Description-END
SCRIPTMETA-END
*/

/*

### 注意

Illustrator にはロック操作を通知する仕組みが無いため、ロックそのものをパレットで行います。
command＋2 でロックしたぶんは記録されません。

### Notes

Illustrator never notifies a script that something was locked, so the locking happens in the
palette. Objects locked with command+2 are not recorded.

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
    "Version": "1.0.14",
    "Name": "ロックしたオブジェクトを履歴に残して戻す",
    "X-com.swwwitch-Script-Name": "LockHistoryPalette",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/LockHistoryPalette.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/LockHistoryPalette.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n577d8a654ec1",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/select/LockHistoryPalette.jsx"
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

(function () {
    if (!IS_TARGET_APP) return;

    // =========================================
    // ユーザー設定 / User Settings
    // =========================================

    /* 常駐エンジンにパレットを保持するキー（GC とパレットの二重起動を防ぐ）
       / Key that keeps the palette in the resident engine (avoids GC and duplicate palettes) */
    var PALETTE_GLOBAL_KEY = "__LockHistoryPaletteWindow";

    /* 履歴の番号を書き込むタグの名前。ドキュメントに保存されるので、ファイルを開き直しても復元できる
       値を変えると既存のドキュメントに残った記録が読めなくなるので、むやみに変えない
       / Name of the tag holding the entry number; stored in the document, so it survives reopening.
         Changing the value orphans the records already written into documents */
    var HISTORY_TAG_NAME = "LockHistoryPalette";

    /* 一覧で選んだときに描く枠（赤・塗りなし・線 10 pt・不透明度 50%）
       / Frame drawn when an entry is selected: red, no fill, 10 pt stroke, 50% opacity */
    var FRAME_RGB          = [255, 0, 0];      /* RGB ドキュメントの線の色 / Stroke color in RGB documents */
    var FRAME_CMYK         = [0, 100, 100, 0]; /* CMYK ドキュメントの線の色 / Stroke color in CMYK documents */
    var FRAME_STROKE_WIDTH = 10;               /* 線幅（pt） / Stroke width (pt) */
    var FRAME_OPACITY      = 50;               /* 不透明度（%） / Opacity (%) */
    var FRAME_LAYER_NAME   = "LockHistoryPalette Preview"; /* 枠を描く一時レイヤー名 / Temporary frame layer name */

    /* メインエンジンの $.global に、枠を描いたドキュメントと履歴の番号を控えるキー（ドキュメントを切り替えたあとも、描いたドキュメントから消すため）
       / Key on the main engine's $.global that remembers which document and entry the frame was drawn for,
         so it is removed from that document even after a switch */
    var FRAME_RECORD_GLOBAL_KEY = "__LockHistoryPaletteFrame";

    /* BridgeTalk の返信を区切る文字。改行やタブは転送時にリテラルの "\n" / "\t" に化けるため、
       印字できる文字を使う / Replies use printable separators: newlines and tabs arrive as literal
       two-character escapes after BridgeTalk's transport */
    var REPLY_RECORD_SEPARATOR = ";";
    var REPLY_FIELD_SEPARATOR  = "|";

    /* ［ロック］のショートカット（option＋L）。macOS では option を押すと keyName に
       合成文字が入ることがあるため、"L" と option＋L が生む "¬" の両方を受ける
       / Shortcut for Lock (option+L); macOS may report the composed character, so accept both */
    var LOCK_SHORTCUT_KEYS = { "L": true, "¬": true };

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

    /* パレット内の行間（詰めて並べる）/ Palette spacing, kept tight */
    var PALETTE_SPACING = 6;

    /* 履歴一覧の表示サイズ。パレットの幅はここで決まる
       / Preferred size of the entry list; it sets the palette width */
    var ENTRY_LIST_SIZE = [280, 200];

    /* 一覧の上下に足す余白 / Extra space above and below the list */
    var ENTRY_LIST_VERTICAL_MARGIN = 5;

    /* 最下部のステータス行の上に足す余白 / Extra space above the status line at the bottom */
    var STATUS_TOP_MARGIN = 5;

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

    var LABELS = {
        dialog: {
            title: { ja: "ロックの履歴と管理", en: "Lock History and Management" }
        },
        button: {
            lockSelection: { ja: "ロック", en: "Lock" },
            unlockEntry: { ja: "ロック解除", en: "Unlock" },
            unlockAll: { ja: "すべてロック解除", en: "Unlock All" },
            forgetEntry: { ja: "リストから外す", en: "Remove from List" },
            forgetAll: { ja: "すべてリストから外す", en: "Remove All from List" }
        },
        tooltip: {
            lockSelection: {
                ja: "選択中のオブジェクトを履歴に1件として記録してからロックします（option＋L）。記録はドキュメントに保存されます",
                en: "Records the selected objects as one history entry, then locks them (option+L); the record is stored in the document"
            },
            entryList: {
                ja: "選ぶと、その履歴のオブジェクト全体を囲む赤い枠がドキュメント上に表示されます",
                en: "Selecting an entry draws a red frame around the whole extent of its objects"
            },
            unlockEntry: {
                ja: "選んだ履歴のオブジェクトのロックを解除し、記録を削除します",
                en: "Unlocks the objects of the selected entry and deletes its record"
            },
            unlockAll: {
                ja: "履歴にあるすべてのオブジェクトのロックを解除し、記録を削除します。option（Alt）キーを押しながらクリックすると、履歴にないものも含めてすべてのロックを解除します",
                en: "Unlocks the objects of every entry and deletes all records. Option-click (Alt-click) unlocks everything in the document, including objects not in the history"
            },
            forgetEntry: {
                ja: "ロックはそのままに、選んだ履歴の記録だけを削除します",
                en: "Deletes the selected entry's record but leaves the objects locked"
            },
            forgetAll: {
                ja: "ロックはそのままに、履歴にあるすべての記録を削除します",
                en: "Deletes every record in the history but leaves the objects locked"
            }
        },
        listItem: {
            entry: { ja: "#{id}（{count}個 / {type}）", en: "#{id} ({count} items / {type})" }
        },
        status: {
            summary: { ja: "{units}件 ／ {items}個", en: "{units} entries / {items} items" },
            working: { ja: "処理中...", en: "Working..." }
        },
        /* PageItem.typename の表示名。ここに無い型名はそのまま出す
           / Display names for PageItem.typename; anything missing is shown as-is */
        itemType: {
            PathItem: { ja: "パス", en: "Path" },
            CompoundPathItem: { ja: "複合パス", en: "Compound Path" },
            TextFrame: { ja: "テキスト", en: "Text" },
            GroupItem: { ja: "グループ", en: "Group" },
            PlacedItem: { ja: "配置画像", en: "Placed Image" },
            RasterItem: { ja: "画像", en: "Image" },
            SymbolItem: { ja: "シンボル", en: "Symbol" },
            MeshItem: { ja: "メッシュ", en: "Mesh" },
            PluginItem: { ja: "プラグインオブジェクト", en: "Plug-in Object" },
            GraphItem: { ja: "グラフ", en: "Graph" },
            LegacyTextItem: { ja: "旧バージョンのテキスト", en: "Legacy Text" },
            NonNativeItem: { ja: "非ネイティブアート", en: "Non-native Art" }
        },
        alert: {
            noDocument: { ja: "ドキュメントを開いてから実行してください。", en: "Open a document first." },
            noSelection: { ja: "ロックするオブジェクトを選択してください。", en: "Select the objects you want to lock." },
            entryGone: { ja: "この記録のオブジェクトが見つかりません。", en: "The objects of this record could not be found." },
            staleReloaded: {
                ja: "ドキュメントが変更されていたため、一覧を読み込み直しました。もう一度操作してください。",
                en: "The document had changed, so the list was reloaded. Please try again."
            },
            remoteFailed: {
                ja: "Illustrator 側の処理に失敗しました：{message}",
                en: "The operation failed inside Illustrator: {message}"
            }
        }
    };

    /**
     * DOM の型名を表示用の名前にする
     * @param {string} typeName - PageItem.typename の値
     * @returns {string} 表示用の名前（対応が無ければ型名をそのまま返す）
     */
    function localizedTypeName(typeName) {
        return LABELS.itemType.hasOwnProperty(typeName) ? getLabel("itemType." + typeName) : typeName;
    }

    // =========================================
    // メインエンジンへ渡す処理 / Code delegated to the main engine
    // =========================================

    /*
       常駐パレットのエンジンからは app.activeDocument を取得できないため、DOM を触る処理は
       すべて文字列として組み立て、BridgeTalk でメインエンジンへ渡して実行する。
       ここは向こう側で eval されるコードなので JSDoc は付けない（toString の出力が壊れるのと同じ理由）。

       The palette's engine cannot reach app.activeDocument, so every DOM operation is built as
       source text and executed in the main engine through BridgeTalk. No JSDoc in here: this is
       code that gets evaluated on the other side.

       戻り値の書式 / Reply format:
         "OK|ドキュメントの目印;番号|個数|型名|履歴の目印;..."、"ERROR|コード" または "STALE"
         改行とタブは BridgeTalk の転送で化けるので使わない
         / Newlines and tabs do not survive BridgeTalk's transport, so they are never used

       一覧を読んだドキュメントと履歴の目印を、操作のたびに送り返す。向こう側で今のドキュメントと
       照らし合わせ、合わなければ何も変えずに "STALE" を返す（別のドキュメントの同じ番号を操作しない）
       / Every action sends back the document key and entry signature the list was read with. The other
         side checks them against the current document and returns "STALE" without changing anything
         when they differ, so the same-numbered entry of another document is never touched

       ここで足した・書き換えた関数は、説明を文字列の外（配列の要素の間）に書き、送るコードに // を入れない
       / Functions added or edited here keep their comments outside the strings, so no // is sent
    */

    /* パレット側の設定を向こう側へ渡す / Hand the palette's settings to the other side */
    var REMOTE_CONSTANTS = [
        'var LUP_TAG_NAME = "' + HISTORY_TAG_NAME + '";',
        'var LUP_FRAME_LAYER = "' + FRAME_LAYER_NAME + '";',
        'var LUP_FRAME_RGB = [' + FRAME_RGB.join(", ") + '];',
        'var LUP_FRAME_CMYK = [' + FRAME_CMYK.join(", ") + '];',
        'var LUP_FRAME_STROKE = ' + FRAME_STROKE_WIDTH + ';',
        'var LUP_FRAME_OPACITY = ' + FRAME_OPACITY + ';',
        'var LUP_FRAME_RECORD_KEY = "' + FRAME_RECORD_GLOBAL_KEY + '";',
        'var LUP_RECORD_SEP = "' + REPLY_RECORD_SEPARATOR + '";',
        'var LUP_FIELD_SEP = "' + REPLY_FIELD_SEPARATOR + '";'
    ];

    /* タグの読み書きと、履歴のまとまりを1回の走査で集める処理
       / Reading and writing tags, and collecting the whole history in a single pass */
    var REMOTE_TAG_HELPERS = [
        '// アイテムに付いた履歴のタグを名前で探す（tags["名前"] は無いと例外になる）',
        'function lupFindTag(item) {',
        '    var itemTags = item.tags;',
        '    for (var i = 0; i < itemTags.length; i++) {',
        '        if (itemTags[i].name === LUP_TAG_NAME) return itemTags[i];',
        '    }',
        '    return null;',
        '}',
        '',
        '// タグはロック中のアイテムには付けられないので、呼ぶ側で解除しておく。外せなかったアイテムを返す',
        'function lupRemoveTags(items) {',
        '    var keptItems = [];',
        '    for (var i = 0; i < items.length; i++) {',
        '        var historyTag = lupFindTag(items[i]);',
        '        if (!historyTag) continue;',
        '        // ロックされたレイヤーにあると解除できず、タグも外せない。記録は残して次へ進む',
        '        try { historyTag.remove(); } catch (e) { keptItems.push(items[i]); }',
        '    }',
        '    return keptItems;',
        '}',
        '',
        '// タグの付いたアイテムを1回の走査で集める。番号順の一覧・番号ごとのアイテム・先頭の型名・最大の番号を返す',
        '// pageItems はグループの中身も平坦に返るので、入れ子をたどる必要はない',
        'function lupCollectEntries(doc) {',
        '    var itemsById = {}, typeById = {}, sortKeys = [], maxId = 0;',
        '    var allItems = doc.pageItems;',
        '    for (var i = 0; i < allItems.length; i++) {',
        '        var historyTag = lupFindTag(allItems[i]);',
        '        if (!historyTag) continue;',
        '        var entryId = Number(historyTag.value);',
        '        var entryKey = "entry" + entryId;',
        '        if (!itemsById[entryKey]) {',
        '            itemsById[entryKey] = [];',
        '            typeById[entryKey] = allItems[i].typename;',
        '            // 比較関数つきの sort() は並びが狂うので、0埋めした文字列を引数なしで並べる',
        '            sortKeys.push(("0000000000" + entryId).slice(-10));',
        '            if (entryId > maxId) maxId = entryId;',
        '        }',
        '        itemsById[entryKey].push(allItems[i]);',
        '    }',
        '    sortKeys.sort();',
        '    var entryIds = [];',
        '    for (var k = 0; k < sortKeys.length; k++) entryIds.push(Number(sortKeys[k]));',
        '    return { ids: entryIds, itemsById: itemsById, typeById: typeById, maxId: maxId };',
        '}',
        '',
        '// 番号のアイテムを差し替える。空にした番号は返信に出ない（ids はそのまま）',
        'function lupSetEntryItems(collected, entryId, items) {',
        '    var entryKey = "entry" + entryId;',
        '    if (!items.length) { delete collected.itemsById[entryKey]; return; }',
        '    collected.itemsById[entryKey] = items;',
        '    collected.typeById[entryKey] = items[0].typename;',
        '}',
        '',
        '// 別の番号へ付け替えるアイテムを、元の番号から外す',
        'function lupDropItem(collected, entryId, item) {',
        '    var entryItems = collected.itemsById["entry" + entryId];',
        '    if (!entryItems) return;',
        '    var remainingItems = [];',
        '    for (var i = 0; i < entryItems.length; i++) {',
        '        if (entryItems[i] !== item) remainingItems.push(entryItems[i]);',
        '    }',
        '    lupSetEntryItems(collected, entryId, remainingItems);',
        '}'
    ];

    /* ロック状態の読み書き / Reading and writing the lock state */
    var REMOTE_LOCK_HELPERS = [
        '// 戻すために、いまのロック状態を控える',
        'function lupLockStates(items) {',
        '    var lockStates = [];',
        '    for (var i = 0; i < items.length; i++) lockStates.push(items[i].locked);',
        '    return lockStates;',
        '}',
        '',
        '// lockState は真偽値か、lupLockStates() が返した配列',
        'function lupSetLocked(items, lockState) {',
        '    var perItem = (lockState instanceof Array);',
        '    for (var i = 0; i < items.length; i++) {',
        '        // レイヤーごとロックされていると代入が通らない',
        '        try { items[i].locked = perItem ? lockState[i] : lockState; } catch (e) {}',
        '    }',
        '}'
    ];

    /* 位置を示す赤い枠 / The red frame that marks a location */
    var REMOTE_FRAME_HELPERS = [
        /* 1つのドキュメントから枠のレイヤーを名前で掃く（前回のパレットが残したものも拾える）。
           枠のレイヤーはロックしてあるので、外してから消す。すべて消せたら true
           / Sweep frame layers from one document by name, leftovers from earlier palettes included.
             The layer is locked, so unlock it before removing. Returns true when every one was removed */
        'function lupClearFrame(doc) {',
        '    var isAllRemoved = true;',
        '    var documentLayers = doc.layers;',
        '    for (var i = documentLayers.length - 1; i >= 0; i--) {',
        '        if (documentLayers[i].name !== LUP_FRAME_LAYER) continue;',
        '        try { documentLayers[i].locked = false; documentLayers[i].remove(); } catch (e) { isAllRemoved = false; }',
        '    }',
        '    return isAllRemoved;',
        '}',
        '',
        /* 閉じたドキュメントの参照は、プロパティを読むと例外になる / A reference to a closed document throws on any property read */
        'function lupIsAlive(target) {',
        '    try { return !!target.typename; } catch (e) { return false; }',
        '}',
        '',
        /* 枠を消す。描いたドキュメント（$.global の控え）と、アクティブなドキュメントの両方から消す。
           アクティブでないドキュメントから消せなかったときは控えを残し、次に消すときにもう一度試す
           / Remove the frame from the document it was drawn in (remembered on $.global) and from the active one.
             When the inactive document refuses, keep the record and try again next time */
        'function lupClearFrames(activeDoc) {',
        '    var frameRecord = $.global[LUP_FRAME_RECORD_KEY];',
        '    if (frameRecord && frameRecord.doc !== activeDoc) {',
        '        var isCleared = false;',
        '        try { isCleared = lupClearFrame(frameRecord.doc); } catch (e) { isCleared = !lupIsAlive(frameRecord.doc); }',
        '        if (isCleared) $.global[LUP_FRAME_RECORD_KEY] = null;',
        '    } else if (frameRecord) {',
        '        $.global[LUP_FRAME_RECORD_KEY] = null;',
        '    }',
        '    if (activeDoc) lupClearFrame(activeDoc);',
        '}',
        '',
        /* パレットを閉じたときに送られる片づけ。一覧は読まない
           / Cleanup sent when the palette closes; the list is not read */
        'function lupCloseCleanup() {',
        '    var activeDoc = (app.documents.length > 0) ? app.activeDocument : null;',
        '    lupClearFrames(activeDoc);',
        '    app.redraw();',
        '}',
        '',
        'function lupFrameColor(doc) {',
        '    if (doc.documentColorSpace === DocumentColorSpace.CMYK) {',
        '        var cmykColor = new CMYKColor();',
        '        cmykColor.cyan = LUP_FRAME_CMYK[0];',
        '        cmykColor.magenta = LUP_FRAME_CMYK[1];',
        '        cmykColor.yellow = LUP_FRAME_CMYK[2];',
        '        cmykColor.black = LUP_FRAME_CMYK[3];',
        '        return cmykColor;',
        '    }',
        '    var rgbColor = new RGBColor();',
        '    rgbColor.red = LUP_FRAME_RGB[0];',
        '    rgbColor.green = LUP_FRAME_RGB[1];',
        '    rgbColor.blue = LUP_FRAME_RGB[2];',
        '    return rgbColor;',
        '}',
        '',
        '// 線や効果を含めた外接範囲 [左, 上, 右, 下]',
        'function lupUnionBounds(items) {',
        '    var unionRect = null;',
        '    for (var i = 0; i < items.length; i++) {',
        '        var bounds = items[i].visibleBounds;',
        '        if (!unionRect) { unionRect = [bounds[0], bounds[1], bounds[2], bounds[3]]; continue; }',
        '        if (bounds[0] < unionRect[0]) unionRect[0] = bounds[0];',
        '        if (bounds[1] > unionRect[1]) unionRect[1] = bounds[1];',
        '        if (bounds[2] > unionRect[2]) unionRect[2] = bounds[2];',
        '        if (bounds[3] < unionRect[3]) unionRect[3] = bounds[3];',
        '    }',
        '    return unionRect;',
        '}',
        '',
        /* 最上位の一時レイヤーに枠を描き、アクティブレイヤーはその場で戻す。
           描いたドキュメントと番号は、レイヤーを作った直後に控える（途中で失敗しても消せるように）。
           レイヤーはプリントしない設定にしてロックする（印刷に出さない・選択して履歴に入れたり動かしたりさせない）
           / Draw the frame on a temporary top layer and restore the active layer right away.
             The document and entry are recorded as soon as the layer exists, so a failure halfway still gets cleaned up.
             The layer is set to non-printing and locked, so it never prints and cannot be selected, recorded or moved */
        'function lupDrawFrame(doc, frameBounds, entryId) {',
        '    var layerBefore = doc.activeLayer;',
        '    var frameLayer = doc.layers.add();',
        '    frameLayer.name = LUP_FRAME_LAYER;',
        '    $.global[LUP_FRAME_RECORD_KEY] = { doc: doc, entryId: String(entryId) };',
        '    frameLayer.zOrder(ZOrderMethod.BRINGTOFRONT);',
        '    var entryFrame = frameLayer.pathItems.rectangle(frameBounds[1], frameBounds[0], frameBounds[2] - frameBounds[0], frameBounds[1] - frameBounds[3]);',
        '    entryFrame.filled = false;',
        '    entryFrame.stroked = true;',
        '    entryFrame.strokeColor = lupFrameColor(doc);',
        '    entryFrame.strokeWidth = LUP_FRAME_STROKE;',
        '    entryFrame.opacity = LUP_FRAME_OPACITY;',
        '    frameLayer.printable = false;',
        '    frameLayer.locked = true;',
        '    doc.activeLayer = layerBefore;',
        '}'
    ];

    /* 一覧を読んだときと同じドキュメント・同じ履歴かを確かめる目印
       / Keys that tell whether the document and entry are still the ones the list was read from */
    var REMOTE_GUARD_HELPERS = [
        /* ドキュメントの目印（保存先のパス、未保存なら名前）。英数字以外は「_16進_」にして、返信の区切り文字や引用符と重ならないようにする
           / Document key: the saved path, or the name when unsaved. Anything but letters and digits becomes "_hex_",
             so it never clashes with the reply separators or the quotes of the command */
        'function lupDocKey(doc) {',
        '    var docPath = "";',
        '    try { docPath = doc.fullName.fsName; } catch (e) { docPath = ""; }',
        '    if (!docPath) { try { docPath = doc.name; } catch (e2) { docPath = ""; } }',
        '    return String(docPath).replace(/[^A-Za-z0-9]/g, function (ch) { return "_" + ch.charCodeAt(0).toString(16) + "_"; });',
        '}',
        '',
        /* 履歴の目印（個数と、全体の範囲）。並び順に左右されないので、ロック直後に返した目印と読み直した目印がそろう。
           ロック中で範囲を読めないときは個数だけ（読むたびに同じ結果になる）
           / Entry signature: the item count and the overall bounds. It does not depend on item order, so the signature
             returned right after locking matches a fresh read. Count only when locked items refuse their bounds (still stable) */
        'function lupEntrySig(items) {',
        '    var sigText = String(items.length);',
        '    var unionRect = null;',
        '    try { unionRect = lupUnionBounds(items); } catch (e) { unionRect = null; }',
        '    if (!unionRect) return sigText;',
        '    return sigText + "_" + unionRect[0].toFixed(2) + "_" + unionRect[1].toFixed(2) + "_" + unionRect[2].toFixed(2) + "_" + unionRect[3].toFixed(2);',
        '}',
        '',
        /* 一覧を読んだときと同じドキュメントか、番号があればその履歴も同じかを確かめる
           / Check the document, and the entry too when a number is given */
        'function lupCheckGuard(collected, guardDocKey, entryId, guardSig) {',
        '    if (collected.docKey !== guardDocKey) return false;',
        '    if (entryId === "") return true;',
        '    var entryItems = collected.itemsById["entry" + entryId];',
        '    if (!entryItems) return false;',
        '    return lupEntrySig(entryItems) === guardSig;',
        '}'
    ];

    /* パレットから呼ばれる命令。どれも最後に最新の一覧を返す
       / The commands the palette calls; each one ends by returning the current list */
    var REMOTE_COMMANDS = [
        /* 集めた結果から返信を組み立てる。走査は lupRun の1回だけで、各命令は結果を書き換えて渡す。
           先頭にドキュメントの目印、各履歴に履歴の目印を添える（次の操作で送り返してもらう）
           / Build the reply from the collected result; lupRun scans once and each command edits the result.
             The document key leads and each entry carries its signature, to be sent back with the next action */
        'function lupFormatEntries(collected) {',
        '    var replyRecords = ["OK" + LUP_FIELD_SEP + collected.docKey];',
        '    for (var i = 0; i < collected.ids.length; i++) {',
        '        var entryKey = "entry" + collected.ids[i];',
        '        var entryItems = collected.itemsById[entryKey];',
        '        if (!entryItems) continue;',
        '        replyRecords.push(collected.ids[i] + LUP_FIELD_SEP + entryItems.length + LUP_FIELD_SEP + collected.typeById[entryKey] + LUP_FIELD_SEP + lupEntrySig(entryItems));',
        '    }',
        '    return replyRecords.join(LUP_RECORD_SEP);',
        '}',
        '',
        'function lupLockSelection(doc, collected) {',
        '    var selected = doc.selection;',
        '    // 文字を選択中は TextRange が返る。length は文字数で [0] も無い',
        '    if (!selected || selected.typename === "TextRange" || !selected.length) return "ERROR" + LUP_FIELD_SEP + "NOSEL";',
        '    // ロックすると選択から外れるので、先に配列へ写す',
        '    var items = [];',
        '    for (var i = 0; i < selected.length; i++) items.push(selected[i]);',
        '    var newEntryId = collected.maxId + 1;',
        '    for (var j = 0; j < items.length; j++) {',
        '        var historyTag = lupFindTag(items[j]);',
        '        if (historyTag) lupDropItem(collected, Number(historyTag.value), items[j]);',
        '        else { historyTag = items[j].tags.add(); historyTag.name = LUP_TAG_NAME; }',
        '        historyTag.value = String(newEntryId);',
        '    }',
        '    lupSetLocked(items, true);',
        '    doc.selection = null;',
        '    // 最大の番号の次なので、末尾に足せば番号順のまま',
        '    collected.ids.push(newEntryId);',
        '    lupSetEntryItems(collected, newEntryId, items);',
        '    return lupFormatEntries(collected);',
        '}',
        '',
        '// entryIdList が null なら履歴のすべてが対象',
        'function lupDiscard(collected, entryIdList, keepLocked) {',
        '    var targetIds = entryIdList || collected.ids;',
        '    for (var i = 0; i < targetIds.length; i++) {',
        '        var items = collected.itemsById["entry" + targetIds[i]];',
        '        if (!items) continue;',
        '        var lockStates = keepLocked ? lupLockStates(items) : null;',
        '        lupSetLocked(items, false);',
        '        var keptItems = lupRemoveTags(items);',
        '        if (keepLocked) lupSetLocked(items, lockStates);',
        '        // タグを外せなかったアイテムは記録に残る',
        '        lupSetEntryItems(collected, targetIds[i], keptItems);',
        '    }',
        '    return lupFormatEntries(collected);',
        '}',
        '',
        /* ロックしたままで範囲を読めなかったときだけ、いったん外して測る。途中で失敗してもロック状態は必ず戻す
           / Unlock to measure only when the bounds cannot be read while locked; the lock state is always restored */
        'function lupShowLocation(doc, collected, entryId) {',
        '    var items = collected.itemsById["entry" + entryId];',
        '    if (!items) return "ERROR" + LUP_FIELD_SEP + "NOITEMS";',
        '    var frameBounds;',
        '    try {',
        '        frameBounds = lupUnionBounds(items);',
        '    } catch (e) {',
        '        var lockStates = lupLockStates(items);',
        '        lupSetLocked(items, false);',
        '        try {',
        '            frameBounds = lupUnionBounds(items);',
        '        } finally {',
        '            lupSetLocked(items, lockStates);',
        '        }',
        '    }',
        '    if (frameBounds) lupDrawFrame(doc, frameBounds, entryId);',
        '    return lupFormatEntries(collected);',
        '}',
        '',
        /* 命令の入口。
           - 一覧に基づく命令（show / discard / discardAll / unlockDocument）は、一覧を読んだドキュメント（と履歴）の目印を照らし合わせ、
             合わなければ何も変えずに "STALE" を返す
           - 前回の枠を片づける。読み直しで、枠を描いたドキュメント・履歴のままなら枠は残し、パレットに戻るたびにドキュメントを書き換えない
           - "clear" は枠だけ消して一覧を返す。unlockDocument は履歴の外も含めてドキュメントのロックをすべて解除し、記録も消す
           / Entry point.
           - Commands based on the list (show / discard / discardAll / unlockDocument) check the document (and entry) the list
             was read from, and return "STALE" without changing anything when they differ
           - Clear the previous frame. A read keeps it while it still belongs to this document and entry, so returning
             to the palette does not modify the document
           - "clear" removes the frame and returns the list. unlockDocument unlocks everything, history or not, and deletes the records */
        'function lupRun(command, entryId, keepLocked, guardDocKey, guardSig) {',
        '    if (app.documents.length === 0) return "ERROR" + LUP_FIELD_SEP + "NODOC";',
        '    var doc = app.activeDocument;',
        '    var collected = lupCollectEntries(doc);',
        '    collected.docKey = lupDocKey(doc);',
        '    var isEntryCommand = (command === "show" || command === "discard");',
        '    var isGuarded = (isEntryCommand || command === "discardAll" || command === "unlockDocument");',
        '    if (isGuarded && !lupCheckGuard(collected, guardDocKey, (isEntryCommand ? entryId : ""), guardSig)) return "STALE";',
        '    var frameRecord = $.global[LUP_FRAME_RECORD_KEY];',
        '    var keepFrame = (command === "read" && entryId !== "" && frameRecord && frameRecord.doc === doc && frameRecord.entryId === entryId && collected.itemsById["entry" + entryId]);',
        '    if (!keepFrame) lupClearFrames(doc);',
        '    var reply;',
        '    if (command === "lock") reply = lupLockSelection(doc, collected);',
        '    else if (command === "show") reply = lupShowLocation(doc, collected, entryId);',
        '    else if (command === "discard") reply = lupDiscard(collected, [entryId], keepLocked);',
        '    else if (command === "discardAll") reply = lupDiscard(collected, null, keepLocked);',
        '    else if (command === "unlockDocument") {',
        '        app.executeMenuCommand("unlockAll");',
        '        reply = lupDiscard(collected, null, false);',
        '    }',
        '    else reply = lupFormatEntries(collected);',
        '    app.redraw();',
        '    return reply;',
        '}'
    ];

    var REMOTE_PRELUDE = [].concat(
        REMOTE_CONSTANTS,
        REMOTE_TAG_HELPERS,
        REMOTE_LOCK_HELPERS,
        REMOTE_FRAME_HELPERS,
        REMOTE_GUARD_HELPERS,
        REMOTE_COMMANDS
    ).join("\n");

    // =========================================
    // パレットの状態 / Palette state
    // =========================================

    /* メインエンジンから受け取った表示用の一覧 / Display rows received from the main engine */
    var historyEntries = [];

    /* 一覧を読んだドキュメントの目印。操作のたびに送り返し、別のドキュメントを操作しないようにする
       / Key of the document the list was read from; sent back with every action so another document is never touched */
    var loadedDocKey = "";

    var historyPalette = null;
    var entryListBox = null;
    var statusLabel = null;

    /* パレットが開いているか。閉じたあとに返信が届いても UI に触らないための目印。
       これが true の間は UI の参照がそろっているので、個別の null チェックは要らない
       / Whether the palette is open; replies arriving after it closed must not touch the UI.
         While it is true the UI references are all in place, so no per-control null checks */
    var paletteIsOpen = false;

    /* 一覧を作り直している間は true。プログラムから選択を戻すと onChange が発火するため、
       そのまま位置の表示に流すと送信と再描画が無限に往復する
       / True while the list is being rebuilt; restoring the selection fires onChange, and passing
         that straight to the location request would bounce between request and redraw forever */
    var isRebuildingList = false;

    /* 応答待ちの BridgeTalk メッセージ。ローカル変数のままだと、返信が届く前に回収されて落ちる
       / Pending BridgeTalk messages; held as locals they can be collected before the reply arrives */
    var pendingMessages = [];

    /* 読み直しの返信待ちなら true。起動時は show() の onActivate と直後の呼び出しが重なるので、2回目は送らない
       / True while a read is pending; at launch the onActivate from show() and the explicit call overlap */
    var readIsPending = false;

    // =========================================
    // メインエンジンとのやりとり / Talking to the main engine
    // =========================================

    /**
     * 返信が届いたメッセージを応答待ちから外す
     * @param {BridgeTalk} bridgeMessage - 外すメッセージ
     * @returns {void}
     */
    function forgetPendingMessage(bridgeMessage) {
        for (var i = 0; i < pendingMessages.length; i++) {
            if (pendingMessages[i] !== bridgeMessage) continue;
            pendingMessages.splice(i, 1);
            return;
        }
    }

    /**
     * メインエンジンへ命令を送る（結果は非同期で戻る）。一覧を読んだドキュメントの目印をいっしょに送る
     * @param {string} command - "read" / "clear" / "lock" / "show" / "discard" / "discardAll" / "unlockDocument"
     * @param {string} entryId - 対象の履歴番号（不要なときは空文字）
     * @param {boolean} keepLocked - 記録を消すときにロックを残すか
     * @param {string} [entrySig] - 対象の履歴の目印（一覧を読んだときのもの。不要なときは省略）
     * @returns {void}
     */
    function sendToMainEngine(command, entryId, keepLocked, entrySig) {
        if (!paletteIsOpen) return;
        var isRead = (command === "read");
        if (isRead && readIsPending) return;

        var bridgeMessage = new BridgeTalk();
        /* "illustrator" だと複数バージョンを起動しているときに一番新しいほうへ届くので、自分自身を指す
           / "illustrator" resolves to the newest running version; target this very instance instead */
        bridgeMessage.target = BridgeTalk.appSpecifier;
        /* 目印は送る時点のものを埋め込む（返信を待つ間に一覧が読み直されても、押したときの一覧で照らし合わせる）
           / The keys are embedded at send time, so the check uses the list as it was when the button was pressed */
        bridgeMessage.body = REMOTE_PRELUDE + "\n" +
            'lupRun("' + command + '", "' + (entryId || "") + '", ' + (keepLocked ? "true" : "false") +
            ', "' + loadedDocKey + '", "' + (entrySig || "") + '");';
        bridgeMessage.onResult = function (replyMessage) {
            forgetPendingMessage(bridgeMessage);
            if (isRead) readIsPending = false;
            applyRemoteReply(replyMessage.body);
        };
        bridgeMessage.onError = function (replyMessage) {
            forgetPendingMessage(bridgeMessage);
            if (isRead) readIsPending = false;
            /* 例外の文言に区切り文字が入っていても切れないよう、返信の解析を通さない
               / Bypass reply parsing so separators inside the message do not truncate it */
            applyRemoteFailure(replyMessage.body);
        };

        pendingMessages.push(bridgeMessage);
        if (isRead) readIsPending = true;
        statusLabel.text = getLabel("status.working");
        /* 送れなかったときは返信が来ないので、読み直し待ちを戻す（戻さないと以後は読み直さない）。
           send() が false を返したときだけ失敗とみなす（戻り値の無い環境では送れたものとして扱う）
           / A message that was not sent never replies: undo the pending read, or later reads would be skipped.
             Only an explicit false counts as a failure (an environment without a return value is treated as sent) */
        var wasSent = true;
        try {
            wasSent = (bridgeMessage.send() !== false);
        } catch (e) {
            wasSent = false;
        }
        if (wasSent) return;
        forgetPendingMessage(bridgeMessage);
        if (isRead) {
            /* 読み直しは自動で送るので知らせない。「処理中…」だけ消す / Reads are automatic: no alert, just clear "Working..." */
            readIsPending = false;
            rebuildEntryList(getSelectedEntryId());
            return;
        }
        applyRemoteFailure("BridgeTalk send failed");
    }

    /**
     * パレットを閉じるときに、描いたままの枠を消すよう頼む（返信を待たない）。
     * onClose から呼ぶので UI と DOM には触れず、完了待ちの send(秒数) も使わない
     * @returns {void}
     */
    function requestFrameCleanupOnClose() {
        try {
            var bridgeMessage = new BridgeTalk();
            bridgeMessage.target = BridgeTalk.appSpecifier;
            bridgeMessage.body = REMOTE_PRELUDE + "\nlupCloseCleanup();";
            /* 送り終わる前に回収されないよう応答待ちに入れ、返信が来たら外すだけにする
               / Held in the pending list so it is not collected before delivery; the reply only removes it */
            bridgeMessage.onResult = function () { forgetPendingMessage(bridgeMessage); };
            bridgeMessage.onError = function () { forgetPendingMessage(bridgeMessage); };
            pendingMessages.push(bridgeMessage);
            bridgeMessage.send();
        } catch (e) {
            /* 送れなくても閉じるのは止めない。枠は次に開いたときの読み直しで消える
               / Never block closing; the frame is removed by the next read when the palette is opened again */
        }
    }

    /**
     * エラーコードに対応するメッセージを出す
     * @param {string} errorCode - "NODOC" / "NOSEL" / "NOITEMS" など
     * @returns {void}
     */
    function reportRemoteError(errorCode) {
        if (errorCode === "NODOC") { alert(getLabel("alert.noDocument")); return; }
        if (errorCode === "NOSEL") { alert(getLabel("alert.noSelection")); return; }
        if (errorCode === "NOITEMS") { alert(getLabel("alert.entryGone")); return; }
        alert(getLabel("alert.remoteFailed", { message: errorCode }));
    }

    /**
     * メインエンジンからの返信を一覧に反映する
     * @param {string} replyText - lupRun() が返した文字列
     * @returns {void}
     */
    function applyRemoteReply(replyText) {
        if (!paletteIsOpen) return;

        var replyRecords = String(replyText).split(REPLY_RECORD_SEPARATOR);
        var headerFields = replyRecords[0].split(REPLY_FIELD_SEPARATOR);
        if (headerFields[0] === "STALE") {
            handleStaleResult();
            return;
        }
        if (headerFields[0] !== "OK") {
            applyRemoteFailure(headerFields[1] || headerFields[0]);
            return;
        }

        /* 一覧の選択は行ではなく履歴の番号で戻す（行の位置は件数の増減でずれる）。
           別のドキュメントの一覧になったときは、同じ番号でも別の履歴なので選択を戻さない
           / Restore the selection by entry number, not by row: rows shift as entries come and go.
             When the list now comes from another document, the same number is another entry, so do not restore it */
        var replyDocKey = headerFields[1] || "";
        var selectedEntryId = (replyDocKey === loadedDocKey) ? getSelectedEntryId() : null;
        loadedDocKey = replyDocKey;
        historyEntries = [];
        for (var i = 1; i < replyRecords.length; i++) {
            if (!replyRecords[i]) continue;
            var fields = replyRecords[i].split(REPLY_FIELD_SEPARATOR);
            historyEntries.push({ id: Number(fields[0]), count: Number(fields[1]), typeName: fields[2], sig: fields[3] || "" });
        }
        rebuildEntryList(selectedEntryId);
    }

    /**
     * 一覧を読んだときとドキュメントが変わっていた（切り替え・変更）ときの処理。
     * 何も変えずに戻ってきたので、選択を外して一覧を読み込み直し（枠も消える）、知らせる
     * @returns {void}
     */
    function handleStaleResult() {
        /* 作り直しの間は onChange から送らない（isRebuildingList）/ No send from onChange while rebuilding */
        rebuildEntryList(null);
        /* "read" は読み直し待ちがあると送られないので、枠も必ず消す "clear" で読み直す
           / "read" is skipped while another read is pending; "clear" always goes out and removes the frame too */
        sendToMainEngine("clear", "", false);
        alert(getLabel("alert.staleReloaded"));
    }

    /**
     * メインエンジンでの失敗を知らせる
     * @param {string} errorCode - エラーコード、または例外の文言
     * @returns {void}
     */
    function applyRemoteFailure(errorCode) {
        if (!paletteIsOpen) return;
        /* 一覧はそのまま。作り直すのは「処理中…」を消すため
           / The list is unchanged; rebuilding only clears the "Working..." line */
        rebuildEntryList(getSelectedEntryId());
        reportRemoteError(String(errorCode));
    }

    // =========================================
    // 表示更新 / Display refresh
    // =========================================

    /**
     * 一覧で選ばれている履歴を返す
     * @returns {Object} 選択中の履歴（無ければ null）
     */
    function getSelectedEntry() {
        var listSelection = entryListBox.selection;
        if (!listSelection) return null;
        var selectedIndex = listSelection.index;
        return (selectedIndex >= 0 && selectedIndex < historyEntries.length) ? historyEntries[selectedIndex] : null;
    }

    /**
     * 一覧で選ばれている履歴の番号を返す
     * @returns {number} 選択中の履歴の番号（無ければ null）
     */
    function getSelectedEntryId() {
        var selectedEntry = getSelectedEntry();
        return selectedEntry ? selectedEntry.id : null;
    }

    /**
     * 記録中のアイテムの総数を数える
     * @returns {number} アイテム数
     */
    function countRecordedItems() {
        var totalCount = 0;
        for (var i = 0; i < historyEntries.length; i++) totalCount += historyEntries[i].count;
        return totalCount;
    }

    /**
     * 履歴一覧とステータス行を作り直す
     * @param {number} selectedEntryId - 作り直したあとに選んでおく履歴の番号（無ければ null）
     * @returns {void}
     */
    function rebuildEntryList(selectedEntryId) {
        isRebuildingList = true;
        entryListBox.removeAll();
        for (var i = 0; i < historyEntries.length; i++) {
            entryListBox.add("item", getLabel("listItem.entry", {
                id: historyEntries[i].id,
                count: historyEntries[i].count,
                type: localizedTypeName(historyEntries[i].typeName)
            }));
            if (historyEntries[i].id === selectedEntryId) entryListBox.selection = i;
        }
        isRebuildingList = false;

        statusLabel.text = getLabel("status.summary", {
            units: historyEntries.length,
            items: countRecordedItems()
        });
    }

    // =========================================
    // 操作 / Actions
    // =========================================

    /**
     * アクティブなドキュメントから記録を読み直す（選んでいる履歴がまだあれば枠は残す）
     * @returns {void}
     */
    function refreshHistory() {
        /* 閉じたあとにも onActivate が届きうる / onActivate can still arrive after closing */
        if (!paletteIsOpen) return;
        sendToMainEngine("read", getSelectedEntryId(), false);
    }

    /**
     * 選択中のオブジェクトを履歴に1件として記録してからロックする
     * @returns {void}
     */
    function lockSelectionAsEntry() {
        sendToMainEngine("lock", "", false);
    }

    /**
     * 選んだ履歴の範囲を赤い枠で示す（一覧で選んだときに呼ばれる）。選択が外れたら枠を消す
     * @returns {void}
     */
    function showEntryLocation() {
        var targetEntry = getSelectedEntry();
        if (targetEntry) sendToMainEngine("show", targetEntry.id, false, targetEntry.sig);
        else sendToMainEngine("clear", "", false);
    }

    /**
     * 選んだ履歴の記録を削除する
     * @param {boolean} keepLocked - true ならロックを残し、false ならロックも解除する
     * @returns {void}
     */
    function discardSelectedEntry(keepLocked) {
        var targetEntry = getSelectedEntry();
        if (targetEntry) sendToMainEngine("discard", targetEntry.id, keepLocked, targetEntry.sig);
    }

    /**
     * 選んだ履歴のロックを解除し、記録を削除する
     * @returns {void}
     */
    function unlockSelectedEntry() {
        discardSelectedEntry(false);
    }

    /**
     * ロックはそのままに、選んだ履歴の記録だけを削除する
     * @returns {void}
     */
    function forgetSelectedEntry() {
        discardSelectedEntry(true);
    }

    /**
     * 履歴にあるすべてのロックを解除し、記録を削除する。
     * option（Alt）キーを押しながらなら、履歴の外も含めてドキュメントのロックをすべて解除する
     * @returns {void}
     */
    function unlockAllEntries() {
        var isOptionDown = false;
        try { isOptionDown = ScriptUI.environment.keyboardState.altKey; } catch (e) { }
        sendToMainEngine(isOptionDown ? "unlockDocument" : "discardAll", "", false);
    }

    /**
     * ロックはそのままに、履歴にあるすべての記録を削除する
     * @returns {void}
     */
    function forgetAllEntries() {
        sendToMainEngine("discardAll", "", true);
    }

    // =========================================
    // パレットの組み立て / Palette construction
    // =========================================

    /**
     * 上下に余白を持つ囲みグループを足す（ScriptUI は子ごとの余白を持てない）
     * @param {Window} parentPalette - 追加先のパレット
     * @param {number} topMargin - 上の余白
     * @param {number} bottomMargin - 下の余白
     * @returns {Group} 作成したグループ
     */
    function addMarginBox(parentPalette, topMargin, bottomMargin) {
        var marginBox = parentPalette.add("group");
        marginBox.orientation = "column";
        marginBox.alignment = ["fill", "top"];
        marginBox.alignChildren = ["fill", "top"];
        marginBox.margins = [0, topMargin, 0, bottomMargin];
        return marginBox;
    }

    /**
     * ボタンを横一列に並べる
     * @param {Window} parentPalette - 追加先のパレット
     * @param {Object[]} buttonSpecs - {label, tooltip, onClick} の配列
     * @returns {Group} 作成したボタン行
     */
    function addButtonRow(parentPalette, buttonSpecs) {
        var buttonRow = parentPalette.add("group");
        setupRow(buttonRow, "fill", PALETTE_SPACING);
        for (var i = 0; i < buttonSpecs.length; i++) {
            var rowButton = buttonRow.add("button", undefined, getLabel(buttonSpecs[i].label));
            rowButton.helpTip = getLabel(buttonSpecs[i].tooltip);
            rowButton.onClick = buttonSpecs[i].onClick;
        }
        return buttonRow;
    }

    /**
     * 履歴一覧を足す（選ぶとその位置を枠で示す）
     * @param {Window} parentPalette - 追加先のパレット
     * @returns {void}
     */
    function addEntryList(parentPalette) {
        var listArea = addMarginBox(parentPalette, ENTRY_LIST_VERTICAL_MARGIN, ENTRY_LIST_VERTICAL_MARGIN);

        entryListBox = listArea.add("listbox", undefined, undefined, { numberOfColumns: 1, showHeaders: false });
        entryListBox.preferredSize = ENTRY_LIST_SIZE;
        entryListBox.helpTip = getLabel("tooltip.entryList");

        /* 閉じる最中にも届きうるので、開いているかどうかも見る
           / This can still fire while the palette is closing, so check that it is open */
        entryListBox.onChange = function () {
            if (!paletteIsOpen || isRebuildingList) return;
            showEntryLocation();
        };
    }

    /**
     * option＋L で［ロック］を、Esc でパレットを閉じる操作を実行できるようにする
     * @param {Window} targetPalette - 対象のパレット
     * @returns {void}
     */
    function bindLockShortcut(targetPalette) {
        /* キーはパレットにフォーカスがあるときだけ届く。履歴一覧にフォーカスがあっても効かせる
           / Keys only reach the palette while it has focus; also active while the history list has focus */
        var shortcutMap = {};
        for (var shortcutKey in LOCK_SHORTCUT_KEYS) {
            if (!LOCK_SHORTCUT_KEYS.hasOwnProperty(shortcutKey)) continue;
            shortcutMap["Alt+" + shortcutKey] = { target: lockSelectionAsEntry, inFields: true };
        }
        /* パレットは Esc で閉じないので、閉じる処理を割り当てる（一覧にフォーカスがあっても効かせる）
           / Palettes do not close on Esc by themselves; map it to close, also while the list has focus */
        shortcutMap["Escape"] = { target: function () { targetPalette.close(); }, inFields: true };
        addKeyShortcuts(targetPalette, shortcutMap);
    }

    /**
     * パレットの中身を組み立てる
     * @returns {Window} 組み立てたパレット
     */
    function buildPalette() {
        var builtPalette = new Window("palette", getLabel("dialog.title"), undefined, { resizeable: true });
        setupWindow(builtPalette, PALETTE_SPACING);

        /* 記録する / Record a new entry */
        addButtonRow(builtPalette, [
            { label: "button.lockSelection", tooltip: "tooltip.lockSelection", onClick: lockSelectionAsEntry }
        ]);

        addEntryList(builtPalette);

        /* ロックも解除する（左が選んだ1件、右が履歴のすべて）
           / Unlocking: the selected entry on the left, the whole history on the right */
        addButtonRow(builtPalette, [
            { label: "button.unlockEntry", tooltip: "tooltip.unlockEntry", onClick: unlockSelectedEntry },
            { label: "button.unlockAll", tooltip: "tooltip.unlockAll", onClick: unlockAllEntries }
        ]);

        /* 記録だけ消す（ロックは残す）/ Discarding records only, leaving the locks in place */
        addButtonRow(builtPalette, [
            { label: "button.forgetEntry", tooltip: "tooltip.forgetEntry", onClick: forgetSelectedEntry },
            { label: "button.forgetAll", tooltip: "tooltip.forgetAll", onClick: forgetAllEntries }
        ]);

        statusLabel = addMarginBox(builtPalette, STATUS_TOP_MARGIN, 0).add("statictext", undefined, "");

        bindLockShortcut(builtPalette);

        /* 左下にスクリプト名とバージョン（show() と layout の前に足す）/ Name and version at the bottom left, added before show() and layout */
        addVersionFooter(builtPalette);

        return builtPalette;
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * 前回のパレットが残っていれば閉じる（二重起動の防止）
     * @returns {void}
     */
    function closeKeptPalette() {
        var keptPalette = $.global[PALETTE_GLOBAL_KEY];
        if (!keptPalette) return;
        /* すでに閉じられたウィンドウは close() が例外になる
           / close() throws when the window is already gone */
        try { keptPalette.close(); } catch (e) {}
        $.global[PALETTE_GLOBAL_KEY] = null;
    }

    /**
     * パレットを表示して、ドキュメントの記録を読み込む
     * @returns {void}
     */
    function showLockHistoryPalette() {
        closeKeptPalette();

        historyPalette = buildPalette();

        /* パレットは選択やロックの変更を通知されないため、アクティブになったタイミングで読み直す
           / The palette is never notified of selection or lock changes, so re-read on activation */
        historyPalette.onActivate = refreshHistory;

        historyPalette.onClose = function () {
            /* 閉じる最中に DOM を触る・$.global の参照を外すと Illustrator が落ちる。
               ここでは枠の片づけを待たずに頼み、「閉じた」印を立てて UI の参照を捨てるだけにする。
               $.global の参照は、次回起動時の closeKeptPalette() で片づける
               / Touching the DOM or releasing the $.global reference while the window is being
                 destroyed crashes Illustrator. Only ask for the frame cleanup without waiting, mark it
                 closed and drop the UI references; the global reference is cleaned up on the next launch */
            requestFrameCleanupOnClose();
            paletteIsOpen = false;
            historyPalette = null;
            entryListBox = null;
            statusLabel = null;
            return true;
        };

        /* 常駐エンジンに保持して GC を避ける / Keep it in the resident engine so it is not garbage-collected */
        $.global[PALETTE_GLOBAL_KEY] = historyPalette;

        paletteIsOpen = true;
        historyPalette.show();
        /* show() の onActivate で読み直し中なら送らない（readIsPending）
           / Skipped when the onActivate from show() already sent a read */
        refreshHistory();
    }

    showLockHistoryPalette();

})();
