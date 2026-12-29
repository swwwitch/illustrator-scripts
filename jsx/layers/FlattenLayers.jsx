#target illustrator
#targetengine "FlattenLayersEngine"
// 対象アプリの確認（再利用パーツ） / Target app check (reusable)
/* 別のアプリで開いたときは、知らせて何もしない（本体の先頭で IS_TARGET_APP を見て抜ける）
   In another app, say so and do nothing; the main function returns when IS_TARGET_APP is false */
var IS_TARGET_APP = (app.name.indexOf("Illustrator") >= 0);
if (!IS_TARGET_APP) alert(String($.locale || "").indexOf("ja") === 0 ? "Illustrator向けのスクリプトです" : "This script is for Illustrator");
// 対象アプリの確認（再利用パーツ）ここまで / End of the reusable target app check
if (IS_TARGET_APP) app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*
SCRIPTMETA-BEGIN
Script-ID=com.swwwitch.illustrator.FlattenLayers
Meta-Default-language=ja
Name=レイヤーを統合する
Name[en]=Merge layers
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.7.17
Release-Date=2025-04-14
Tags=layer,レイヤー
X-com.swwwitch-Script-Name=FlattenLayers
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FlattenLayers.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/FlattenLayers.md
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/layers/FlattenLayers.jsx
Description-BEGIN
[ja]
除外名を持つレイヤーを残しつつ、その他のレイヤー配下のオブジェクトを指定したレイヤーへ集約してフラット化します。
ロック／非表示の扱いやガイドの行き先は、ダイアログで個別に指定できます。
[en]
Flattens the document by moving the objects under every layer except the excluded ones into a single target layer.
How locked and hidden items are treated, and where guides end up, are chosen in a dialog.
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
    "Version": "1.7.17",
    "Name": "レイヤーを統合する",
    "X-com.swwwitch-Script-Name": "FlattenLayers",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FlattenLayers.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/FlattenLayers.md",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/layers/FlattenLayers.jsx"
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
        dialogTitle: {
            ja: 'レイヤー統合（フラット化）',
            en: 'Flatten Layers'
        },
        options: {
            ja: '後処理',
            en: 'Cleanup'
        },
        process: {
            ja: '処理',
            en: 'Process'
        },
        promoteSublayers: {
            ja: 'サブレイヤーを上位レベルのレイヤーに変更',
            en: 'Move sublayers to top-level layers'
        },
        guides: {
            ja: 'ガイド',
            en: 'Guides'
        },
        separateGuides: {
            ja: '別レイヤーに移動',
            en: 'Move to another layer'
        },
        keepGuidesInCurrentLayer: {
            ja: '現在のレイヤーに保持',
            en: 'Keep in the current layer'
        },
        integrateGuides: {
            ja: '統合',
            en: 'Integrate'
        },
        exclude: {
            ja: '対象外にする',
            en: 'Exclude'
        },
        destination: {
            ja: 'まとめ先',
            en: 'Destination'
        },
        layerName: {
            ja: 'レイヤー名',
            en: 'Layer name'
        },
        layerColor: {
            ja: 'レイヤーカラー',
            en: 'Layer color'
        },
        reuseExistingMergedLayer: {
            ja: '既存のまとめ先を再利用',
            en: 'Reuse existing destination layer'
        },
        lockedPanelTitle: {
            ja: 'ロック',
            en: 'Locked'
        },
        layersPanelTitle: {
            ja: 'レイヤー',
            en: 'Layers'
        },
        hiddenPanelTitle: {
            ja: '非表示',
            en: 'Hidden'
        },
        slashSlashLayer: {
            ja: '「//」レイヤー',
            en: '“//” layers'
        },
        objectsPanelTitle: {
            ja: 'オブジェクト',
            en: 'Objects'
        },
        skipLockedLayers: {
            ja: 'レイヤー',
            en: 'Layers'
        },
        skipHiddenLayers: {
            ja: 'レイヤー',
            en: 'Layers'
        },
        skipLockedObjects: {
            ja: 'オブジェクト',
            en: 'Objects'
        },
        skipHiddenObjects: {
            ja: 'オブジェクト',
            en: 'Objects'
        },
        toggleAllExclusions: {
            ja: '対象外設定を一括切替',
            en: 'Toggle all exclusions'
        },
        includeGuidesFromExcludedLayers: {
            ja: '除外レイヤーのガイドも対象にする',
            en: 'Include guides from excluded layers'
        },
        tipPromoteSublayers: {
            ja: 'サブレイヤーを親から出して、トップレベルのレイヤーに並べ直します。',
            en: 'Pulls sublayers out of their parents and lists them as top-level layers.'
        },
        tipIntegrateGuides: {
            ja: 'ガイドもまとめ先のレイヤーへ移します。',
            en: 'Moves the guides into the destination layer too.'
        },
        tipKeepGuidesInCurrentLayer: {
            ja: 'ガイドは元のレイヤーに残します。',
            en: 'Leaves the guides on their original layers.'
        },
        tipSeparateGuides: {
            ja: 'ガイドだけを別のレイヤーにまとめます。名前は右の欄で決めます。',
            en: 'Collects the guides onto a layer of their own. The field on the right names it.'
        },
        tipIncludeGuidesFromExcludedLayers: {
            ja: 'ロックや非表示などで除外したレイヤーにあるガイドも、まとめる対象にします。',
            en: 'Also collects guides from layers excluded as locked or hidden.'
        },
        tipMergedLayerName: {
            ja: 'まとめ先のレイヤー名です。',
            en: 'Name of the destination layer.'
        },
        tipReuseExistingMergedLayer: {
            ja: '同じ名前のレイヤーがあれば作り直さず、そこへまとめます。',
            en: 'Reuses a layer of that name instead of creating a new one.'
        },
        tipLayerColor: {
            ja: 'まとめ先レイヤーの色をRGBで指定します（例: 79,127,255）。',
            en: 'Color of the destination layer, as RGB (for example 79,127,255).'
        },
        tipSkipLocked: {
            ja: 'ロックされたレイヤーはまとめません。',
            en: 'Leaves locked layers out of the merge.'
        },
        tipSkipHidden: {
            ja: '非表示のレイヤーはまとめません。',
            en: 'Leaves hidden layers out of the merge.'
        },
        tipSkipSlashSlash: {
            ja: '名前が「//」で始まるレイヤーはまとめません。作業用レイヤーを残すのに使います。',
            en: 'Leaves layers whose name starts with "//" out of the merge, so scratch layers survive.'
        },
        deleteEmptyLayers: {
            ja: '空のレイヤー／サブレイヤーを削除',
            en: 'Delete empty layers / sublayers'
        },
        cancel: {
            ja: 'キャンセル',
            en: 'Cancel'
        },
        ok: {
            ja: 'OK',
            en: 'OK'
        }
    };

    function createProcessStats() {
        return {
            moveFailureCount: 0,
            deleteFailureCount: 0,
            visibilityRestoreFailureCount: 0,
            layerLockRestoreFailureCount: 0,
            itemLockRestoreFailureCount: 0,
            topLevelPromotionFailureCount: 0,
            guideSeparationFailureCount: 0,
            parentAccessFailureCount: 0
        };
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

    function showOptionsDialog(documentRef, hasExistingMergedLayer) {
        var dlg = new Window('dialog', getLabel('dialogTitle'));
        setupWindow(dlg);

        var processPanel = dlg.add('panel', undefined, getLabel('process'));
        setupPanel(processPanel);

        var cbPromoteSublayers = processPanel.add('checkbox', undefined, getLabel('promoteSublayers'));
        cbPromoteSublayers.helpTip = getLabel('tipPromoteSublayers');
        cbPromoteSublayers.value = true;

        function documentHasAnyLockedLayers(container) {
            var layers = container.layers;
            for (var i = 0; i < layers.length; i++) {
                if (layerHasAnyLockedLayers(layers[i])) {
                    return true;
                }
            }
            return false;
        }

        function layerHasAnyLockedLayers(layerRef) {
            if (layerRef.locked) {
                return true;
            }

            var childLayers = layerRef.layers;
            for (var i = 0; i < childLayers.length; i++) {
                if (layerHasAnyLockedLayers(childLayers[i])) {
                    return true;
                }
            }

            return false;
        }

        function documentHasAnyHiddenLayers(container) {
            var layers = container.layers;
            for (var i = 0; i < layers.length; i++) {
                if (layerHasAnyHiddenLayers(layers[i])) {
                    return true;
                }
            }
            return false;
        }

        function layerHasAnyHiddenLayers(layerRef) {
            if (!layerRef.visible) {
                return true;
            }

            var childLayers = layerRef.layers;
            for (var i = 0; i < childLayers.length; i++) {
                if (layerHasAnyHiddenLayers(childLayers[i])) {
                    return true;
                }
            }

            return false;
        }

        function documentHasAnyHiddenObjects(container) {
            var layers = container.layers;
            for (var i = 0; i < layers.length; i++) {
                if (layerHasAnyHiddenObjects(layers[i])) {
                    return true;
                }
            }
            return false;
        }

        function documentHasAnySlashSlashLayers(container) {
            var layers = container.layers;
            for (var i = 0; i < layers.length; i++) {
                if (layerHasAnySlashSlashLayers(layers[i])) {
                    return true;
                }
            }
            return false;
        }

        function layerHasAnySlashSlashLayers(layerRef) {
            if (isSlashSlashLayer(layerRef)) {
                return true;
            }

            var childLayers = layerRef.layers;
            for (var i = 0; i < childLayers.length; i++) {
                if (layerHasAnySlashSlashLayers(childLayers[i])) {
                    return true;
                }
            }

            return false;
        }

        function layerHasAnyHiddenObjects(layerRef) {
            var pageItems = layerRef.pageItems;
            for (var i = 0; i < pageItems.length; i++) {
                if (pageItems[i].parent === layerRef && isActuallyHiddenItem(pageItems[i])) {
                    return true;
                }
            }

            var childLayers = layerRef.layers;
            for (var j = 0; j < childLayers.length; j++) {
                if (layerHasAnyHiddenObjects(childLayers[j])) {
                    return true;
                }
            }

            return false;
        }

        function isActuallyHiddenItem(item) {
            try {
                return item.hidden === true;
            } catch (e) {
                return false;
            }
        }

        function documentHasAnySublayers(container) {
            var layers = container.layers;
            for (var i = 0; i < layers.length; i++) {
                if (layers[i].parent && layers[i].parent.typename === 'Layer') {
                    return true;
                }
                if (layers[i].layers && layers[i].layers.length > 0) {
                    return true;
                }
                if (documentHasAnySublayers(layers[i])) {
                    return true;
                }
            }
            return false;
        }

        function documentHasAnyGuides(container) {
            var layers = container.layers;
            for (var i = 0; i < layers.length; i++) {
                if (layerHasAnyGuides(layers[i])) {
                    return true;
                }
            }
            return false;
        }

        function layerHasAnyGuides(layerRef) {
            var pageItems = layerRef.pageItems;
            for (var i = 0; i < pageItems.length; i++) {
                if (pageItems[i].parent === layerRef && isGuideItem(pageItems[i])) {
                    return true;
                }
            }

            var childLayers = layerRef.layers;
            for (var j = 0; j < childLayers.length; j++) {
                if (layerHasAnyGuides(childLayers[j])) {
                    return true;
                }
            }

            return false;
        }

        var hasAnySublayers = documentHasAnySublayers(documentRef);
        var hasAnyLockedLayers = documentHasAnyLockedLayers(documentRef);
        var hasAnyHiddenLayers = documentHasAnyHiddenLayers(documentRef);
        var hasAnyHiddenObjects = documentHasAnyHiddenObjects(documentRef);
        var hasAnySlashSlashLayers = documentHasAnySlashSlashLayers(documentRef);
        var hasAnyGuides = documentHasAnyGuides(documentRef);
        cbPromoteSublayers.enabled = hasAnySublayers;
        if (!hasAnySublayers) cbPromoteSublayers.value = false;

        // ガイド設定パネル / Guides panel
        var guidesPanel = processPanel.add('panel', undefined, getLabel('guides'));
        setupPanel(guidesPanel, 6);
        guidesPanel.enabled = hasAnyGuides;

        var rbIntegrateGuides = guidesPanel.add('radiobutton', undefined, getLabel('integrateGuides'));
        rbIntegrateGuides.helpTip = getLabel('tipIntegrateGuides');
        rbIntegrateGuides.value = false;

        var rbKeepGuidesInCurrentLayer = guidesPanel.add('radiobutton', undefined, getLabel('keepGuidesInCurrentLayer'));
        rbKeepGuidesInCurrentLayer.helpTip = getLabel('tipKeepGuidesInCurrentLayer');
        rbKeepGuidesInCurrentLayer.value = false;

        var separateGuidesGroup = guidesPanel.add('group');
        separateGuidesGroup.orientation = 'row';
        separateGuidesGroup.alignChildren = ['left', 'center'];

        var rbSeparateGuides = separateGuidesGroup.add('radiobutton', undefined, getLabel('separateGuides'));
        rbSeparateGuides.helpTip = getLabel('tipSeparateGuides');
        rbSeparateGuides.value = true;

        var etGuideLayerName = separateGuidesGroup.add('edittext', undefined, '_guide');
        etGuideLayerName.helpTip = getLabel('tipSeparateGuides');
        etGuideLayerName.characters = 12;

        function documentHasAnyGuidesInExcludedLayers(container) {
            var layers = container.layers;
            for (var i = 0; i < layers.length; i++) {
                if (isExcludedLayer(layers[i].name) && layerHasAnyGuides(layers[i])) {
                    return true;
                }
            }
            return false;
        }

        var hasGuidesInExcludedLayers = documentHasAnyGuidesInExcludedLayers(documentRef);

        var cbIncludeGuidesFromExcludedLayers = guidesPanel.add('checkbox', undefined, getLabel('includeGuidesFromExcludedLayers'));
        cbIncludeGuidesFromExcludedLayers.helpTip = getLabel('tipIncludeGuidesFromExcludedLayers');
        cbIncludeGuidesFromExcludedLayers.value = hasGuidesInExcludedLayers;
        cbIncludeGuidesFromExcludedLayers.enabled = hasGuidesInExcludedLayers && rbSeparateGuides.value;

        function updateGuideOptionsState(selected) {
            if (selected === 'integrate' && rbIntegrateGuides.value) {
                rbKeepGuidesInCurrentLayer.value = false;
                rbSeparateGuides.value = false;
            } else if (selected === 'keep' && rbKeepGuidesInCurrentLayer.value) {
                rbIntegrateGuides.value = false;
                rbSeparateGuides.value = false;
            } else if (selected === 'separate' && rbSeparateGuides.value) {
                rbIntegrateGuides.value = false;
                rbKeepGuidesInCurrentLayer.value = false;
            }

            etGuideLayerName.enabled = rbSeparateGuides.value;
            cbIncludeGuidesFromExcludedLayers.enabled = hasGuidesInExcludedLayers && rbSeparateGuides.value;
            if (!rbSeparateGuides.value) {
                cbIncludeGuidesFromExcludedLayers.value = false;
            }
        }

        rbIntegrateGuides.onClick = function () {
            updateGuideOptionsState('integrate');
        };
        rbKeepGuidesInCurrentLayer.onClick = function () {
            updateGuideOptionsState('keep');
        };
        rbSeparateGuides.onClick = function () {
            updateGuideOptionsState('separate');
        };

        if (hasAnyGuides) {
            rbIntegrateGuides.value = false;
            rbKeepGuidesInCurrentLayer.value = false;
            rbSeparateGuides.value = true;
            updateGuideOptionsState('separate');
        } else {
            rbIntegrateGuides.value = true;
            rbKeepGuidesInCurrentLayer.value = false;
            rbSeparateGuides.value = false;
            updateGuideOptionsState('integrate');
        }

        var destPanel = dlg.add('panel', undefined, getLabel('destination'));
        setupPanel(destPanel);

        var nameGroup = destPanel.add('group');
        nameGroup.orientation = 'row';
        nameGroup.alignChildren = ['left', 'center'];
        var nameLabel = nameGroup.add('statictext', undefined, getLabel('layerName'));
        var etLayerName = nameGroup.add('edittext', undefined, '_mergedLayer');
        etLayerName.helpTip = getLabel('tipMergedLayerName');
        etLayerName.characters = 19;

        var cbReuseExistingMergedLayer = destPanel.add('checkbox', undefined, getLabel('reuseExistingMergedLayer'));
        cbReuseExistingMergedLayer.helpTip = getLabel('tipReuseExistingMergedLayer');
        cbReuseExistingMergedLayer.value = hasExistingMergedLayer;
        cbReuseExistingMergedLayer.enabled = hasExistingMergedLayer;

        function updateReuseExistingMergedLayerState() {
            var layerName = normalizeLayerName(etLayerName.text, '');
            var hasMatchingLayer = false;

            if (layerName !== '') {
                try {
                    documentRef.layers.getByName(layerName);
                    hasMatchingLayer = true;
                } catch (e) {
                    hasMatchingLayer = false;
                }
            }

            cbReuseExistingMergedLayer.enabled = hasMatchingLayer;
            if (!hasMatchingLayer) {
                cbReuseExistingMergedLayer.value = false;
            }
        }

        var colorGroup = destPanel.add('group');
        colorGroup.orientation = 'row';
        colorGroup.alignChildren = ['left', 'center'];
        var colorLabel = colorGroup.add('statictext', undefined, getLabel('layerColor'));
        var colorSwatch = colorGroup.add('panel');
        colorSwatch.preferredSize = [14, 14];
        colorSwatch.minimumSize = [14, 14];
        var etLayerColor = colorGroup.add('edittext', undefined, '79,127,255');
        etLayerColor.helpTip = getLabel('tipLayerColor');
        etLayerColor.characters = 12;

        function updateColorSwatch() {
            var colorValues = parseLayerColorValue(etLayerColor.text);
            colorSwatch.onDraw = function () {
                var g = this.graphics;
                var brush = g.newBrush(g.BrushType.SOLID_COLOR, [colorValues[0] / 255, colorValues[1] / 255, colorValues[2] / 255, 1]);
                var pen = g.newPen(g.PenType.SOLID_COLOR, [0.4, 0.4, 0.4, 1], 1);
                g.rectPath(0, 0, this.size[0], this.size[1]);
                g.fillPath(brush);
                g.strokePath(pen);
            };
            if (colorSwatch.parent && colorSwatch.parent.layout) {
                colorSwatch.parent.layout.layout(true);
            }
        }

        etLayerColor.onChanging = updateColorSwatch;
        etLayerColor.onChange = updateColorSwatch;
        updateColorSwatch();

        etLayerName.onChanging = updateReuseExistingMergedLayerState;
        etLayerName.onChange = updateReuseExistingMergedLayerState;
        updateReuseExistingMergedLayerState();

        var excludePanel = processPanel.add('panel', undefined, getLabel('exclude'));
        setupPanel(excludePanel);

        var excludeGroup = excludePanel.add('group');
        excludeGroup.orientation = 'row';
        excludeGroup.alignChildren = ['left', 'top'];
        excludeGroup.spacing = COLUMN_SPACING;

        // 左カラム：レイヤー / Left column: layers
        var layerExcludePanel = excludeGroup.add('panel', undefined, getLabel('layersPanelTitle'));
        setupPanel(layerExcludePanel, 6);

        var cbSkipLocked = layerExcludePanel.add('checkbox', undefined, getLabel('lockedPanelTitle'));
        cbSkipLocked.helpTip = getLabel('tipSkipLocked');
        cbSkipLocked.value = false;
        cbSkipLocked.enabled = hasAnyLockedLayers;
        if (!hasAnyLockedLayers) cbSkipLocked.value = false;

        var cbSkipHidden = layerExcludePanel.add('checkbox', undefined, getLabel('hiddenPanelTitle'));
        cbSkipHidden.helpTip = getLabel('tipSkipHidden');
        cbSkipHidden.value = false;
        cbSkipHidden.enabled = hasAnyHiddenLayers;
        if (!hasAnyHiddenLayers) cbSkipHidden.value = false;

        var cbSkipSlashSlashLayers = layerExcludePanel.add('checkbox', undefined, getLabel('slashSlashLayer'));
        cbSkipSlashSlashLayers.helpTip = getLabel('tipSkipSlashSlash');
        cbSkipSlashSlashLayers.value = false;
        cbSkipSlashSlashLayers.enabled = hasAnySlashSlashLayers;
        if (!hasAnySlashSlashLayers) cbSkipSlashSlashLayers.value = false;

        // 右カラム：オブジェクト / Right column: objects
        var objectExcludePanel = excludeGroup.add('panel', undefined, getLabel('objectsPanelTitle'));
        setupPanel(objectExcludePanel, 6);

        var cbSkipLockedObjects = objectExcludePanel.add('checkbox', undefined, getLabel('lockedPanelTitle'));
        cbSkipLockedObjects.value = false;

        var cbSkipHiddenObjects = objectExcludePanel.add('checkbox', undefined, getLabel('hiddenPanelTitle'));
        cbSkipHiddenObjects.value = false;
        cbSkipHiddenObjects.enabled = hasAnyHiddenObjects;
        if (!hasAnyHiddenObjects) cbSkipHiddenObjects.value = false;

        var toggleAllGroup = excludePanel.add('group');
        toggleAllGroup.orientation = 'row';
        toggleAllGroup.alignment = ['left', 'top'];
        var cbToggleAllExclusions = toggleAllGroup.add('checkbox', undefined, getLabel('toggleAllExclusions'));
        cbToggleAllExclusions.value = false;

        function updateToggleAllExclusionsState() {
            var enabledValues = [];

            if (cbSkipLocked.enabled) {
                enabledValues.push(cbSkipLocked.value);
            }
            if (cbSkipHidden.enabled) {
                enabledValues.push(cbSkipHidden.value);
            }
            if (cbSkipSlashSlashLayers.enabled) {
                enabledValues.push(cbSkipSlashSlashLayers.value);
            }
            if (cbSkipLockedObjects.enabled) {
                enabledValues.push(cbSkipLockedObjects.value);
            }
            if (cbSkipHiddenObjects.enabled) {
                enabledValues.push(cbSkipHiddenObjects.value);
            }

            cbToggleAllExclusions.value = enabledValues.length > 0 && allValuesAreTrue(enabledValues);
        }

        function allValuesAreTrue(values) {
            for (var i = 0; i < values.length; i++) {
                if (!values[i]) {
                    return false;
                }
            }
            return true;
        }

        cbToggleAllExclusions.onClick = function () {
            var newValue = cbToggleAllExclusions.value;
            if (cbSkipLocked.enabled) {
                cbSkipLocked.value = newValue;
            }
            if (cbSkipHidden.enabled) {
                cbSkipHidden.value = newValue;
            }
            if (cbSkipSlashSlashLayers.enabled) {
                cbSkipSlashSlashLayers.value = newValue;
            }
            if (cbSkipLockedObjects.enabled) {
                cbSkipLockedObjects.value = newValue;
            }
            if (cbSkipHiddenObjects.enabled) {
                cbSkipHiddenObjects.value = newValue;
            }
            updateToggleAllExclusionsState();
        };

        cbSkipLocked.onClick = updateToggleAllExclusionsState;
        cbSkipHidden.onClick = updateToggleAllExclusionsState;
        cbSkipSlashSlashLayers.onClick = updateToggleAllExclusionsState;
        cbSkipLockedObjects.onClick = updateToggleAllExclusionsState;
        cbSkipHiddenObjects.onClick = updateToggleAllExclusionsState;
        updateToggleAllExclusionsState();

        var optionsPanel = dlg.add('panel', undefined, getLabel('options'));
        setupPanel(optionsPanel, 6);

        var cbDeleteEmpty = optionsPanel.add('checkbox', undefined, getLabel('deleteEmptyLayers'));
        cbDeleteEmpty.value = true;

        var buttonRow = addButtonRow(dlg);
        var btnCancel = buttonRow.rightGroup.add('button', undefined, getLabel('cancel'), { name: 'cancel' });
        var btnOK = buttonRow.rightGroup.add('button', undefined, getLabel('ok'), { name: 'ok' });
        alignRightOnlyButtonRow(buttonRow);

        addVersionFooter(dlg);
        prepareDialogWindow(dlg, SCRIPT_NAME);
        if (dlg.show() !== 1) {
            return null;
        }

        return {
            skipLockedLayers: cbSkipLocked.value,
            skipHiddenLayers: cbSkipHidden.value,
            skipSlashSlashLayers: cbSkipSlashSlashLayers.value,
            skipLockedObjects: cbSkipLockedObjects.value,
            skipHiddenObjects: cbSkipHiddenObjects.value,
            promoteSublayersToTopLevel: cbPromoteSublayers.value,
            guideMode: rbSeparateGuides.value ? 'separate' : (rbKeepGuidesInCurrentLayer.value ? 'keep' : 'integrate'),
            guideLayerName: normalizeLayerName(etGuideLayerName.text, '_guide'),
            mergedLayerName: etLayerName.text,
            deleteEmptyLayers: cbDeleteEmpty.value,
            reuseExistingMergedLayer: cbReuseExistingMergedLayer.value,
            layerColorValue: etLayerColor.text,
            includeGuidesFromExcludedLayers: cbIncludeGuidesFromExcludedLayers.value
        };
    }

    function getOrCreateMergedLayer(documentRef, mergedLayerName, reuseExistingMergedLayer) {
        var normalizedName = normalizeLayerName(mergedLayerName, '_mergedLayer');
        var mergedLayer = null;

        if (reuseExistingMergedLayer) {
            try {
                mergedLayer = documentRef.layers.getByName(normalizedName);
            } catch (e) {
                mergedLayer = null;
            }
        }

        if (mergedLayer === null) {
            mergedLayer = documentRef.layers.add();
            mergedLayer.name = reuseExistingMergedLayer ? normalizedName : generateUniqueLayerName(documentRef, normalizedName);
        }

        return mergedLayer;
    }

    function normalizeLayerName(layerName, fallbackName) {
        var normalized = layerName == null ? '' : String(layerName).replace(/^\s+|\s+$/g, '');
        return normalized !== '' ? normalized : fallbackName;
    }

    function generateUniqueLayerName(documentRef, baseName) {
        var candidate = baseName;
        var suffix = 2;

        while (layerExistsByName(documentRef, candidate)) {
            candidate = baseName + ' ' + suffix;
            suffix++;
        }

        return candidate;
    }

    function layerExistsByName(documentRef, layerName) {
        try {
            documentRef.layers.getByName(layerName);
            return true;
        } catch (e) {
            return false;
        }
    }

    function clampColorValue(value) {
        var num = parseInt(value, 10);
        if (isNaN(num)) return 0;
        if (num < 0) return 0;
        if (num > 255) return 255;
        return num;
    }

    function parseLayerColorValue(layerColorValue) {
        var defaultColor = [79, 127, 255];
        if (!layerColorValue || layerColorValue === '') {
            return defaultColor;
        }

        var parts = String(layerColorValue).split(',');
        if (parts.length !== 3) {
            return defaultColor;
        }

        return [
            clampColorValue(parts[0]),
            clampColorValue(parts[1]),
            clampColorValue(parts[2])
        ];
    }

    function applyMergedLayerSettings(mergedLayer, layerColorValue) {
        mergedLayer.visible = true;
        mergedLayer.locked = false;
        mergedLayer.printable = true;
        var colorValues = parseLayerColorValue(layerColorValue);
        var customRGBColor = new RGBColor();
        customRGBColor.red = colorValues[0];
        customRGBColor.green = colorValues[1];
        customRGBColor.blue = colorValues[2];
        mergedLayer.color = customRGBColor;
    }

    function main() {
        var documentRef;
        try {
            documentRef = app.activeDocument;
        } catch (error) {
            return;
        }

        var mergedLayerName = "_mergedLayer";
        var hasExistingMergedLayer = false;

        try {
            documentRef.layers.getByName(mergedLayerName);
            hasExistingMergedLayer = true;
        } catch (e) {
            hasExistingMergedLayer = false;
        }

        var options = showOptionsDialog(documentRef, hasExistingMergedLayer);
        if (!options) {
            return;
        }

        mergedLayerName = normalizeLayerName(options.mergedLayerName, '_mergedLayer');

        var stats = createProcessStats();
        var mergedLayer = getOrCreateMergedLayer(documentRef, mergedLayerName, options.reuseExistingMergedLayer);
        applyMergedLayerSettings(mergedLayer, options.layerColorValue);

        var allTopLayers = documentRef.layers;
        for (var i = allTopLayers.length - 1; i >= 0; i--) {
            var currentLayer = allTopLayers[i];
            if (currentLayer === mergedLayer) {
                continue;
            }
            if (isExcludedLayer(currentLayer.name)) {
                continue;
            }
            moveItemsToTargetLayer(currentLayer, mergedLayer, options, stats);
        }

        // 「現在のレイヤーに保持」時は、サブレイヤー直下のガイドを上位レイヤーへ繰り上げる。
        if (options.guideMode === 'keep') {
            hoistGuideItemsFromSublayers(documentRef, stats);
        }

        if (options.promoteSublayersToTopLevel) {
            promoteSublayersToTop(documentRef, mergedLayer, options, stats);
        }

        if (options.guideMode === 'separate') {
            separateGuidesToLayer(documentRef, mergedLayer, options, stats);
        }

        if (options.guideMode === 'separate' && options.includeGuidesFromExcludedLayers) {
            moveGuidesFromExcludedLayers(documentRef, options, stats);
        }

        if (options.deleteEmptyLayers) {
            deleteEmptyLayersRecursively(documentRef, mergedLayer, options, stats);
        }

        var messages = [];
        if (stats.moveFailureCount > 0) {
            messages.push((uiLang === 'ja' ? '移動失敗' : 'Move failures') + ': ' + stats.moveFailureCount);
        }
        if (stats.deleteFailureCount > 0) {
            messages.push((uiLang === 'ja' ? '削除失敗' : 'Delete failures') + ': ' + stats.deleteFailureCount);
        }
        if (stats.visibilityRestoreFailureCount > 0) {
            messages.push((uiLang === 'ja' ? '表示状態の復元失敗' : 'Visibility restore failures') + ': ' + stats.visibilityRestoreFailureCount);
        }
        if (stats.layerLockRestoreFailureCount > 0) {
            messages.push((uiLang === 'ja' ? 'レイヤーロック復元失敗' : 'Layer lock restore failures') + ': ' + stats.layerLockRestoreFailureCount);
        }
        if (stats.itemLockRestoreFailureCount > 0) {
            messages.push((uiLang === 'ja' ? 'オブジェクトロック復元失敗' : 'Item lock restore failures') + ': ' + stats.itemLockRestoreFailureCount);
        }
        if (stats.topLevelPromotionFailureCount > 0) {
            messages.push((uiLang === 'ja' ? '最上位化失敗' : 'Top-level promotion failures') + ': ' + stats.topLevelPromotionFailureCount);
        }
        if (stats.guideSeparationFailureCount > 0) {
            messages.push((uiLang === 'ja' ? 'ガイド分離失敗' : 'Guide separation failures') + ': ' + stats.guideSeparationFailureCount);
        }
        if (stats.parentAccessFailureCount > 0) {
            messages.push((uiLang === 'ja' ? '親レイヤーアクセス失敗' : 'Parent access failures') + ': ' + stats.parentAccessFailureCount);
        }
        if (messages.length > 0) {
            alert(messages.join('\n'));
        }
    }

    function moveGuidesFromExcludedLayers(documentRef, options, stats) {
        var guideLayerName = normalizeLayerName(options.guideLayerName, '_guide');
        var guideLayer = getOrCreateGuideLayer(documentRef, guideLayerName);

        var allTopLayers = documentRef.layers;
        for (var i = allTopLayers.length - 1; i >= 0; i--) {
            var currentLayer = allTopLayers[i];
            if (isExcludedLayer(currentLayer.name)) {
                moveGuideItemsFromLayerRecursive(currentLayer, guideLayer, stats);
            }
        }
    }

    function moveGuideItemsFromLayerRecursive(sourceLayer, destinationLayer, stats) {
        for (var i = sourceLayer.layers.length - 1; i >= 0; i--) {
            moveGuideItemsFromLayerRecursive(sourceLayer.layers[i], destinationLayer, stats);
        }

        var restoreLayerLock = false;
        var restoreVisibility = false;
        try {
            if (sourceLayer.locked) {
                sourceLayer.locked = false;
                restoreLayerLock = true;
            }
            if (!sourceLayer.visible) {
                sourceLayer.visible = true;
                restoreVisibility = true;
            }
        } catch (e) { }

        moveGuideItemsFromLayer(sourceLayer, destinationLayer, stats);

        if (restoreVisibility) {
            try { sourceLayer.visible = false; } catch (e1) {
                if (stats) stats.visibilityRestoreFailureCount++;
            }
        }
        if (restoreLayerLock) {
            try { sourceLayer.locked = true; } catch (e2) {
                if (stats) stats.layerLockRestoreFailureCount++;
            }
        }
    }

    function separateGuidesToLayer(documentRef, mergedLayer, options, stats) {
        var guideLayerName = normalizeLayerName(options.guideLayerName, '_guide');
        var guideLayer = getOrCreateGuideLayer(documentRef, guideLayerName);
        applyMergedLayerSettings(guideLayer, options.layerColorValue);

        moveGuideItemsFromLayer(mergedLayer, guideLayer, stats);
    }

    function getOrCreateGuideLayer(documentRef, guideLayerName) {
        guideLayerName = normalizeLayerName(guideLayerName, '_guide');
        try {
            return documentRef.layers.getByName(guideLayerName);
        } catch (e) {
            var guideLayer = documentRef.layers.add();
            guideLayer.name = guideLayerName;
            return guideLayer;
        }
    }

    function moveGuideItemsFromLayer(sourceLayer, destinationLayer, stats) {
        var pageItems = sourceLayer.pageItems;
        for (var i = pageItems.length - 1; i >= 0; i--) {
            var item = pageItems[i];
            if (item.parent !== sourceLayer) {
                continue;
            }
            if (!isGuideItem(item)) {
                continue;
            }

            var wasLocked = false;
            try {
                wasLocked = item.locked;
                if (wasLocked) {
                    item.locked = false;
                }
                item.move(destinationLayer, ElementPlacement.PLACEATBEGINNING);
            } catch (e) {
                if (stats) {
                    stats.guideSeparationFailureCount++;
                }
            } finally {
                try {
                    if (wasLocked) {
                        item.locked = true;
                    }
                } catch (restoreError) {
                    if (stats) {
                        stats.itemLockRestoreFailureCount++;
                    }
                }
            }
        }
    }

    function isGuideItem(item) {
        if (!item) {
            return false;
        }

        try {
            if (item.guides === true) {
                return true;
            }
        } catch (e) { }

        return false;
    }

    function hoistGuideItemsFromSublayers(documentRef, stats) {
        var topLayers = documentRef.layers;
        for (var i = 0; i < topLayers.length; i++) {
            hoistGuideItemsFromChildLayers(topLayers[i], stats);
        }
    }

    function hoistGuideItemsFromChildLayers(parentLayer, stats) {
        var childLayers = parentLayer.layers;
        for (var i = childLayers.length - 1; i >= 0; i--) {
            var childLayer = childLayers[i];
            hoistGuideItemsFromChildLayers(childLayer, stats);
            moveDirectGuideItemsToLayer(childLayer, parentLayer, stats);
        }
    }

    function moveDirectGuideItemsToLayer(sourceLayer, destinationLayer, stats) {
        var pageItems = sourceLayer.pageItems;
        for (var i = pageItems.length - 1; i >= 0; i--) {
            var item = pageItems[i];
            if (item.parent !== sourceLayer) {
                continue;
            }
            if (!isGuideItem(item)) {
                continue;
            }

            var wasLocked = false;
            try {
                wasLocked = item.locked;
                if (wasLocked) {
                    item.locked = false;
                }
                item.move(destinationLayer, ElementPlacement.PLACEATBEGINNING);
            } catch (e) {
                if (stats) {
                    stats.guideSeparationFailureCount++;
                }
            } finally {
                try {
                    if (wasLocked) {
                        item.locked = true;
                    }
                } catch (restoreError) {
                    if (stats) {
                        stats.itemLockRestoreFailureCount++;
                    }
                }
            }
        }
    }

    /*
     * 指定レイヤー配下を再帰走査し、各レイヤー直下のページアイテムだけを destinationLayer へ移動。
     * Recursively walk sourceLayer and move only the page items directly under each layer to destinationLayer.
     */
    function moveItemsToTargetLayer(sourceLayer, destinationLayer, options, stats) {
        if (sourceLayer === destinationLayer) return false;
        if (options.skipLockedLayers && sourceLayer.locked) return false;
        if (options.skipHiddenLayers && !sourceLayer.visible) return false;
        if (options.skipSlashSlashLayers && isSlashSlashLayer(sourceLayer)) return false;

        var didMove = false;

        var restoreVisibility = false;
        var originalVisibility = true;

        var restoreLayerLock = false;
        var originalLayerLock = false;

        if (!options.skipHiddenLayers && !sourceLayer.visible) {
            try {
                originalVisibility = sourceLayer.visible;
                sourceLayer.visible = true;
                restoreVisibility = true;
            } catch (e0) { }
        }

        if (!options.skipLockedLayers && sourceLayer.locked) {
            try {
                originalLayerLock = sourceLayer.locked;
                sourceLayer.locked = false;
                restoreLayerLock = true;
            } catch (e00) { }
        }

        for (var i = sourceLayer.layers.length - 1; i >= 0; i--) {
            if (moveItemsToTargetLayer(sourceLayer.layers[i], destinationLayer, options, stats)) {
                didMove = true;
            }
        }

        var pageItems = sourceLayer.pageItems;
        for (var j = pageItems.length - 1; j >= 0; j--) {
            var item = pageItems[j];
            if (item.parent !== sourceLayer) {
                continue;
            }

            var wasLocked = false;
            try {
                wasLocked = item.locked;
                if (options.skipLockedObjects && wasLocked) {
                    continue;
                }
                if (shouldSkipHiddenItem(item, options)) {
                    continue;
                }
                if (options.guideMode === 'keep' && isGuideItem(item)) {
                    continue;
                }
                if (wasLocked) item.locked = false;
                item.move(destinationLayer, ElementPlacement.PLACEATBEGINNING);
                didMove = true;
            } catch (error) {
                if (stats) {
                    stats.moveFailureCount++;
                }
                // 移動できない項目は無視 / ignore items that still cannot be moved
            } finally {
                try {
                    if (wasLocked) item.locked = true;
                } catch (e2) {
                    if (stats) {
                        stats.itemLockRestoreFailureCount++;
                    }
                }
            }
        }

        if (restoreVisibility) {
            try {
                sourceLayer.visible = originalVisibility;
            } catch (e3) {
                if (stats) {
                    stats.visibilityRestoreFailureCount++;
                }
            }
        }
        if (restoreLayerLock) {
            try {
                sourceLayer.locked = originalLayerLock;
            } catch (e4) {
                if (stats) {
                    stats.layerLockRestoreFailureCount++;
                }
            }
        }

        return didMove;
    }

    function shouldSkipHiddenItem(item, options) {
        if (!options.skipHiddenObjects) {
            return false;
        }
        if (!item.hidden) {
            return false;
        }
        if (!options.skipHiddenLayers && isHiddenOnlyByLayerVisibility(item)) {
            return false;
        }
        return true;
    }

    function isHiddenOnlyByLayerVisibility(item) {
        var current = item;
        while (current && current.parent) {
            current = current.parent;
            if (current.typename === 'Layer' && !current.visible) {
                return true;
            }
        }
        return false;
    }

    function isSlashSlashLayer(layerRef) {
        if (!layerRef || layerRef.name == null) {
            return false;
        }
        return String(layerRef.name).indexOf('//') === 0;
    }

    /* Exclude-name map for layers (case-insensitive, trimmed) */
    var EXCLUDE = {
        "bg": 1
    };

    /* Check if the layer name is excluded from merging (trim + case-insensitive) */
    function isExcludedLayer(layerName) {
        if (!layerName) return false;
        var key = String(layerName).replace(/^\s+|\s+$/g, '').toLowerCase();
        return EXCLUDE[key] === 1;
    }

    // ==========================
    // 中身が残るサブレイヤーをトップレベルへ移動
    // ==========================
    function promoteSublayersToTop(documentRef, mergedLayer, options, stats) {
        var guard = 0;
        while (guard < 1000) {
            var batch = [];
            collectDirectSublayers(documentRef, batch, mergedLayer, options);
            if (batch.length === 0) {
                break;
            }

            for (var i = 0; i < batch.length; i++) {
                moveLayerToTopLevel(documentRef, batch[i], mergedLayer, stats);
            }
            guard++;
        }
    }

    function collectDirectSublayers(container, resultArray, mergedLayer, options) {
        var layers = container.layers;

        for (var i = layers.length - 1; i >= 0; i--) {
            var currentLayer = layers[i];

            if (currentLayer === mergedLayer) {
                continue;
            }
            if (isExcludedLayer(currentLayer.name)) {
                continue;
            }
            if (options.skipLockedLayers && currentLayer.locked) {
                continue;
            }
            if (options.skipHiddenLayers && !currentLayer.visible) {
                continue;
            }
            if (options.skipSlashSlashLayers && isSlashSlashLayer(currentLayer)) {
                continue;
            }

            if (currentLayer.parent && currentLayer.parent.typename === 'Layer' && layerHasRemainingContent(currentLayer)) {
                resultArray.push(currentLayer);
            }

            if (currentLayer.layers.length > 0) {
                collectDirectSublayers(currentLayer, resultArray, mergedLayer, options);
            }
        }
    }

    function layerHasRemainingContent(layerRef) {
        return hasDirectPageItems(layerRef) || hasDirectGuideItems(layerRef) || layerRef.layers.length > 0;
    }

    function moveLayerToTopLevel(documentRef, layerRef, mergedLayer, stats) {
        if (!layerRef || !layerRef.parent || layerRef.parent.typename !== 'Layer') {
            return;
        }

        var anchor = getTopLevelMoveAnchor(documentRef, mergedLayer, layerRef);
        if (!anchor) {
            return;
        }

        try {
            layerRef.move(anchor, ElementPlacement.PLACEAFTER);
        } catch (e) {
            if (stats) {
                stats.topLevelPromotionFailureCount++;
            }
        }
    }

    function getTopLevelMoveAnchor(documentRef, mergedLayer, movingLayer) {
        var topLayers = documentRef.layers;
        for (var i = topLayers.length - 1; i >= 0; i--) {
            var candidate = topLayers[i];
            if (candidate === movingLayer) {
                continue;
            }
            if (candidate !== mergedLayer) {
                return candidate;
            }
        }
        return mergedLayer || null;
    }

    // ==========================
    // 空レイヤー削除の制御関数 / Control loop for empty-layer deletion
    // - findEmptyLayers() : 現時点で空のレイヤー／サブレイヤーを収集
    // - deleteLayers()    : 収集済みレイヤーを実際に削除
    // - この関数          : 親レイヤーが後から空になるケースに備え、空がなくなるまで反復
    // ==========================
    function deleteEmptyLayersRecursively(documentRef, mergedLayer, options, stats) {
        var guard = 0;
        while (guard < 1000) {
            var emptyLayerList = [];
            findEmptyLayers(documentRef, emptyLayerList, mergedLayer, options);
            if (emptyLayerList.length === 0) {
                break;
            }
            deleteLayers(emptyLayerList, stats);
            guard++;
        }
    }

    // ==========================
    // 空レイヤー収集関数 / Collect empty layers recursively
    // - 削除は行わず、削除候補の収集だけを担当
    // - mergedLayer と除外名レイヤーは対象外
    // - 非表示 / ロック除外はトップレベル・サブレイヤーを問わずここで判定
    // - 子を先に走査し、現時点で空のレイヤーを resultArray に積む
    // ==========================
    function findEmptyLayers(container, resultArray, mergedLayer, options) {
        var layers = container.layers;
        for (var i = 0; i < layers.length; i++) {
            var currentLayer = layers[i];

            if (currentLayer === mergedLayer) {
                continue;
            }
            if (isExcludedLayer(currentLayer.name)) {
                continue;
            }

            var skipCurrentLayerDeletion = false;

            if (options.skipLockedLayers && currentLayer.locked) {
                skipCurrentLayerDeletion = true;
            }
            if (options.skipHiddenLayers && !currentLayer.visible) {
                skipCurrentLayerDeletion = true;
            }
            if (options.skipSlashSlashLayers && isSlashSlashLayer(currentLayer)) {
                skipCurrentLayerDeletion = true;
            }

            if (currentLayer.layers.length > 0) {
                findEmptyLayers(currentLayer, resultArray, mergedLayer, options);
            }

            if (skipCurrentLayerDeletion) {
                continue;
            }

            var hasItems = hasDirectPageItems(currentLayer) || hasDirectGuideItems(currentLayer);
            var hasChildLayers = currentLayer.layers.length > 0;
            if (!hasItems && !hasChildLayers) {
                resultArray.push(currentLayer);
            }
        }
    }

    // 直属アイテム判定専用 / Check only whether the layer itself directly owns pageItems
    // 子サブレイヤー配下のアイテムは含めない。
    function hasDirectPageItems(layerRef) {
        var items = layerRef.pageItems;
        for (var i = 0; i < items.length; i++) {
            if (items[i].parent === layerRef) {
                return true;
            }
        }
        return false;
    }

    function hasDirectGuideItems(layerRef) {
        var items = layerRef.pathItems;
        for (var i = 0; i < items.length; i++) {
            if (items[i].parent === layerRef && isGuideItem(items[i])) {
                return true;
            }
        }
        return false;
    }

    // ==========================
    // 空レイヤー削除実行関数 / Delete listed layers
    // - 収集済みの削除候補だけを削除
    // - 深いサブレイヤーから先に削除
    // - 削除前に親レイヤーを一時的に visible / unlocked にして到達可能にする
    // - 収集ロジックや再試行制御は持たない
    // ==========================
    function deleteLayers(layerArray, stats) {
        var sortedLayers = layerArray.slice(0);
        sortedLayers.sort(function (a, b) {
            return getLayerDepth(b) - getLayerDepth(a);
        });

        for (var i = 0; i < sortedLayers.length; i++) {
            var layerRef = sortedLayers[i];
            var parentStates = null;
            try {
                parentStates = ensureLayerParentsAccessible(layerRef, stats);
                if (!parentStates) {
                    if (stats) {
                        stats.parentAccessFailureCount++;
                    }
                    continue;
                }
                layerRef.visible = true;
                layerRef.locked = false;
                layerRef.remove();
            } catch (e) {
                if (stats) {
                    stats.deleteFailureCount++;
                }
            } finally {
                restoreLayerAccessStates(parentStates, stats);
            }
        }
    }

    function getLayerDepth(layerRef) {
        var depth = 0;
        var current = layerRef;
        while (current && current.parent && current.parent.typename === 'Layer') {
            depth++;
            current = current.parent;
        }
        return depth;
    }

    function ensureLayerParentsAccessible(layerRef, stats) {
        var chain = [];
        var current = layerRef;
        while (current && current.parent && current.parent.typename === 'Layer') {
            current = current.parent;
            chain.unshift(current);
        }

        var states = [];
        for (var i = 0; i < chain.length; i++) {
            try {
                states.push({
                    layer: chain[i],
                    visible: chain[i].visible,
                    locked: chain[i].locked
                });
                chain[i].visible = true;
                chain[i].locked = false;
            } catch (e) {
                restoreLayerAccessStates(states, stats);
                return false;
            }
        }
        return states;
    }

    function restoreLayerAccessStates(states, stats) {
        if (!states || states.length === 0) {
            return;
        }

        for (var i = states.length - 1; i >= 0; i--) {
            try {
                states[i].layer.visible = states[i].visible;
            } catch (e1) {
                if (stats) {
                    stats.visibilityRestoreFailureCount++;
                }
            }

            try {
                states[i].layer.locked = states[i].locked;
            } catch (e2) {
                if (stats) {
                    stats.layerLockRestoreFailureCount++;
                }
            }
        }
    }

    main();

})();
