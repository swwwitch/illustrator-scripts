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
Script-ID=com.swwwitch.illustrator.KPTSketchyPalette
Meta-Default-language=ja
Name=ランダムな変形で手書き・スケッチ風にする
Name[en]=Give the selection a hand-drawn, sketchy look
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.3.12
Release-Date=2026-04-14
Tags=effect,効果
X-com.swwwitch-Script-Name=KPTSketchyPalette
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/KPTSketchyPalette.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/KPTSketchyPalette.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/na808bac430d9
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/KPTSketchyPalette.jsx
Description-BEGIN
[ja]
選択したオブジェクトにランダムな変形を加え、手書き・スケッチ風の見た目に整える常駐パレットです。
変形はすべてライブ効果として適用するため、あとから編集・解除できます。
[en]
A persistent palette that adds random distortion to the selected objects for a hand-drawn, sketchy look.
Everything is applied as live effects, so the result stays editable and removable.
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
    "Version": "1.3.12",
    "Name": "ランダムな変形で手書き・スケッチ風にする",
    "X-com.swwwitch-Script-Name": "KPTSketchyPalette",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/KPTSketchyPalette.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/KPTSketchyPalette.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/na808bac430d9",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/KPTSketchyPalette.jsx"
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

    /*
    常駐エンジンに保持するパレット参照（GC回避・多重起動防止）。
    関数スコープの var は巻き上げで必ず undefined から始まり、再実行のたびに作り直されるため、
    前回のパレットを覚えておけない。$.global に載せてエンジン側に残す
    Palette reference kept alive in the persistent engine (prevents GC and double launch).
    A function-scoped var is hoisted as undefined and rebuilt on every run, so it cannot
    remember the previous palette; keep it on $.global instead
    */
    var PALETTE_GLOBAL_KEY = "__KPTSketchyPaletteWindow";

    /* 常駐エンジンが保持しているパレットを取得 / Get the palette kept by the persistent engine */
    function getKeptPalette() {
        return $.global[PALETTE_GLOBAL_KEY] || null;
    }

    /* 常駐エンジンが保持するパレットを差し替え / Replace the palette kept by the persistent engine */
    function keepPalette(targetWindow) {
        $.global[PALETTE_GLOBAL_KEY] = targetWindow;
    }

    // =========================================
    // DOM操作 worker / DOM workers (run in the main engine)
    // =========================================
    /*
    以下の wk* 関数は BridgeTalk でメインエンジンへ送られます。
    行コメントは使わず、必ずセミコロンで文を終えてください（toString で改行が失われるため）。
    The wk* functions below are sent to the main engine through BridgeTalk.
    Never use line comments and always terminate statements with a semicolon,
    because toString() may collapse the newlines.
    */

    /* ランダムな小数を返す / Return a random decimal in the range */
    function wkRandomBetween(minValue, maxValue) {
        return minValue + Math.random() * (maxValue - minValue);
    }

    /* ライブ効果を適用（失敗時は無視） / Apply a live effect, ignoring failures */
    function wkApplyEffectXml(targetItem, effectXml) {
        try {
            targetItem.applyEffect(effectXml);
        } catch (e) {}
    }

    /* ラフ効果のXMLを生成 / Build the Roughen effect XML */
    function wkBuildRoughenEffectXml(sizePercent, detailPerInch, roundness) {
        return '<LiveEffect name="Adobe Roughen"><Dict data="' +
            'R asiz ' + sizePercent +
            ' R size ' + sizePercent +
            ' R absoluteness 0' +
            ' R dtal ' + detailPerInch +
            ' R roundness ' + roundness +
            ' "/></LiveEffect>';
    }

    /* 角を丸くする効果のXMLを生成 / Build the Round Corners effect XML */
    function wkBuildRoundCornersEffectXml(radiusPoint) {
        return '<LiveEffect name="Adobe Round Corners"><Dict data="R radius ' + radiusPoint + ' "/></LiveEffect>';
    }

    /* パスのオフセット効果のXMLを生成 / Build the Offset Path effect XML */
    function wkBuildOffsetPathEffectXml(offsetPoint, joinType, miterLimit) {
        return '<LiveEffect name="Adobe Offset Path"><Dict data="' +
            'R ofst ' + offsetPoint +
            ' I jntp ' + joinType +
            ' R mlim ' + miterLimit +
            ' "/></LiveEffect>';
    }

    /* 変形効果のXMLを生成 / Build the Transform effect XML */
    function wkBuildTransformEffectXml(scalePercent, moveHorizontalPoint, moveVerticalPoint, rotateDegrees) {
        return '<LiveEffect name="Adobe Transform"><Dict data="' +
            'R scaleH_Percent ' + scalePercent +
            ' R scaleV_Percent ' + scalePercent +
            ' R scaleH_Factor ' + (scalePercent / 100) +
            ' R scaleV_Factor ' + (scalePercent / 100) +
            ' R moveH_Pts ' + moveHorizontalPoint +
            ' R moveV_Pts ' + (-moveVerticalPoint) +
            ' R rotate_Degrees ' + rotateDegrees +
            ' R rotate_Radians ' + (rotateDegrees * Math.PI / 180) +
            ' I numCopies 0' +
            ' I pinPoint 4' +
            ' B scaleLines 1' +
            ' B transformPatterns 1' +
            ' B transformObjects 1' +
            ' B reflectX 0' +
            ' B reflectY 0' +
            ' B randomize 0' +
            ' "/></LiveEffect>';
    }

    /* 表示される塗りと線の両方を持つか（分離可能か） / Whether the object has both a visible fill and stroke */
    function wkCanSplitFillStroke(pageItem) {
        try {
            return !!(pageItem.filled && pageItem.fillColor && pageItem.fillColor.typename !== "NoColor" &&
                pageItem.stroked && pageItem.strokeColor && pageItem.strokeColor.typename !== "NoColor");
        } catch (e) {
            return false;
        }
    }

    /* クリッピングパスか / Whether the item is a clipping path */
    function wkIsClippingPathItem(pageItem) {
        return !!(pageItem && pageItem.typename === "PathItem" && pageItem.clipping);
    }

    /* グループを展開して処理対象を集める / Collect processable items, expanding groups */
    function wkCollectTargetItems(pageItem, collectedItems) {
        if (!pageItem) {
            return;
        }
        if (pageItem.typename === "GroupItem") {
            for (var i = 0; i < pageItem.pageItems.length; i++) {
                var childItem = pageItem.pageItems[i];
                if (childItem.parent === pageItem) {
                    wkCollectTargetItems(childItem, collectedItems);
                }
            }
            return;
        }
        if (!wkIsClippingPathItem(pageItem)) {
            collectedItems.push(pageItem);
        }
    }

    /* 選択範囲から処理対象を取得 / Get the processing targets from the selection */
    function wkGetTargetItems(targetDoc, expandsGroups) {
        var targetItems = [];
        if (!targetDoc.selection || targetDoc.selection.length === 0) {
            return targetItems;
        }
        for (var i = 0; i < targetDoc.selection.length; i++) {
            var selectedItem = targetDoc.selection[i];
            /* a text selection is a TextRange without [i] */
            if (!selectedItem) {
                continue;
            }
            if (expandsGroups) {
                wkCollectTargetItems(selectedItem, targetItems);
            } else if (!wkIsClippingPathItem(selectedItem)) {
                targetItems.push(selectedItem);
            }
        }
        return targetItems;
    }

    /*
    選択中のオブジェクトを配列に控える（selection は都度作られるため実体を保持）
    Snapshot the selected items into a plain array, since selection is rebuilt on each access
    */
    function wkSnapshotSelection(targetDoc) {
        var savedItems = [];
        for (var i = 0; i < targetDoc.selection.length; i++) {
            savedItems.push(targetDoc.selection[i]);
        }
        return savedItems;
    }

    /*
    控えておいた選択を復元する。複製・移動・グループ化で選択がずれるのを防ぐ
    Restore a snapshotted selection, undoing the drift caused by duplicate/move/group
    */
    function wkRestoreSelection(targetDoc, savedItems) {
        targetDoc.selection = null;
        /* ロック・非表示のオブジェクトは選択の代入で例外になる / locked or hidden items throw on selection */
        for (var i = 0; i < savedItems.length; i++) {
            try {
                savedItems[i].selected = true;
            } catch (e) {}
        }
    }

    /* 展開できる選択か（複数選択、またはグループ） / Whether the selection can be expanded */
    function wkHasExpandableSelection(targetDoc) {
        if (targetDoc.selection.length > 1) {
            return true;
        }
        /* 文字選択中の selection は TextRange で [0] が無い / a text selection is a TextRange without [0] */
        return targetDoc.selection.length === 1 && !!targetDoc.selection[0] && targetDoc.selection[0].typename === "GroupItem";
    }

    /* 分離できるオブジェクトが含まれるか / Whether the selection contains a splittable object */
    function wkHasSplittableTargetItem(targetDoc, expandsGroups) {
        var targetItems = wkGetTargetItems(targetDoc, expandsGroups);
        for (var i = 0; i < targetItems.length; i++) {
            if (wkCanSplitFillStroke(targetItems[i])) {
                return true;
            }
        }
        return false;
    }

    /* クリッピンググループの中にあるか（レイヤーまでさかのぼる） / Whether the item lives inside a clipping group, walking up to the layer */
    function wkIsInsideClippingGroup(pageItem) {
        for (var parentItem = pageItem.parent; parentItem && parentItem.typename !== "Layer"; parentItem = parentItem.parent) {
            if (parentItem.typename === "GroupItem" && parentItem.clipped) {
                return true;
            }
        }
        return false;
    }

    /* 塗りと線を2つのオブジェクトに分離 / Split fill and stroke into two objects */
    function wkSplitIntoStrokeCopy(pageItem) {
        var strokeCopy = null;
        try {
            strokeCopy = pageItem.duplicate(pageItem, ElementPlacement.PLACEBEFORE);
            pageItem.stroked = false;
            strokeCopy.filled = false;
        } catch (e) {
            return null;
        }
        return strokeCopy;
    }

    /* 分離した塗りと線をグループにまとめ、作ったグループを返す（失敗は null）/ Group the separated fill and stroke; return the new group (null on failure) */
    function wkGroupFillAndStroke(fillItem, strokeCopy) {
        var wrapperGroup = null;
        try {
            wrapperGroup = fillItem.parent.groupItems.add();
            wrapperGroup.move(fillItem, ElementPlacement.PLACEBEFORE);
            strokeCopy.move(wrapperGroup, ElementPlacement.PLACEATEND);
            fillItem.move(wrapperGroup, ElementPlacement.PLACEATEND);
        } catch (e) {}
        return wrapperGroup;
    }

    /* 1オブジェクトに効果を重ねて適用 / Apply the whole effect stack to a single object */
    function wkApplyEffectStack(targetItem, effectOptions) {
        if (effectOptions.radiusPoint > 0) {
            wkApplyEffectXml(targetItem, wkBuildRoundCornersEffectXml(effectOptions.radiusPoint));
        }
        if (effectOptions.offsetPoint !== 0) {
            wkApplyEffectXml(targetItem, wkBuildOffsetPathEffectXml(-effectOptions.offsetPoint, effectOptions.joinType, effectOptions.miterLimit));
            wkApplyEffectXml(targetItem, wkBuildOffsetPathEffectXml(effectOptions.offsetPoint, effectOptions.joinType, effectOptions.miterLimit));
        }
        if (effectOptions.usesTransform) {
            wkApplyEffectXml(targetItem, wkBuildTransformEffectXml(
                wkRandomBetween(100 - effectOptions.scaleRange, 100 + effectOptions.scaleRange),
                wkRandomBetween(-effectOptions.movePoint, effectOptions.movePoint),
                wkRandomBetween(-effectOptions.movePoint, effectOptions.movePoint),
                wkRandomBetween(-effectOptions.rotateRange, effectOptions.rotateRange)));
        }
        if (effectOptions.usesDistort) {
            wkApplyEffectXml(targetItem, wkBuildRoughenEffectXml(effectOptions.distortSize, effectOptions.distortDetail, effectOptions.roundness));
        }
        if (effectOptions.usesJagged) {
            wkApplyEffectXml(targetItem, wkBuildRoughenEffectXml(effectOptions.jaggedSize, effectOptions.jaggedDetail, effectOptions.roundness));
        }
    }

    /*
    対象すべてに効果を適用（必要なら塗り／線を分離）。分離で作った線のコピーとグループは createdItems に足す
    Apply the effects to every target, splitting fill and stroke when asked; the stroke copies and groups
    made along the way are added to createdItems
    */
    function wkApplyToTargetItems(targetItems, effectOptions, createdItems) {
        for (var i = 0; i < targetItems.length; i++) {
            var targetItem = targetItems[i];
            var strokeCopy = null;
            if (effectOptions.splitsFillStroke && wkCanSplitFillStroke(targetItem)) {
                strokeCopy = wkSplitIntoStrokeCopy(targetItem);
                if (strokeCopy) {
                    createdItems.push(strokeCopy);
                }
            }
            wkApplyEffectStack(targetItem, effectOptions);
            if (strokeCopy) {
                wkApplyEffectStack(strokeCopy, effectOptions);
                if (effectOptions.groupsAtEnd && !wkIsInsideClippingGroup(targetItem)) {
                    var wrapperGroup = wkGroupFillAndStroke(targetItem, strokeCopy);
                    if (wrapperGroup) {
                        createdItems.push(wrapperGroup);
                    }
                }
            }
        }
    }

    /*
    UIの有効・無効に使う選択状態を "|分離可否|展開可否" の形で返す
    Return the selection state used for UI enabling, as "|canSplit|canExpand"
    */
    function wkSelectionStateSuffix(targetDoc, expandsGroups) {
        var canSplit = wkHasSplittableTargetItem(targetDoc, expandsGroups) ? "1" : "0";
        var canExpand = wkHasExpandableSelection(targetDoc) ? "1" : "0";
        return "|" + canSplit + "|" + canExpand;
    }

    /* 選択状態だけを取得 / Read the selection state only */
    function wkGetSelectionState(expandsGroups) {
        try {
            if (app.documents.length === 0) {
                return "NODOC";
            }
            var targetDoc = app.activeDocument;
            /* treat a text selection made with the Type tool as no object selection */
            if (targetDoc.selection.length === 0 || targetDoc.selection.typename === "TextRange") {
                return "NOSEL";
            }
            return "OK" + wkSelectionStateSuffix(targetDoc, expandsGroups);
        } catch (e) {
            return "ERR:" + e;
        }
    }

    /* 参照が生きているか（削除済みの参照は読んだ時点で例外）/ Whether a DOM reference is still alive (a removed one throws when read) */
    function wkIsItemAlive(pageItem) {
        try {
            return !!pageItem.typename;
        } catch (e) {
            return false;
        }
    }

    /*
    作り直し待ちの結果の控え（メインエンジンの $.global）を返す。キーは worker の中に直接書く（パレット側の定数は届かない）
    Return the pending-result record kept in the main engine's $.global (the key is inline; palette constants are not sent)
    */
    function wkGetPreviewState() {
        return $.global.__KPTSketchyPreview || null;
    }

    /*
    選択が控えた結果のままか（同じドキュメントで、同じオブジェクトだけを選んでいる）
    Whether the selection is still the recorded result (same document, the same objects only)
    */
    function wkIsSelectionOnPreview(previewState) {
        try {
            if (app.documents.length === 0 || app.activeDocument !== previewState.doc) {
                return false;
            }
            var currentSelection = app.activeDocument.selection;
            if (!currentSelection || currentSelection.length !== previewState.selectedItems.length) {
                return false;
            }
            for (var i = 0; i < currentSelection.length; i++) {
                var found = false;
                for (var j = 0; j < previewState.selectedItems.length; j++) {
                    if (currentSelection[i] === previewState.selectedItems[j]) {
                        found = true;
                        break;
                    }
                }
                if (!found) {
                    return false;
                }
            }
            return true;
        } catch (e) {
            return false;
        }
    }

    /*
    結果を捨てて元に戻す（作った物を消し、隠した元を表示して選び直す）
    Discard the result: remove what it created, show the hidden originals and select them again
    */
    function wkDiscardPreview(previewState) {
        $.global.__KPTSketchyPreview = null;
        var createdItems = previewState.createdItems.concat(previewState.duplicatedItems);
        var shownItems = [];
        var i;
        for (i = 0; i < createdItems.length; i++) {
            if (wkIsItemAlive(createdItems[i])) {
                try {
                    createdItems[i].remove();
                } catch (eRemove) {}
            }
        }
        for (i = 0; i < previewState.hiddenItems.length; i++) {
            if (wkIsItemAlive(previewState.hiddenItems[i])) {
                try {
                    previewState.hiddenItems[i].hidden = false;
                    shownItems.push(previewState.hiddenItems[i]);
                } catch (eShow) {}
            }
        }
        try {
            wkRestoreSelection(previewState.doc, shownItems.concat(previewState.keptItems));
        } catch (eSelect) {}
    }

    /*
    結果を確定する（隠しておいた元を消し、作った結果を残す）。パレットから離れたとき・閉じたときに呼ぶ
    Commit the result: delete the hidden originals and keep what was made; called when leaving or closing the palette
    */
    function wkCommitPreview() {
        var previewState = wkGetPreviewState();
        $.global.__KPTSketchyPreview = null;
        if (!previewState) {
            return "NONE";
        }
        for (var i = 0; i < previewState.hiddenItems.length; i++) {
            var hiddenItem = previewState.hiddenItems[i];
            /* Only delete an original that is still hidden (Show All would have made it the user's again). */
            if (wkIsItemAlive(hiddenItem) && hiddenItem.hidden === true) {
                try {
                    hiddenItem.remove();
                } catch (eRemove) {}
            }
        }
        return "OK";
    }

    /*
    選択オブジェクトへランダム変形を適用する。app.undo() は使わず、選択を複製して元を一時的に隠し、複製に適用する
    （作り直しで利用者の操作を取り消さないため）。選択が前の結果のままなら、それを捨てて元から作り直す。
    選択が変わっていれば前の結果を確定してから、いまの選択に適用する
    Apply the randomized effects. Instead of app.undo(), the selection is duplicated, the originals are hidden for
    the moment and the duplicates are changed, so a rebuild never reverts the user's own edits. While the previous
    result is still selected it is discarded and rebuilt from the originals; otherwise it is committed first
    */
    function wkApplyEffects(effectOptions) {
        try {
            if (app.documents.length === 0) {
                return "NODOC";
            }
            var previousState = wkGetPreviewState();
            if (previousState) {
                if (wkIsSelectionOnPreview(previousState)) {
                    wkDiscardPreview(previousState);
                } else {
                    wkCommitPreview();
                }
            }
            var targetDoc = app.activeDocument;
            /* treat a text selection made with the Type tool as no object selection */
            if (targetDoc.selection.length === 0 || targetDoc.selection.typename === "TextRange") {
                return "NOSEL";
            }
            if (wkGetTargetItems(targetDoc, effectOptions.expandsGroups).length === 0) {
                return "NOTARGET";
            }
            /*
            分離すると元オブジェクトの線が外れ、分離可能と判定されなくなるため、
            UIへ返す選択状態は適用前に採取しておく
            Splitting clears the original's stroke, so the state reported to the UI
            must be captured before the effects are applied
            */
            var stateSuffix = wkSelectionStateSuffix(targetDoc, effectOptions.expandsGroups);
            var originalSelection = wkSnapshotSelection(targetDoc);
            var hiddenItems = [];
            var keptItems = [];
            var duplicatedItems = [];
            var i;
            /* Duplicate everything first, then hide: a duplicate inherits the hidden state of its source. */
            for (i = 0; i < originalSelection.length; i++) {
                if (wkIsClippingPathItem(originalSelection[i])) {
                    keptItems.push(originalSelection[i]);
                    continue;
                }
                try {
                    duplicatedItems.push(originalSelection[i].duplicate(originalSelection[i], ElementPlacement.PLACEBEFORE));
                    hiddenItems.push(originalSelection[i]);
                } catch (eDuplicate) {
                    for (var k = 0; k < duplicatedItems.length; k++) {
                        try {
                            duplicatedItems[k].remove();
                        } catch (eRemove) {}
                    }
                    app.redraw();
                    return "ERR:" + eDuplicate;
                }
            }
            for (i = 0; i < hiddenItems.length; i++) {
                hiddenItems[i].hidden = true;
            }
            var previewState = {
                doc: targetDoc,
                hiddenItems: hiddenItems,
                keptItems: keptItems,
                duplicatedItems: duplicatedItems,
                createdItems: [],
                selectedItems: []
            };
            $.global.__KPTSketchyPreview = previewState;
            /*
            複製・移動・グループ化は選択を動かす。次回の作り直しも同じ選択を対象にするため、
            複製を選んだ状態を控えて最後に戻す
            Duplicating, moving and grouping all shift the selection; select the duplicates,
            keep that list and restore it at the end so the next rebuild sees the same objects
            */
            var previewSelection = duplicatedItems.concat(keptItems);
            wkRestoreSelection(targetDoc, previewSelection);
            wkApplyToTargetItems(wkGetTargetItems(targetDoc, effectOptions.expandsGroups), effectOptions, previewState.createdItems);
            wkRestoreSelection(targetDoc, previewSelection);
            previewState.selectedItems = wkSnapshotSelection(targetDoc);
            app.redraw();
            return "OK" + stateSuffix;
        } catch (e) {
            var failedState = wkGetPreviewState();
            if (failedState) {
                wkDiscardPreview(failedState);
            }
            return "ERR:" + e;
        }
    }

    /*
    送信する worker 関数の一覧（追加漏れ防止のためここに全登録）
    Every worker function to be sent; register new ones here so none is forgotten
    */
    var WORKER_FUNCTIONS = [
        wkRandomBetween,
        wkApplyEffectXml,
        wkBuildRoughenEffectXml,
        wkBuildRoundCornersEffectXml,
        wkBuildOffsetPathEffectXml,
        wkBuildTransformEffectXml,
        wkCanSplitFillStroke,
        wkIsClippingPathItem,
        wkCollectTargetItems,
        wkGetTargetItems,
        wkSnapshotSelection,
        wkRestoreSelection,
        wkHasExpandableSelection,
        wkHasSplittableTargetItem,
        wkIsInsideClippingGroup,
        wkSplitIntoStrokeCopy,
        wkGroupFillAndStroke,
        wkApplyEffectStack,
        wkApplyToTargetItems,
        wkSelectionStateSuffix,
        wkGetSelectionState,
        wkIsItemAlive,
        wkGetPreviewState,
        wkIsSelectionOnPreview,
        wkDiscardPreview,
        wkCommitPreview,
        wkApplyEffects
    ];

    // =========================================
    // ユーザー設定 / User settings
    // =========================================

    /* 入力欄の初期値 / Default values for the input fields */
    var DEFAULT_FIELD_VALUES = {
        scale: "3", /* スケールの振れ幅（%）/ scale range (%) */
        move: "0", /* 移動の振れ幅（現在の単位）/ move range (current unit) */
        rotate: "1.5", /* 回転の振れ幅（度）/ rotation range (deg) */
        radius: "1", /* 角丸の半径（現在の単位）/ corner radius (current unit) */
        offset: "1", /* オフセット量（現在の単位）/ offset amount (current unit) */
        jaggedSize: "0.3", /* ギザギザのサイズ（%）/ jagged size (%) */
        jaggedDetail: "20", /* ギザギザの詳細（/inch）/ jagged detail (per inch) */
        distortSize: "2", /* 歪曲のサイズ（%）/ distortion size (%) */
        distortDetail: "4" /* 歪曲の詳細（/inch）/ distortion detail (per inch) */
    };

    /* チェックボックスの初期状態 / Default checkbox states */
    var INITIAL_CHECKBOX_STATES = {
        applyEach: true, /* グループ内を個別に処理 / process group items individually */
        scale: true, /* スケール / scale */
        move: false, /* 移動 / move */
        rotate: true, /* 回転 / rotate */
        radius: true, /* 角を丸くする / round corners */
        offset: false, /* オフセット / offset path */
        jagged: true, /* ラフ効果：ギザギザ / roughen: jagged */
        distort: false /* ラフ効果：歪曲 / roughen: distortion */
    };

    var OFFSET_JOIN_TYPE = 0; /* オフセットの角の形状 0:マイター 1:ラウンド 2:ベベル / offset join 0:miter 1:round 2:bevel */
    var OFFSET_MITER_LIMIT = 4; /* オフセットのマイター制限（長さではなく比率。Illustratorの既定値）/ offset miter limit (a ratio, not a length; Illustrator's default) */
    var ROUGHEN_ROUNDNESS = 1; /* ラフ効果の丸み 0:直線的 1:滑らか / roughen roundness 0:corner 1:smooth */
    var ROUGHEN_DETAIL_MIN = 1; /* ラフ効果の詳細の下限 / minimum roughen detail */
    var BRIDGE_TIMEOUT_SEC = 10; /* BridgeTalk の同期待ち時間（秒）/ synchronous BridgeTalk timeout (sec) */
    var DEACTIVATE_GUARD_MS = 500; /* BridgeTalk 直後の deactivate を無視する時間（ミリ秒）/ ignore deactivate for this long after a BridgeTalk call (ms) */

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

    /* 日英ラベル定義 / Japanese-English label definitions */
    var LABELS = {
        dialog: {
            title: { ja: "手書き・スケッチ風", en: "Hand-drawn / Sketchy Look" }
        },
        panel: {
            target: { ja: "適用対象", en: "Apply to" },
            transform: { ja: "ランダム変形", en: "Random transform" },
            corner: { ja: "角丸・オフセット", en: "Corners & Offset" },
            /*
            Illustratorの［ラフ］で「ギザギザ」はポイントの形状（丸く⇔ギザギザ）を指す。
            本スクリプトは丸く固定で、2つのパネルの違いはサイズと詳細の大小なので、その差で呼び分ける
            In Illustrator's Roughen, "Jagged" names the point option (Smooth vs Corner).
            This script pins it to Smooth, so the two panels differ only in size and detail
            */
            jagged: { ja: "ラフ：細かい揺れ", en: "Roughen: Fine" },
            distort: { ja: "ラフ：大きなうねり", en: "Roughen: Coarse" }
        },
        checkbox: {
            applyEach: { ja: "グループ内を個別に処理", en: "Process group items individually" },
            groupAtEnd: { ja: "分離後にグループ化", en: "Group after split" },
            radius: { ja: "角丸", en: "Round corners" },
            offset: { ja: "パスのオフセット", en: "Offset path" },
            enable: { ja: "有効", en: "Enable" }
        },
        radio: {
            splitFillStroke: { ja: "塗りと線を分離", en: "Split fill and stroke" },
            keepFillStroke: { ja: "分離しない", en: "Keep as is" }
        },
        fieldLabel: {
            scale: { ja: "倍率", en: "Scale" },
            move: { ja: "移動", en: "Move" },
            rotate: { ja: "回転", en: "Rotate" },
            size: { ja: "サイズ", en: "Size" },
            detail: { ja: "詳細", en: "Detail" }
        },
        button: {
            toggleAll: { ja: "まとめて切替", en: "Toggle all" },
            reroll: { ja: "振り直す", en: "Reroll" }
        },
        unit: {
            percent: { ja: "%", en: "%" },
            degree: { ja: "°", en: "°" },
            perInch: { ja: "/インチ", en: "/inch" }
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
            applyEach: {
                ja: "選択したグループを展開し、中の各オブジェクトに個別の乱数で適用します。\nOFF にするとグループ全体をひとつのオブジェクトとして扱います。\nグループまたは複数のオブジェクトを選択すると有効になります。",
                en: "Expands the selected groups and applies an individual random value to each child.\nWhen off, each group is treated as a single object.\nAvailable when a group or several objects are selected."
            },
            splitFillStroke: {
                ja: "塗りと線を別々のオブジェクトに分け、それぞれに違う乱数を適用します。\n手描きの「線がはみ出た」印象になります。\n塗りと線の両方を持つオブジェクトを選択すると有効になります。",
                en: "Separates fill and stroke into two objects and randomizes them independently,\nwhich mimics a hand-drawn outline that overshoots the fill.\nAvailable when the selection has an object with both a fill and a stroke."
            },
            keepFillStroke: { ja: "塗りと線を分けずに、そのまま適用します。", en: "Applies the effects without separating fill and stroke." },
            groupAtEnd: { ja: "分離した塗りと線をグループにまとめます。", en: "Groups the separated fill and stroke objects." },
            scale: {
                ja: "±この値の範囲で拡大・縮小します。\n↑↓キーでも増減（shift で10の倍数へ、option で0.1ずつ）",
                en: "Scales randomly within plus/minus this value.\nUp/Down keys also step the value (Shift snaps to 10s, Option steps by 0.1)."
            },
            move: {
                ja: "±この値の範囲で水平・垂直に移動します。\n↑↓キーでも増減（shift で10の倍数へ、option で0.1ずつ）",
                en: "Moves randomly within plus/minus this value.\nUp/Down keys also step the value (Shift snaps to 10s, Option steps by 0.1)."
            },
            rotate: {
                ja: "±この値の範囲で回転します。\n↑↓キーでも増減（shift で10の倍数へ、option で0.1ずつ）",
                en: "Rotates randomly within plus/minus this value.\nUp/Down keys also step the value (Shift snaps to 10s, Option steps by 0.1)."
            },
            toggleAll: { ja: "倍率・移動・回転をまとめて切り替えます。", en: "Turns Scale, Move and Rotate on or off together." },
            radius: {
                ja: "［角を丸くする］効果で角の尖りをやわらげます。\n↑↓キーでも増減（shift で10の倍数へ、option で0.1ずつ）",
                en: "Softens sharp corners with the Round Corners effect.\nUp/Down keys also step the value (Shift snaps to 10s, Option steps by 0.1)."
            },
            offset: {
                ja: "［パスのオフセット］を負・正の順に適用し、細かなノイズを削って形を整えます。\n↑↓キーでも増減（shift で10の倍数へ、option で0.1ずつ）",
                en: "Applies Offset Path negatively then positively to smooth away small bumps.\nUp/Down keys also step the value (Shift snaps to 10s, Option steps by 0.1)."
            },
            jagged: { ja: "輪郭を細かく震わせ、ペンで描いたような線にします。", en: "Adds fine jitter to the outline for a pen-drawn look." },
            distort: { ja: "輪郭を大きくうねらせ、形そのものを崩します。", en: "Warps the outline on a larger scale to distort the shape itself." },
            size: {
                ja: "オブジェクトのサイズに対する変形量（%）。\n↑↓キーでも増減（shift で10の倍数へ、option で0.1ずつ）",
                en: "Amount of distortion relative to the object size (%).\nUp/Down keys also step the value (Shift snaps to 10s, Option steps by 0.1)."
            },
            detail: {
                ja: "1インチあたりのアンカーポイント数。大きいほど細かくなります。\n↑↓キーでも増減（shift で10の倍数へ）",
                en: "Anchor points per inch. Higher values give a finer result.\nUp/Down keys also step the value (Shift snaps to 10s)."
            },
            reroll: {
                ja: "乱数を振り直してプレビューを作り直します。\nパレットから離れると、その時点の結果が確定します。",
                en: "Rerolls the random values and rebuilds the preview.\nLeaving the palette finalizes the current result."
            }
        },
        status: {
            ready: { ja: "オブジェクトを選択すると適用されます。", en: "Select an object and the effects are applied." },
            applied: { ja: "適用しました。値を変えると作り直します。", en: "Applied. Changing a value rebuilds it." },
            busy: { ja: "処理中です。", en: "Working..." },
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No document is open." },
            noSelection: { ja: "オブジェクトを選択してください。", en: "Please select an object." },
            noTarget: { ja: "処理できるオブジェクトがありません。", en: "There is no object that can be processed." },
            invalidNumber: { ja: "数値入力が不正です。", en: "One or more numeric values are invalid." },
            timeout: { ja: "応答がありません。処理を中止しました。", en: "No response. The operation was cancelled." },
            error: { ja: "エラー", en: "Error" }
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

    /* 振れ幅であることを示す接頭辞 / Prefix marking a value as a plus-minus range */
    var RANGE_PREFIX = "\u00b1";

    // =========================================
    // BridgeTalk 委譲 / BridgeTalk delegation
    // =========================================

    var isEngineCallBusy = false; /* 再入防止 / re-entrancy guard */

    /*
    BridgeTalk の往復でパレットが一時的にフォーカスを失うことがある。
    その onDeactivate は isEngineCallBusy を戻した後に配送される場合があり、
    ユーザー操作による離脱と区別できないため、直後の一定時間は無視する。
    A BridgeTalk round trip can make the palette lose focus briefly. That
    onDeactivate is sometimes delivered after isEngineCallBusy has been cleared, and it is
    indistinguishable from the user leaving, so ignore it for a short while.
    */
    var engineCallEndTime = 0;

    /* 現在時刻をミリ秒で取得 / Current time in milliseconds */
    function nowMilliseconds() {
        return (new Date()).getTime();
    }

    /*
    worker 関数群をソース文字列に連結
    Concatenate the worker functions into one source string
    */
    function buildWorkerSource() {
        var sourceParts = [];

        for (var i = 0; i < WORKER_FUNCTIONS.length; i++) {
            sourceParts.push(WORKER_FUNCTIONS[i].toString());
        }
        return sourceParts.join("\n");
    }

    /*
    数値・真偽値だけのオプションをソース表現に変換
    Serialize a numbers-and-booleans option object into a source literal
    */
    function serializeEffectOptions(effectOptions) {
        var optionParts = [];

        for (var optionKey in effectOptions) {
            if (effectOptions.hasOwnProperty(optionKey)) {
                var optionValue = effectOptions[optionKey];
                optionParts.push(optionKey + ":" +
                    ((typeof optionValue === "boolean") ? (optionValue ? "true" : "false") : String(optionValue)));
            }
        }
        return "{" + optionParts.join(",") + "}";
    }

    /*
    worker をメインエンジンで同期実行し、戻り値のマーカー文字列を返す
    Run a worker call in the main engine synchronously and return its marker string
    */
    function callMainEngine(callExpression) {
        var payload = buildWorkerSource() + "\n" + callExpression + ";";
        var bridgeResult = { value: null, done: false };
        var bridgeMessage = new BridgeTalk();

        bridgeMessage.target = BridgeTalk.appSpecifier;
        bridgeMessage.body = 'eval(decodeURIComponent("' + encodeURIComponent(payload) + '"));';

        bridgeMessage.onResult = function(resultMessage) {
            bridgeResult.value = String(resultMessage.body);
            bridgeResult.done = true;
        };
        bridgeMessage.onError = function(errorMessage) {
            bridgeResult.value = "ERR:" + String(errorMessage.body);
            bridgeResult.done = true;
        };
        bridgeMessage.onTimeout = function() {
            bridgeResult.value = "TIMEOUT";
            bridgeResult.done = true;
        };

        var sendError = null;
        try {
            bridgeMessage.send(BRIDGE_TIMEOUT_SEC);
        } catch (e) {
            sendError = e;
        }
        engineCallEndTime = nowMilliseconds();

        /*
        送信前に失敗している＝ドキュメントは無傷。ERR とは区別して返す
        The call never left the palette, so the document is untouched; report it apart from ERR
        */
        if (sendError !== null) {
            return "NOTSENT:" + sendError;
        }
        return bridgeResult.done ? bridgeResult.value : "TIMEOUT";
    }

    /*
    worker をメインエンジンへ送り、結果を待たない（パレットから離れたとき・閉じるとき用。
    onClose などの中で完了待ちの send(秒数) を送ると、閉じない・止まることがあるため）
    Send a worker call to the main engine without waiting (for leaving or closing the palette;
    a blocking send(seconds) inside onClose and the like can keep the window from closing)
    */
    function callMainEngineWithoutWaiting(callExpression) {
        try {
            var bridgeMessage = new BridgeTalk();
            bridgeMessage.target = BridgeTalk.appSpecifier;
            bridgeMessage.body = 'eval(decodeURIComponent("' + encodeURIComponent(buildWorkerSource() + "\n" + callExpression + ";") + '"));';
            bridgeMessage.send();
        } catch (e) {}
    }

    // =========================================
    // 状態とUI参照 / State and UI references
    // =========================================

    /*
    確定していない結果がメインエンジンに残っているかもしれないか（離れたとき・閉じたときに確定を送る）
    Whether an uncommitted result may be left in the main engine (a commit is sent when leaving or closing)
    */
    var hasPendingResult = false;

    var applyEachCheckbox, splitFillStrokeRadio, keepFillStrokeRadio, groupAtEndCheckbox;
    var scaleRow, moveRow, rotateRow;
    var radiusRow, offsetRow;
    /*
    パレットを作ったときの定規の単位。表示する単位と換算に同じものを使う（途中で環境設定を変えても表示と換算がずれない）
    Ruler unit captured when the palette is built; the unit labels and the conversion both use it, so they stay in step even if the preference changes
    */
    var paletteRulerUnit = null;
    var jaggedControls, distortControls;
    var toggleAllButton, rerollButton, statusText;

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

    var PANEL_ROW_SPACING = 6; /* パネル内の行間隔 / spacing between rows inside a panel */
    var ROW_ITEM_SPACING = 8; /* 行内の要素間隔 / spacing inside a row */
    var ROW_LABEL_WIDTH = 60; /* 行ラベルの幅 / row label width */
    var ROW_CHECKBOX_WIDTH = 90; /* 行チェックボックスの幅（既定）/ row checkbox width (default) */
    /*
    ラベルの長さに合わせた行チェックボックスの幅。
    英語ラベルは日本語より長いため、言語ごとに実測値を持つ
    Row checkbox widths tuned to the label length; the English labels are longer
    than the Japanese ones, so each language gets its own value
    */
    var TRANSFORM_CHECKBOX_WIDTH = (uiLang === "ja") ? 58 : 78; /* 倍率・移動・回転（2文字）/ Scale, Move, Rotate */
    var CORNER_CHECKBOX_WIDTH = (uiLang === "ja") ? 132 : 118; /* 角丸・パスのオフセット / Round corners, Offset path */
    var FIELD_WIDTH_CHARS = 4; /* 入力欄の文字数 / input field width in characters */
    var TOGGLE_ROW_TOP_MARGIN = 10; /* ［まとめて切替］の上の余白 / gap above the Toggle all button */
    var TOGGLE_BUTTON_TRIM = 4; /* ［まとめて切替］の高さを詰める量（px）/ height trimmed off the Toggle all button (px) */

    /* 縦積みカラムを追加 / Add one vertically stacked column */
    function addColumnGroup(parentGroup) {
        var columnGroup = parentGroup.add("group");
        columnGroup.orientation = "column";
        columnGroup.alignChildren = ["fill", "top"];
        columnGroup.spacing = WINDOW_SPACING;
        return columnGroup;
    }

    /* ツールチップを設定 / Attach a tooltip */
    function setTooltip(targetControl, tooltipPath) {
        targetControl.helpTip = getLabel(tooltipPath);
        return targetControl;
    }

    /*
    行に∧∨・入力欄・単位表示を足す。↑↓キーも∧∨と同じ処理で増減し、プレビューを作り直す。
    負値は不可、整数専用の欄（詳細）は整数・下限 ROUGHEN_DETAIL_MIN
    Append the stepper, input field and unit label to a row; the arrow keys share the stepper
    and rebuild the preview. No negatives; integer-only fields (detail) stay at or above the minimum
    */
    function addStepperInputAndUnit(rowGroup, defaultText, unitText, tooltipPath, isIntegerOnly) {
        /* ∧∨と入力欄は隙間0で突き合わせる / butt the stepper against the field */
        var stepperFieldGroup = rowGroup.add("group");
        stepperFieldGroup.orientation = "row";
        stepperFieldGroup.alignChildren = ["left", "center"];
        stepperFieldGroup.spacing = 0;
        stepperFieldGroup.margins = 0;
        var inputField;
        var stepOptions = isIntegerOnly ? { integer: true, min: ROUGHEN_DETAIL_MIN } : { min: 0 };
        stepOptions.onStep = function() { refreshPreview(); };
        var stepperGroup = addStepper(stepperFieldGroup, function() { return inputField; }, stepOptions);
        inputField = stepperFieldGroup.add("edittext", undefined, defaultText);
        inputField.characters = FIELD_WIDTH_CHARS;
        bindSteppedArrowKeys(inputField, stepperGroup);
        rowGroup.add("statictext", undefined, unitText);
        setTooltip(inputField, tooltipPath);
        return inputField;
    }

    /*
    「ラベル付きチェックボックス＋入力欄＋単位」の1行を作る
    Build one row: labeled checkbox + input field + unit
    */
    function addCheckboxFieldRow(parentPanel, labelPath, tooltipPath, defaultText, unitText, isChecked, checkboxWidth) {
        var rowGroup = parentPanel.add("group");
        setupRow(rowGroup, "left", ROW_ITEM_SPACING);

        var checkbox = setTooltip(rowGroup.add("checkbox", undefined, labelText(labelPath)), tooltipPath);
        checkbox.preferredSize.width = (typeof checkboxWidth === "number") ? checkboxWidth : ROW_CHECKBOX_WIDTH;
        checkbox.value = isChecked;

        var inputField = addStepperInputAndUnit(rowGroup, defaultText, unitText, tooltipPath, false);
        setInputFieldEnabled(inputField, isChecked);

        return { checkbox: checkbox, input: inputField };
    }

    /*
    「右寄せラベル＋入力欄＋単位」の1行を作る
    Build one row: right-aligned label + input field + unit
    */
    function addLabelFieldRow(parentPanel, labelPath, tooltipPath, defaultText, unitText, isIntegerOnly) {
        var rowGroup = parentPanel.add("group");
        setupRow(rowGroup, "left", ROW_ITEM_SPACING);

        var rowLabel = setTooltip(
            rowGroup.add("statictext", undefined, labelText(labelPath), { justify: "right" }), tooltipPath);
        rowLabel.preferredSize.width = ROW_LABEL_WIDTH;

        return { label: rowLabel, input: addStepperInputAndUnit(rowGroup, defaultText, unitText, tooltipPath, !!isIntegerOnly) };
    }

    /*
    入力欄の有効・無効を∧∨ごと切り替える（∧∨は自作描画なので描き直してディム表示を変える）
    Toggle an input field together with its stepper, redrawing the custom-drawn buttons
    */
    function setInputFieldEnabled(inputField, isEnabled) {
        inputField.enabled = isEnabled;
        inputField.stepperGroup.enabled = isEnabled;
        redrawSteppersIn(inputField.stepperGroup);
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
    // 入力値の読み取り / Reading the input values
    // =========================================

    /*
    数値として厳密に解釈する。parseFloat と違い "3abc" のような部分一致は不正とする
    Parse strictly; unlike parseFloat, a partial match such as "3abc" is rejected
    */
    function parseStrictNumber(text) {
        var trimmedText = String(text).replace(/^\s+|\s+$/g, "");
        if (!/^[+-]?(\d+(\.\d*)?|\.\d+)$/.test(trimmedText)) {
            return Number.NaN;
        }
        return parseFloat(trimmedText);
    }

    /*
    入力欄の数値を取得（OFF なら 0、負数は 0 にクランプ、不正値は NaN）
    Read a numeric field; 0 when disabled, negatives clamped to 0, NaN when invalid
    */
    function readFieldNumber(inputField, isEnabled) {
        if (!isEnabled) {
            return 0;
        }

        var value = parseStrictNumber(inputField.text);
        if (isNaN(value)) {
            return Number.NaN;
        }
        return (value < 0) ? 0 : value;
    }

    /* すべての入力欄を読み取る（不正値は NaN のまま）/ Read every numeric field, leaving invalid ones as NaN */
    function readNumericFields() {
        return {
            scaleRange: readFieldNumber(scaleRow.input, scaleRow.checkbox.value),
            moveValue: readFieldNumber(moveRow.input, moveRow.checkbox.value),
            rotateRange: readFieldNumber(rotateRow.input, rotateRow.checkbox.value),
            radiusValue: readFieldNumber(radiusRow.input, radiusRow.checkbox.value),
            offsetValue: readFieldNumber(offsetRow.input, offsetRow.checkbox.value),
            jaggedSize: readFieldNumber(jaggedControls.sizeRow.input, jaggedControls.checkbox.value),
            jaggedDetail: readFieldNumber(jaggedControls.detailRow.input, jaggedControls.checkbox.value),
            distortSize: readFieldNumber(distortControls.sizeRow.input, distortControls.checkbox.value),
            distortDetail: readFieldNumber(distortControls.detailRow.input, distortControls.checkbox.value)
        };
    }

    /* 不正な数値が混じっていないか / Whether every value in the set is a valid number */
    function hasOnlyValidNumbers(fieldValues) {
        for (var fieldKey in fieldValues) {
            if (fieldValues.hasOwnProperty(fieldKey) && isNaN(fieldValues[fieldKey])) {
                return false;
            }
        }
        return true;
    }

    /*
    UIの入力値をまとめて読み取る。不正な数値があれば null を返す
    Read every UI value into one options object; returns null when a value is invalid
    */
    function readEffectOptions() {
        var fieldValues = readNumericFields();
        if (!hasOnlyValidNumbers(fieldValues)) {
            return null;
        }

        var rulerUnit = paletteRulerUnit || getUnitInfo("rulerType");

        return {
            usesTransform: (scaleRow.checkbox.value || moveRow.checkbox.value || rotateRow.checkbox.value),
            scaleRange: fieldValues.scaleRange,
            rotateRange: fieldValues.rotateRange,
            movePoint: unitToPt(fieldValues.moveValue, rulerUnit),
            radiusPoint: unitToPt(fieldValues.radiusValue, rulerUnit),
            offsetPoint: unitToPt(fieldValues.offsetValue, rulerUnit),
            usesJagged: jaggedControls.checkbox.value,
            jaggedSize: fieldValues.jaggedSize,
            jaggedDetail: normalizeDetailValue(fieldValues.jaggedDetail),
            usesDistort: distortControls.checkbox.value,
            distortSize: fieldValues.distortSize,
            distortDetail: normalizeDetailValue(fieldValues.distortDetail),
            expandsGroups: applyEachCheckbox.value,
            splitsFillStroke: splitFillStrokeRadio.value,
            groupsAtEnd: groupAtEndCheckbox.value,
            joinType: OFFSET_JOIN_TYPE,
            miterLimit: OFFSET_MITER_LIMIT,
            roundness: ROUGHEN_ROUNDNESS
        };
    }

    // =========================================
    // 状況表示と状態更新 / Status and state updates
    // =========================================

    /* 状況表示に文字列を出す / Show a string in the status line */
    function setStatusText(messageText) {
        if (!statusText) {
            return;
        }
        statusText.text = messageText;
        /* 1行に収まらない状況表示はツールチップで読めるようにする / Let a truncated status line be read as a tooltip */
        statusText.helpTip = messageText;
    }

    /* 状況表示を更新 / Update the status line */
    function setStatus(statusPath, extraText) {
        setStatusText(getLabel(statusPath) + (extraText ? String(extraText) : ""));
    }

    /*
    worker の戻り値マーカーを状況表示に反映
    Reflect a worker result marker in the status line
    */
    function showResultStatus(resultMarker) {
        if (resultMarker === "NODOC") {
            setStatus("status.noDocument");
        } else if (resultMarker === "NOSEL") {
            setStatus("status.noSelection");
        } else if (resultMarker === "NOTARGET") {
            setStatus("status.noTarget");
        } else if (resultMarker === "TIMEOUT") {
            setStatus("status.timeout");
        } else if (/^(NOTSENT|ERR):/.test(resultMarker)) {
            setStatusText(labelValueText("status.error", resultMarker.replace(/^(NOTSENT|ERR):/, "")));
        } else {
            setStatus("status.applied");
        }
    }

    /*
    "OK|1|0" 形式の戻り値から対象パネルの有効・無効を更新
    Update the Target panel from an "OK|1|0" style result
    */
    function updateTargetPanelState(resultMarker) {
        var canSplit = false;
        var canExpand = false;

        if (resultMarker && resultMarker.indexOf("OK|") === 0) {
            var stateParts = resultMarker.split("|");
            canSplit = (stateParts[1] === "1");
            canExpand = (stateParts[2] === "1");
        }

        if (!canSplit && splitFillStrokeRadio.value) {
            splitFillStrokeRadio.value = false;
            keepFillStrokeRadio.value = true;
        }

        splitFillStrokeRadio.enabled = canSplit;
        applyEachCheckbox.enabled = canExpand;
        groupAtEndCheckbox.enabled = canSplit && splitFillStrokeRadio.value;

        if (!groupAtEndCheckbox.enabled) {
            groupAtEndCheckbox.value = false;
        }
    }

    /* 変形パネルの入力欄と［振り直す］の有効・無効を更新 / Update the Transform inputs and Reroll button */
    function updateTransformPanelState() {
        setInputFieldEnabled(scaleRow.input, scaleRow.checkbox.value);
        setInputFieldEnabled(moveRow.input, moveRow.checkbox.value);
        setInputFieldEnabled(rotateRow.input, rotateRow.checkbox.value);
        updateRerollButtonState();
    }

    /* ［振り直す］の有効・無効を更新 / Update the Reroll button state */
    function updateRerollButtonState() {
        if (!rerollButton) {
            return;
        }
        rerollButton.enabled = !!(scaleRow.checkbox.value || moveRow.checkbox.value || rotateRow.checkbox.value ||
            jaggedControls.checkbox.value || distortControls.checkbox.value);
    }

    /* ラフ効果パネルの入力欄の有効・無効を更新 / Update the Roughen panel inputs */
    function updateRoughenPanelState(roughenControls) {
        var isEnabled = roughenControls.checkbox.value;
        roughenControls.sizeRow.label.enabled = isEnabled;
        setInputFieldEnabled(roughenControls.sizeRow.input, isEnabled);
        roughenControls.detailRow.label.enabled = isEnabled;
        setInputFieldEnabled(roughenControls.detailRow.input, isEnabled);
        updateRerollButtonState();
    }

    // =========================================
    // プレビュー / Preview
    // =========================================

    /*
    プレビューを作り直す（前の結果は worker 側で捨てるか確定する）
    Rebuild the preview; the worker discards or commits the previous result
    */
    function refreshPreview() {
        if (isEngineCallBusy) {
            setStatus("status.busy");
            return;
        }

        var effectOptions = readEffectOptions();
        if (!effectOptions) {
            setStatus("status.invalidNumber");
            return;
        }

        isEngineCallBusy = true;
        try {
            var callExpression = "wkApplyEffects(" + serializeEffectOptions(effectOptions) + ")";
            var resultMarker = callMainEngine(callExpression);

            /*
            OK と TIMEOUT（遅れて終わることがある）は、確定していない結果が残っているかもしれない。
            控えはメインエンジン側にあるので、押し直しても二重に適用されない
            After OK or TIMEOUT (it may finish late) an uncommitted result may be left. The record
            lives in the main engine, so pressing again never applies the effects twice
            */
            if (resultMarker.indexOf("OK") === 0 || resultMarker === "TIMEOUT") {
                hasPendingResult = true;
            }
            updateTargetPanelState(resultMarker);
            showResultStatus(resultMarker);
        } finally {
            isEngineCallBusy = false;
        }
    }

    /*
    直前の結果を確定する（隠しておいた元を消す）。次の作り直しは、いまの結果の上に重ねて適用する
    Finalize the last result (delete the hidden originals); the next rebuild stacks on top of it
    */
    function commitLastApply() {
        if (!hasPendingResult) {
            return;
        }
        hasPendingResult = false;
        callMainEngineWithoutWaiting("wkCommitPreview()");
    }

    // =========================================
    // 入力欄の補助 / Input field helpers
    // =========================================

    /* 詳細の値を整数・下限に丸める / Round a detail value to an integer at or above the minimum */
    function normalizeDetailValue(value) {
        return Math.max(ROUGHEN_DETAIL_MIN, Math.round(value));
    }

    /*
    入力欄の表示を実際に適用される値に合わせる。負値は 0、整数専用の欄は整数・下限に丸める。
    数値として読めない文字列はそのまま残し、状況表示で知らせる
    Make a field show what will actually be applied: negatives become 0 and integer-only
    fields are rounded to the minimum. Unparseable text is left as typed so that the
    status line can report it
    */
    function normalizeNumberInput(numberInput, isIntegerOnly) {
        var value = parseStrictNumber(numberInput.text);
        if (isNaN(value)) {
            return;
        }
        if (value < 0) {
            value = 0;
        }
        if (isIntegerOnly) {
            value = normalizeDetailValue(value);
        }
        numberInput.text = String(value);
    }

    /*
    数値欄の onChange ハンドラを作る（表示を整えてからプレビューを作り直す）
    Build an onChange handler that normalizes the field before rebuilding the preview
    */
    function makeNumberInputHandler(numberInput, isIntegerOnly) {
        return function() {
            normalizeNumberInput(numberInput, isIntegerOnly);
            refreshPreview();
        };
    }

    /*
    チェックボックス行を結線する（入力欄の有効・無効とプレビュー更新）
    Wire a checkbox row: toggle its input field, then rebuild the preview
    */
    function bindCheckboxRow(fieldRow, onToggle) {
        fieldRow.checkbox.onClick = function() {
            setInputFieldEnabled(fieldRow.input, fieldRow.checkbox.value);
            if (onToggle) {
                onToggle();
            }
            refreshPreview();
        };
        fieldRow.input.onChange = makeNumberInputHandler(fieldRow.input, false);
    }

    // =========================================
    // パレットの構築 / Building the palette
    // =========================================

    /* 対象パネル（分離とグループの扱い） / Target panel: split and group handling */
    function buildTargetPanel(parentGroup) {
        var targetPanel = parentGroup.add("panel", undefined, getLabel("panel.target"));
        setupPanel(targetPanel, PANEL_ROW_SPACING);
        targetPanel.alignChildren = ["left", "top"];

        applyEachCheckbox = setTooltip(
            targetPanel.add("checkbox", undefined, getLabel("checkbox.applyEach")), "tooltip.applyEach");
        applyEachCheckbox.value = INITIAL_CHECKBOX_STATES.applyEach;

        splitFillStrokeRadio = setTooltip(
            targetPanel.add("radiobutton", undefined, getLabel("radio.splitFillStroke")), "tooltip.splitFillStroke");
        keepFillStrokeRadio = setTooltip(
            targetPanel.add("radiobutton", undefined, getLabel("radio.keepFillStroke")), "tooltip.keepFillStroke");
        splitFillStrokeRadio.value = false;
        keepFillStrokeRadio.value = true;

        groupAtEndCheckbox = setTooltip(
            targetPanel.add("checkbox", undefined, getLabel("checkbox.groupAtEnd")), "tooltip.groupAtEnd");
        groupAtEndCheckbox.value = false;

        applyEachCheckbox.onClick = refreshPreview;
        splitFillStrokeRadio.onClick = refreshPreview;
        keepFillStrokeRadio.onClick = refreshPreview;
        groupAtEndCheckbox.onClick = refreshPreview;
    }

    /* 変形パネル（スケール・移動・回転） / Transform panel: scale, move, rotate */
    function buildTransformPanel(parentGroup) {
        var transformPanel = parentGroup.add("panel", undefined, getLabel("panel.transform"));
        setupPanel(transformPanel, PANEL_ROW_SPACING);

        if (!paletteRulerUnit) {
            paletteRulerUnit = getUnitInfo("rulerType");
        }
        var rulerUnitLabel = paletteRulerUnit.label;

        /*
        ここの3つは ±値 の振れ幅なので、単位表示に ± を添えて絶対値と区別する
        These three are plus-minus ranges, so the unit label carries a ± to set them
        apart from the absolute values elsewhere
        */
        scaleRow = addCheckboxFieldRow(transformPanel, "fieldLabel.scale", "tooltip.scale",
            DEFAULT_FIELD_VALUES.scale, RANGE_PREFIX + getLabel("unit.percent"), INITIAL_CHECKBOX_STATES.scale, TRANSFORM_CHECKBOX_WIDTH);
        moveRow = addCheckboxFieldRow(transformPanel, "fieldLabel.move", "tooltip.move",
            DEFAULT_FIELD_VALUES.move, RANGE_PREFIX + rulerUnitLabel, INITIAL_CHECKBOX_STATES.move, TRANSFORM_CHECKBOX_WIDTH);
        rotateRow = addCheckboxFieldRow(transformPanel, "fieldLabel.rotate", "tooltip.rotate",
            DEFAULT_FIELD_VALUES.rotate, RANGE_PREFIX + getLabel("unit.degree"), INITIAL_CHECKBOX_STATES.rotate, TRANSFORM_CHECKBOX_WIDTH);

        bindCheckboxRow(scaleRow, updateRerollButtonState);
        bindCheckboxRow(moveRow, updateRerollButtonState);
        bindCheckboxRow(rotateRow, updateRerollButtonState);

        /* ボタンは幅いっぱいに広げず、上に余白を入れる / Keep the button narrow and add a gap above it */
        var toggleButtonRow = transformPanel.add("group");
        setupRow(toggleButtonRow, "left", ROW_ITEM_SPACING);
        toggleButtonRow.margins = [0, TOGGLE_ROW_TOP_MARGIN, 0, 0];
        toggleAllButton = setTooltip(
            toggleButtonRow.add("button", undefined, getLabel("button.toggleAll")), "tooltip.toggleAll");
        toggleAllButton.alignment = "left";

        toggleAllButton.onClick = function() {
            var nextValue = !(scaleRow.checkbox.value && moveRow.checkbox.value && rotateRow.checkbox.value);
            scaleRow.checkbox.value = nextValue;
            moveRow.checkbox.value = nextValue;
            rotateRow.checkbox.value = nextValue;
            updateTransformPanelState();
            refreshPreview();
        };
    }

    /* 角丸・オフセットパネル / Corners & Offset panel */
    function buildCornerPanel(parentGroup) {
        var cornerPanel = parentGroup.add("panel", undefined, getLabel("panel.corner"));
        setupPanel(cornerPanel, PANEL_ROW_SPACING);

        if (!paletteRulerUnit) {
            paletteRulerUnit = getUnitInfo("rulerType");
        }
        var rulerUnitLabel = paletteRulerUnit.label;

        radiusRow = addCheckboxFieldRow(cornerPanel, "checkbox.radius", "tooltip.radius",
            DEFAULT_FIELD_VALUES.radius, rulerUnitLabel, INITIAL_CHECKBOX_STATES.radius, CORNER_CHECKBOX_WIDTH);
        offsetRow = addCheckboxFieldRow(cornerPanel, "checkbox.offset", "tooltip.offset",
            DEFAULT_FIELD_VALUES.offset, rulerUnitLabel, INITIAL_CHECKBOX_STATES.offset, CORNER_CHECKBOX_WIDTH);

        bindCheckboxRow(radiusRow);
        bindCheckboxRow(offsetRow);
    }

    /*
    ラフ効果パネル（ギザギザ／歪曲で共通）
    Roughen panel, shared by the jagged and distortion variants
    */
    function buildRoughenPanel(parentGroup, panelTitlePath, applyTooltipPath,
        isChecked, sizeDefaultText, detailDefaultText) {
        var roughenPanel = parentGroup.add("panel", undefined, getLabel(panelTitlePath));
        setupPanel(roughenPanel, PANEL_ROW_SPACING);

        var applyCheckbox = setTooltip(
            roughenPanel.add("checkbox", undefined, getLabel("checkbox.enable")), applyTooltipPath);
        applyCheckbox.value = isChecked;

        var sizeRow = addLabelFieldRow(roughenPanel, "fieldLabel.size", "tooltip.size",
            sizeDefaultText, getLabel("unit.percent"));
        var detailRow = addLabelFieldRow(roughenPanel, "fieldLabel.detail", "tooltip.detail",
            detailDefaultText, getLabel("unit.perInch"), true);
        var roughenControls = { checkbox: applyCheckbox, sizeRow: sizeRow, detailRow: detailRow };

        applyCheckbox.onClick = function() {
            updateRoughenPanelState(roughenControls);
            refreshPreview();
        };
        sizeRow.input.onChange = makeNumberInputHandler(sizeRow.input, false);
        detailRow.input.onChange = makeNumberInputHandler(detailRow.input, true);

        return roughenControls;
    }

    /* ［振り直す］ボタンと状況表示 / The Reroll button and the status line */
    function buildFooterControls(parentWindow) {
        var rerollButtonRow = parentWindow.add("group");
        setupRow(rerollButtonRow, ["fill", "top"], ROW_ITEM_SPACING);

        rerollButton = setTooltip(
            rerollButtonRow.add("button", undefined, getLabel("button.reroll")), "tooltip.reroll");
        rerollButton.alignment = "left";
        rerollButton.onClick = refreshPreview;

        /*
        幅は上のカラムに合わせる。固定幅にするとこの1行がウィンドウ幅の下限を決めてしまう
        Let the columns above decide the width; a fixed width would make this single
        line dictate the minimum window width
        */
        statusText = parentWindow.add("statictext", undefined, "", { truncate: "end" });
        statusText.alignment = ["fill", "bottom"];
    }

    /* 上部エリア（左右2カラム）を組み立てる / Build the two-column top area */
    function buildPanelColumns(parentWindow) {
        var columnsGroup = parentWindow.add("group");
        columnsGroup.orientation = "row";
        columnsGroup.alignChildren = ["fill", "top"];
        columnsGroup.spacing = COLUMN_SPACING;

        var leftColumnGroup = addColumnGroup(columnsGroup);
        var rightColumnGroup = addColumnGroup(columnsGroup);

        buildTargetPanel(leftColumnGroup);
        buildTransformPanel(leftColumnGroup);

        buildCornerPanel(rightColumnGroup);
        jaggedControls = buildRoughenPanel(rightColumnGroup,
            "panel.jagged", "tooltip.jagged",
            INITIAL_CHECKBOX_STATES.jagged, DEFAULT_FIELD_VALUES.jaggedSize, DEFAULT_FIELD_VALUES.jaggedDetail);
        distortControls = buildRoughenPanel(rightColumnGroup,
            "panel.distort", "tooltip.distort",
            INITIAL_CHECKBOX_STATES.distort, DEFAULT_FIELD_VALUES.distortSize, DEFAULT_FIELD_VALUES.distortDetail);
    }

    /* パレット自体のイベントを結線 / Wire the palette-level events */
    function attachPaletteEvents(targetWindow) {
        /* Esc で閉じる / Close on Escape */
        targetWindow.addEventListener("keydown", function(event) {
            if (event.keyName === "Escape") {
                targetWindow.close();
            }
        });

        /*
        パレットから離れたら、その時点の結果を確定する。
        こうしておかないと、ドキュメント側で結果に加えた変更が、次の作り直しで元から作り直されて消える。
        Finalize the current result when the palette loses focus; otherwise edits made to the
        result in the document would be lost when the next rebuild starts again from the originals.
        */
        targetWindow.onDeactivate = function() {
            if (isEngineCallBusy) {
                return;
            }
            /* BridgeTalk 往復に伴う一時的な離脱は無視 / Ignore the transient focus loss caused by BridgeTalk */
            if ((nowMilliseconds() - engineCallEndTime) < DEACTIVATE_GUARD_MS) {
                return;
            }
            commitLastApply();
        };

        /* 閉じても結果はそのまま残す / Closing keeps the current result */
        targetWindow.onClose = function() {
            commitLastApply();
            keepPalette(null);
            return true;
        };
    }

    /*
    パレットを組み立てる
    Assemble the palette window
    */
    function createPalette() {
        var sketchPalette = new Window("palette", getLabel("dialog.title"), undefined, { resizeable: false });
        setupWindow(sketchPalette);

        buildPanelColumns(sketchPalette);
        buildFooterControls(sketchPalette);
        attachPaletteEvents(sketchPalette);

        /* 初期状態を反映 / Apply the initial state */
        updateTransformPanelState();
        updateRoughenPanelState(jaggedControls);
        updateRoughenPanelState(distortControls);
        updateTargetPanelState(null);
        setStatus("status.ready");

        return sketchPalette;
    }

    /*
    パレットを表示（既存のパレットがあれば閉じてから）
    Show the palette, closing an existing one first
    */
    function showPalette() {
        var keptPalette = getKeptPalette();
        if (keptPalette) {
            try {
                keptPalette.close();
            } catch (e) {}
        }

        var sketchPalette = createPalette();
        keepPalette(sketchPalette);
        addVersionFooter(sketchPalette);
        sketchPalette.show();

        /* レイアウト確定後にボタンの高さを詰める / Trim the button height once the layout is settled */
        trimButtonHeight(toggleAllButton, TOGGLE_BUTTON_TRIM);

        /* 選択状態を取得して対象パネルへ反映 / Fetch the selection state for the Target panel */
        var stateMarker = callMainEngine("wkGetSelectionState(" + (applyEachCheckbox.value ? "true" : "false") + ")");
        updateTargetPanelState(stateMarker);

        if (stateMarker.indexOf("OK") === 0) {
            refreshPreview();
        } else {
            showResultStatus(stateMarker);
        }
    }

    showPalette();

})();
