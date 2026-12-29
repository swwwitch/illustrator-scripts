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
Script-ID=com.swwwitch.illustrator.PasteInAllDocs
Meta-Default-language=ja
Name=開いているすべてのドキュメントへ同じ位置にペースト
Name[en]=Paste into every open document at the same position
Author=Masahiro Takano (@swwwitch)
Target-App=Illustrator
Version=1.1.3
Release-Date=2025-07-29
Tags=document,ドキュメント
X-com.swwwitch-Script-Name=PasteInAllDocs
X-com.swwwitch-Updated=2026-12-30
X-com.swwwitch-README-JA=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/PasteInAllDocs.md
X-com.swwwitch-README-EN=https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/PasteInAllDocs.md
X-com.swwwitch-Article-URL=https://note.com/dtp_tranist/n/n04535658c7f6
X-com.swwwitch-Source-URL=https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/document/PasteInAllDocs.jsx
Description-BEGIN
[ja]
コピー済みのオブジェクトを、開いているすべてのドキュメントへ同じ位置に貼り付けます（pasteInPlace）。
[en]
Pastes the copied objects into every open document at the same position, using Paste in Place.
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
    "Version": "1.1.3",
    "Name": "開いているすべてのドキュメントへ同じ位置にペースト",
    "X-com.swwwitch-Script-Name": "PasteInAllDocs",
    "X-com.swwwitch-Updated": "2026-12-30",
    "X-com.swwwitch-README-JA": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/PasteInAllDocs.md",
    "X-com.swwwitch-README-EN": "https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/PasteInAllDocs.md",
    "X-com.swwwitch-Article-URL": "https://note.com/dtp_tranist/n/n04535658c7f6",
    "X-com.swwwitch-Source-URL": "https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/document/PasteInAllDocs.jsx"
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
        alert: {
            noDocument: { ja: "ドキュメントが開かれていません。", en: "No documents are open." },
            noCopiedObject: { ja: "コピーされたオブジェクトがありません。", en: "No objects copied." },
            pasteFailed: {
                ja: "次のドキュメントにはペーストできませんでした：\r%1",
                en: "Could not paste into these documents:\r%1"
            },
            pasteDone: { ja: "コピーしたオブジェクトをすべてのドキュメントにペーストしました。", en: "Objects pasted into all documents." },
            unexpectedError: {
                ja: "エラーが発生しました：\r%1",
                en: "An error occurred:\r%1"
            }
        }
    };

    // =========================================
    // ペースト / Paste
    // =========================================

    /**
     * アクティブレイヤーを一時的に編集可能にして処理を実行し、元の状態へ戻す
     * @param {Document} doc - 対象ドキュメント
     * @param {Function} action - 編集可能な状態で実行する処理
     * @returns {*} action の戻り値
     */
    function withEditableActiveLayer(doc, action) {
        var activeLayer = doc.activeLayer;
        var wasLocked = activeLayer.locked;
        var wasVisible = activeLayer.visible;
        if (wasLocked) {
            activeLayer.locked = false;
        }
        if (!wasVisible) {
            activeLayer.visible = true;
        }
        /* 処理が失敗してもレイヤーの状態は戻す / Restore the layer state even if the action fails */
        try {
            return action();
        } finally {
            if (!wasVisible) {
                activeLayer.visible = false;
            }
            if (wasLocked) {
                activeLayer.locked = true;
            }
        }
    }

    /**
     * ドキュメントをアクティブにして、コピー元と同じアートボードを選択する
     * @param {Document} doc - 対象ドキュメント
     * @param {number} artboardIndex - コピー元のアートボード番号
     * @returns {void}
     */
    function activateForPaste(doc, artboardIndex) {
        doc.activate();
        /* 切り替えが反映される前にコマンドを実行すると前面のドキュメントにペーストされる / Redraw so the paste goes to this document */
        app.redraw();
        /* 「同じ位置にペースト」はアクティブなアートボードが基準なのでコピー元にそろえる / Paste in Place follows the active artboard */
        if (artboardIndex < doc.artboards.length) {
            doc.artboards.setActiveArtboardIndex(artboardIndex);
        }
    }

    /**
     * 選択を解除してから「同じ位置にペースト」を実行し、追加されたページアイテム数を返す
     * executeMenuCommand() はメニューが無効でも例外を投げないため、ページアイテム数の増減で判定する
     * @param {Document} doc - 貼り付け先ドキュメント（アクティブであること）
     * @returns {number} 追加されたページアイテム数
     */
    function pasteInPlaceAndCount(doc) {
        /* 選択したままペーストすると直後の操作が選択中のオブジェクトを巻き込む / Deselect so later steps touch only the pasted items */
        doc.selection = null;
        var itemCountBefore = doc.pageItems.length;
        app.executeMenuCommand("pasteInPlace");
        return doc.pageItems.length - itemCountBefore;
    }

    /**
     * 指定ドキュメントへ「同じ位置にペースト」し、追加されたページアイテム数を返す
     * @param {Document} doc - 貼り付け先ドキュメント
     * @param {number} artboardIndex - コピー元のアートボード番号
     * @returns {number} 追加されたページアイテム数
     */
    function pasteInPlaceInto(doc, artboardIndex) {
        activateForPaste(doc, artboardIndex);
        return withEditableActiveLayer(doc, function () {
            return pasteInPlaceAndCount(doc);
        });
    }

    /**
     * コピー元へ試しにペーストして、クリップボードにペーストできるものがあるかを判定する
     * @param {Document} doc - コピー元ドキュメント
     * @param {number} artboardIndex - コピー元のアートボード番号
     * @returns {boolean} ペーストできるものがあれば true
     */
    function hasPastableContent(doc, artboardIndex) {
        activateForPaste(doc, artboardIndex);
        return withEditableActiveLayer(doc, function () {
            var addedCount = pasteInPlaceAndCount(doc);
            var pastedItems = doc.selection;
            /* 試し貼りした複製を削除する（クリップボードはペーストしても保持される）/ Remove the trial paste; the clipboard is kept */
            for (var i = pastedItems.length - 1; i >= 0; i--) {
                pastedItems[i].remove();
            }
            doc.selection = null;
            return addedCount > 0;
        });
    }

    // =========================================
    // メイン処理 / Main
    // =========================================

    /**
     * コピー済みのオブジェクトを、開いているすべてのドキュメントへ同じ位置にペーストする
     * @returns {void}
     */
    function main() {
        /* ドキュメントが1つも開いていない場合は終了 / Abort when no document is open */
        if (app.documents.length === 0) {
            alert(getLabel(LABELS.alert.noDocument));
            return;
        }

        /* コピー元のドキュメントとアートボードを保持する / Remember the source document and artboard */
        var sourceDoc = app.activeDocument;
        var sourceArtboardIndex = sourceDoc.artboards.getActiveArtboardIndex();

        /* 途中の例外は内容を表示し、最後にコピー元へ戻す / Report errors and always return to the source document */
        try {
            if (!hasPastableContent(sourceDoc, sourceArtboardIndex)) {
                alert(getLabel(LABELS.alert.noCopiedObject));
                return;
            }

            /* コピー元以外の各ドキュメントへペースト / Paste into every other document */
            var failedDocNames = [];
            for (var i = 0; i < app.documents.length; i++) {
                var targetDoc = app.documents[i];
                if (targetDoc === sourceDoc) {
                    continue;
                }
                if (pasteInPlaceInto(targetDoc, sourceArtboardIndex) <= 0) {
                    failedDocNames.push(targetDoc.name);
                }
            }

            if (failedDocNames.length > 0) {
                alert(getLabel(LABELS.alert.pasteFailed, [failedDocNames.join("\r")]));
            } else {
                alert(getLabel(LABELS.alert.pasteDone));
            }

        } catch (err) {
            alert(getLabel(LABELS.alert.unexpectedError, [err]));
        } finally {
            /* 元のドキュメントを再度アクティブに / Reactivate the source document */
            sourceDoc.activate();
        }
    }

    main();

})();
