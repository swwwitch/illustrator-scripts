#target illustrator
app.preferences.setBooleanPreference('ShowExternalJSXWarning', false);

/*

### 概要

選択しているオブジェクトの形・位置関係・重なり順を、ダイアログボックスの中に模式図として描く再利用テンプレートです。
模式図の図形をクリックして1つ選ぶ部品（キーオブジェクトの代わりなど）も付いています。

### Overview

A reusable template that draws the shapes, relative positions and stacking order of the selected objects as a schematic in a dialog.
Includes a picker that lets the user click one of the shapes (for example, instead of setting a key object).

*/

// =========================================
// 基本情報 / Basic info
// =========================================
var SCRIPT_NAME     = "SchematicCanvas";              /* スクリプト名 / script name */
var SCRIPT_VERSION  = "v1.0.1";                       /* バージョン / version */
var SCRIPT_AUTHOR   = "Masahiro Takano (@swwwitch)";  /* 作者 / author */
var SCRIPT_RELEASED = "2026-12-28";                   /* 最初のリリース日 / first release date */
var SCRIPT_UPDATED  = "2026-12-30";                   /* 更新日 / last updated */

// Released under the MIT license
// http://opensource.org/licenses/mit-license.php

(function () {

    // 【移植手順 / How to port】
    // 1. 先に UITheme・SelectionItems・ThumbnailCanvas の部品を貼る（isDarkUI・getClipMaskItem・isNearlySameCoordinate・addThumbnailCanvas などを使う）
    // 2. 「模式図（再利用パーツ）」の行から「ここまで」の行までをまるごと、コピー先の IIFE 内に貼る。ダイアログを出す処理より前に置く（定数が先に要るため）
    // 3. 1つ選ぶだけなら「模式図から1つ選ぶ（再利用パーツ）」も貼り、addSchematicPicker() を呼ぶ
    //      var picker = addSchematicPicker(dialog, selectedItems, [360, 270], { selectedIndex: 0, badgeText: "起点" });
    //      if (dialog.show() === 1) startIndex = picker.getIndex();
    // 4. 描き方を変えるときは、collectSchematicUnits() → fitSchematicToCanvas() → drawSchematicShape() の順に自分で呼ぶ（例：SwapObjectsByDragging）

    // 模式図（再利用パーツ） / Schematic (reusable)

    var SCHEMATIC_CURVE_DIVISIONS = 12;       /* 曲線1区間を直線に分ける数 / line segments per curve */
    var SCHEMATIC_MAX_DETAILED_ITEMS = 500;   /* 形まで読むオブジェクトの上限（超えた分は外接矩形） / items drawn in detail; the rest become boxes */
    var SCHEMATIC_HIT_TOLERANCE = 3;          /* 細い線もつかめるよう、当たり判定に足す幅（px） / extra hit area for thin lines */
    var SCHEMATIC_PADDING = 20;               /* 描画域の内側の余白（px） / padding inside the canvas */
    var SCHEMATIC_BADGE_FONT_SIZE = 10;       /* 札の文字サイズ（px） / font size of the badges */
    var SCHEMATIC_BADGE_PADDING = [4, 1];     /* 札の余白 [左右, 上下]（px） / padding of the badges */
    var SCHEMATIC_GROUP_FRAME_OUTSET = 4;     /* グループの枠を、中の図形から離す距離（px） / gap between a group's shapes and its frame */
    var SCHEMATIC_GROUP_FRAME_DASH = [4, 3];  /* グループの枠の破線 [線分, 間隔]（px） / dash and gap of the group frame */
    var SCHEMATIC_TEXT_MAX_SIZE = 24;         /* 文字サイズの上限（px） / largest text size */
    var SCHEMATIC_TEXT_MIN_SIZE = 7;          /* これより小さくなる文字は描かない（px） / smaller text is not drawn */

    var SCHEMATIC_MEASURED_FONT_SIZE = 13;    /* measureString が文字サイズの指定を無視するときに、実際に測っている文字サイズ（px） / size measureString really uses when it ignores the font size */
    var schematicIgnoresFontSize = null;      /* measureString が文字サイズの指定を無視するか（最初に測るときに調べる） / whether measureString ignores the font size; checked on first use */

    /* 部品（shape）は次の形。座標は、読み取ったときはドキュメントの pt（y は上向き）、fitSchematicToCanvas() のあとは描画域の px（y は下向き）
       { kind: "path" / "text" / "image" / "box", outlines: [{ points: [[x, y], …], closed }], filled, text }
       Shape record; document points (y up) when read, canvas pixels (y down) after fitSchematicToCanvas() */

    /**
     * オブジェクトを、背面→前面の順の「まとまり」（オブジェクト1つ分）にする。描くものが無いオブジェクトは外す
     * まとまり（unit）：{ item, itemIndex: items の番号, shapes: 部品, isGroup: クリップグループ以外のグループか, canvasBox: 描画域での範囲（最初は null） }
     * @param {PageItem[]} items - オブジェクト（選択と同じ、前面→背面の順）
     * @returns {Object[]} まとまりの配列
     */
    function collectSchematicUnits(items) {
        var units = [];
        var progress = { itemCount: 0 };
        for (var i = items.length - 1; i >= 0; i--) {
            var shapes = [];
            appendSchematicShapes(items[i], shapes, progress);
            if (shapes.length > 0) units.push({ item: items[i], itemIndex: i, shapes: shapes, isGroup: isPlainSchematicGroup(items[i]), canvasBox: null });
        }
        return units;
    }

    /**
     * クリップグループ以外のグループかを返す（クリップグループはマスクの形1つで描くので、枠を付けない）
     * @param {PageItem} item - 対象のオブジェクト
     * @returns {boolean} グループなら true
     */
    function isPlainSchematicGroup(item) {
        return item.typename === "GroupItem" && !getClipMaskItem(item);
    }

    /**
     * オブジェクト1つを部品にして加える（グループは中をたどり、クリップグループはマスクの形だけにする）
     * @param {PageItem} item - 対象のオブジェクト
     * @param {Object[]} shapes - 加える先
     * @param {{itemCount: number}} progress - 読んだ数
     * @returns {void}
     */
    function appendSchematicShapes(item, shapes, progress) {
        if (item.hidden === true || item.guides === true) return;
        progress.itemCount++;
        if (progress.itemCount > SCHEMATIC_MAX_DETAILED_ITEMS) {
            shapes.push(createSchematicBoxShape(item, "box"));
            return;
        }
        switch (item.typename) {
            case "GroupItem":
                var maskItem = getClipMaskItem(item);
                if (maskItem) {
                    appendSchematicShapes(maskItem, shapes, progress);
                    return;
                }
                for (var i = item.pageItems.length - 1; i >= 0; i--) appendSchematicShapes(item.pageItems[i], shapes, progress);
                return;
            case "PathItem":
                appendSchematicPath([item], shapes);
                return;
            case "CompoundPathItem":
                var childPaths = [];
                for (var j = 0; j < item.pathItems.length; j++) childPaths.push(item.pathItems[j]);
                appendSchematicPath(childPaths, shapes);
                return;
            case "TextFrame":
                var textShape = createSchematicBoxShape(item, "text");
                textShape.text = getSchematicTextLine(item.contents);
                shapes.push(textShape);
                return;
            case "PlacedItem":
            case "RasterItem":
                shapes.push(createSchematicBoxShape(item, "image"));
                return;
            default:
                shapes.push(createSchematicBoxShape(item, "box"));
        }
    }

    /**
     * パス（複合パスなら中のパスすべて）を1つの部品にして加える
     * @param {PathItem[]} pathItems - 対象のパス
     * @param {Object[]} shapes - 加える先
     * @returns {void}
     */
    function appendSchematicPath(pathItems, shapes) {
        var outlines = [];
        for (var i = 0; i < pathItems.length; i++) {
            var points = getSchematicPathPoints(pathItems[i]);
            if (points.length > 1) outlines.push({ points: points, closed: pathItems[i].closed });
        }
        if (outlines.length === 0) return;
        /* マスクは塗りが無くても面として見せる / masks are shown as areas even without a fill */
        shapes.push({ kind: "path", outlines: outlines, filled: pathItems[0].filled || pathItems[0].clipping, text: "" });
    }

    /**
     * 外接矩形の部品を作る
     * @param {PageItem} item - 対象のオブジェクト
     * @param {string} kind - "text" / "image" / "box"
     * @returns {Object} 模式図の部品
     */
    function createSchematicBoxShape(item, kind) {
        var bounds = item.geometricBounds; /* [左, 上, 右, 下] / [left, top, right, bottom] */
        var corners = [[bounds[0], bounds[1]], [bounds[2], bounds[1]], [bounds[2], bounds[3]], [bounds[0], bounds[3]]];
        return { kind: kind, outlines: [{ points: corners, closed: true }], filled: true, text: "" };
    }

    /**
     * 最初の空でない行を返す
     * @param {string} contents - テキストの内容
     * @returns {string} 1行分の文字列
     */
    function getSchematicTextLine(contents) {
        var lines = String(contents).split(/[\r\n\x03]/);
        for (var i = 0; i < lines.length; i++) {
            if (/\S/.test(lines[i])) return lines[i];
        }
        return "";
    }

    /**
     * パスを折れ線の点にする（ScriptUI には曲線を描く命令が無いため）
     * @param {PathItem} pathItem - 対象のパス
     * @returns {Array} [[x, y], …]（クローズパスでも始点は繰り返さない）
     */
    function getSchematicPathPoints(pathItem) {
        var nodes = [];
        var pathPoints = pathItem.pathPoints;
        for (var i = 0; i < pathPoints.length; i++) {
            nodes.push({ anchor: pathPoints[i].anchor, left: pathPoints[i].leftDirection, right: pathPoints[i].rightDirection });
        }
        var points = [];
        if (nodes.length === 0) return points;
        points.push(nodes[0].anchor);
        var segmentCount = pathItem.closed ? nodes.length : nodes.length - 1;
        for (var j = 0; j < segmentCount; j++) {
            var startNode = nodes[j];
            var endNode = nodes[(j + 1) % nodes.length];
            var isStraight = isSameSchematicPoint(startNode.anchor, startNode.right) && isSameSchematicPoint(endNode.anchor, endNode.left);
            var divisions = isStraight ? 1 : SCHEMATIC_CURVE_DIVISIONS;
            for (var k = 1; k <= divisions; k++) {
                /* 閉じる区間の終点は始点と同じなので加えない / skip the end that repeats the start */
                if (pathItem.closed && j === segmentCount - 1 && k === divisions) break;
                points.push(getSchematicCurvePoint(startNode.anchor, startNode.right, endNode.left, endNode.anchor, k / divisions));
            }
        }
        return points;
    }

    /**
     * 2点が同じ位置か
     * @param {number[]} pointA - [x, y]
     * @param {number[]} pointB - [x, y]
     * @returns {boolean} 同じなら true
     */
    function isSameSchematicPoint(pointA, pointB) {
        return isNearlySameCoordinate(pointA[0], pointB[0]) && isNearlySameCoordinate(pointA[1], pointB[1]);
    }

    /**
     * 3次ベジェ曲線の上の点を返す
     * @param {number[]} p0 - 始点
     * @param {number[]} p1 - 始点側のハンドル
     * @param {number[]} p2 - 終点側のハンドル
     * @param {number[]} p3 - 終点
     * @param {number} t - 0〜1
     * @returns {number[]} [x, y]
     */
    function getSchematicCurvePoint(p0, p1, p2, p3, t) {
        var u = 1 - t;
        var w0 = u * u * u, w1 = 3 * u * u * t, w2 = 3 * u * t * t, w3 = t * t * t;
        return [w0 * p0[0] + w1 * p1[0] + w2 * p2[0] + w3 * p3[0], w0 * p0[1] + w1 * p1[1] + w2 * p2[1] + w3 * p3[1]];
    }

    /**
     * 部品の座標を、縦横比を保って描画域の中央に収まる px に書き換える
     * @param {Object[]} shapes - 模式図の部品
     * @param {number[]} canvasSize - 描画域の [幅, 高さ]（px）
     * @param {boolean} [isOnCanvas] - 座標がすでに描画域の px（下向きが正）なら true
     * @returns {{scale: number, originX: number, originY: number}} 倍率（元の座標の1が何 px か）と、元の座標の 0 が来る位置（px）
     */
    function fitSchematicToCanvas(shapes, canvasSize, isOnCanvas) {
        var minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
        eachSchematicOutline(shapes, function (outline) {
            for (var i = 0; i < outline.points.length; i++) {
                minX = Math.min(minX, outline.points[i][0]);
                maxX = Math.max(maxX, outline.points[i][0]);
                minY = Math.min(minY, outline.points[i][1]);
                maxY = Math.max(maxY, outline.points[i][1]);
            }
        });
        /* 水平線・垂直線だけの選択で 0 で割らない / avoid dividing by zero for a single straight line */
        var scale = Math.min((canvasSize[0] - SCHEMATIC_PADDING * 2) / Math.max(maxX - minX, 0.001),
            (canvasSize[1] - SCHEMATIC_PADDING * 2) / Math.max(maxY - minY, 0.001));
        var directionY = isOnCanvas ? 1 : -1; /* ドキュメントの座標は上向きが正 / document coordinates point up */
        var centerX = (minX + maxX) / 2, centerY = (minY + maxY) / 2;
        eachSchematicOutline(shapes, function (outline) {
            for (var i = 0; i < outline.points.length; i++) {
                outline.points[i] = [
                    canvasSize[0] / 2 + (outline.points[i][0] - centerX) * scale,
                    canvasSize[1] / 2 + (outline.points[i][1] - centerY) * scale * directionY
                ];
            }
        });
        return { scale: scale, originX: canvasSize[0] / 2 - centerX * scale, originY: canvasSize[1] / 2 - centerY * scale * directionY };
    }

    /**
     * すべての部品の輪郭に処理をする
     * @param {Object[]} shapes - 模式図の部品
     * @param {function(Object): void} callback - 輪郭を受け取る関数
     * @returns {void}
     */
    function eachSchematicOutline(shapes, callback) {
        for (var i = 0; i < shapes.length; i++) {
            for (var j = 0; j < shapes[i].outlines.length; j++) callback(shapes[i].outlines[j]);
        }
    }

    /**
     * まとまりをすべて囲む、模式図での範囲を返す（グループは枠の分だけ広い）
     * @param {Object[]} shapes - 部品の配列（座標は描画域の px）
     * @param {boolean} isGroup - グループなら true
     * @returns {{left: number, top: number, right: number, bottom: number}} 範囲
     */
    function getSchematicCanvasBox(shapes, isGroup) {
        var canvasBox = { left: Infinity, top: Infinity, right: -Infinity, bottom: -Infinity };
        eachSchematicOutline(shapes, function (outline) {
            for (var i = 0; i < outline.points.length; i++) {
                canvasBox.left = Math.min(canvasBox.left, outline.points[i][0]);
                canvasBox.right = Math.max(canvasBox.right, outline.points[i][0]);
                canvasBox.top = Math.min(canvasBox.top, outline.points[i][1]);
                canvasBox.bottom = Math.max(canvasBox.bottom, outline.points[i][1]);
            }
        });
        var outset = isGroup ? SCHEMATIC_GROUP_FRAME_OUTSET : 0;
        return {
            left: canvasBox.left - outset, top: canvasBox.top - outset,
            right: canvasBox.right + outset, bottom: canvasBox.bottom + outset
        };
    }

    /**
     * 複数の輪郭を、穴が抜ける1本の多角形につなぐ。
     * 穴は向きを逆にし、始点どうしを往復の線（面積 0）で結ぶので、塗りの規則によらず抜ける
     * @param {Object[]} outlines - 輪郭
     * @returns {Array} [[x, y], …]
     */
    function joinSchematicOutlines(outlines) {
        if (outlines.length === 1) return outlines[0].points;
        var joined = [];
        var startPoint = outlines[0].points[0];
        for (var i = 0; i < outlines.length; i++) {
            var points = outlines[i].points;
            var depth = 0;
            for (var j = 0; j < outlines.length; j++) {
                if (j !== i && isPointInSchematicPolygon(points[0], outlines[j].points)) depth++;
            }
            /* 外側と穴を逆回りにそろえる / outer outlines and holes run in opposite directions */
            var isReversed = (getSchematicSignedArea(points) > 0) !== (depth % 2 === 0);
            for (var k = 0; k <= points.length; k++) {
                var pointIndex = k % points.length;
                joined.push(points[isReversed ? (points.length - pointIndex) % points.length : pointIndex]);
            }
            joined.push(startPoint);
        }
        return joined;
    }

    /**
     * 多角形の符号付き面積を返す（符号で回る向きがわかる）
     * @param {Array} points - [[x, y], …]
     * @returns {number} 面積
     */
    function getSchematicSignedArea(points) {
        var area = 0;
        for (var i = 0; i < points.length; i++) {
            var nextPoint = points[(i + 1) % points.length];
            area += points[i][0] * nextPoint[1] - nextPoint[0] * points[i][1];
        }
        return area / 2;
    }

    /**
     * 点が多角形の中にあるか
     * @param {number[]} point - [x, y]
     * @param {Array} polygon - [[x, y], …]
     * @returns {boolean} 中なら true
     */
    function isPointInSchematicPolygon(point, polygon) {
        var isInside = false;
        for (var i = 0, j = polygon.length - 1; i < polygon.length; j = i++) {
            var a = polygon[i], b = polygon[j];
            if ((a[1] > point[1]) !== (b[1] > point[1])) {
                var crossX = (b[0] - a[0]) * (point[1] - a[1]) / (b[1] - a[1]) + a[0];
                if (point[0] < crossX) isInside = !isInside;
            }
        }
        return isInside;
    }

    /**
     * 点が部品の外接矩形の中（SCHEMATIC_HIT_TOLERANCE の余裕つき）にあるか
     * @param {Object} shape - 模式図の部品（座標は px）
     * @param {number} x - 横の位置（px）
     * @param {number} y - 縦の位置（px）
     * @returns {boolean} 中なら true
     */
    function isPointNearSchematicShape(shape, x, y) {
        var minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
        eachSchematicOutline([shape], function (outline) {
            for (var i = 0; i < outline.points.length; i++) {
                minX = Math.min(minX, outline.points[i][0]);
                maxX = Math.max(maxX, outline.points[i][0]);
                minY = Math.min(minY, outline.points[i][1]);
                maxY = Math.max(maxY, outline.points[i][1]);
            }
        });
        return x >= minX - SCHEMATIC_HIT_TOLERANCE && x <= maxX + SCHEMATIC_HIT_TOLERANCE && y >= minY - SCHEMATIC_HIT_TOLERANCE && y <= maxY + SCHEMATIC_HIT_TOLERANCE;
    }

    /**
     * 明暗に合わせた配色を返す
     * @returns {Object} 名前 → RGBA
     */
    function getSchematicColors() {
        if (isDarkUI()) {
            return {
                background: [0.16, 0.16, 0.16, 1], frame: [0.4, 0.4, 0.4, 1], outline: [0.55, 0.75, 0.95, 1],
                groupFrame: [0.95, 0.65, 0.35, 1], groupFill: [0.27, 0.22, 0.17, 1],
                dragged: [1, 0.35, 0.35, 1],
                lineFrame: [0.7, 0.7, 0.7, 1], lineFill: [0.21, 0.21, 0.21, 1], /* 暗い地では K60 が沈むので明るくする / lighter than K60 so it shows on a dark background */
                dropFrame: [0.4, 0.85, 0.5, 1], dropFill: [0.17, 0.29, 0.2, 1],
                path: [0.22, 0.36, 0.5, 1], text: [0.28, 0.28, 0.28, 1], image: [0.33, 0.33, 0.33, 1], box: [0.33, 0.33, 0.33, 1]
            };
        }
        return {
            background: [1, 1, 1, 1], frame: [0.7, 0.7, 0.7, 1], outline: [0.15, 0.4, 0.65, 1],
            groupFrame: [0.85, 0.45, 0.1, 1], groupFill: [1, 0.95, 0.88, 1],
            dragged: [0.9, 0.1, 0.1, 1],
            lineFrame: [0.4, 0.4, 0.4, 1], lineFill: [0.96, 0.96, 0.96, 1], /* 行・列の枠は K60 / rows and columns are framed in K60 */
            dropFrame: [0.1, 0.6, 0.3, 1], dropFill: [0.87, 0.97, 0.89, 1],
            path: [0.78, 0.88, 0.97, 1], text: [0.95, 0.95, 0.95, 1], image: [0.88, 0.88, 0.88, 1], box: [0.88, 0.88, 0.88, 1]
        };
    }

    /**
     * 部品をずらした写しを返す
     * @param {Object} shape - 模式図の部品（座標は px）
     * @param {number} offsetX - 右へずらす量（px）
     * @param {number} offsetY - 下へずらす量（px）
     * @returns {Object} ずらした部品
     */
    function getOffsetSchematicShape(shape, offsetX, offsetY) {
        var outlines = [];
        for (var i = 0; i < shape.outlines.length; i++) {
            var points = [];
            for (var j = 0; j < shape.outlines[i].points.length; j++) {
                points.push([shape.outlines[i].points[j][0] + offsetX, shape.outlines[i].points[j][1] + offsetY]);
            }
            outlines.push({ points: points, closed: shape.outlines[i].closed });
        }
        return { kind: shape.kind, outlines: outlines, filled: shape.filled, text: shape.text };
    }

    /**
     * 点をつないだパスを今のパスにする
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Array} points - [[x, y], …]
     * @param {boolean} isClosed - 始点に戻すか
     * @returns {void}
     */
    function traceSchematicPoints(canvasGraphics, points, isClosed) {
        canvasGraphics.newPath();
        canvasGraphics.moveTo(points[0][0], points[0][1]);
        for (var i = 1; i < points.length; i++) canvasGraphics.lineTo(points[i][0], points[i][1]);
        if (isClosed) canvasGraphics.lineTo(points[0][0], points[0][1]);
    }

    /**
     * 部品1つを描く
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Object} shape - 模式図の部品（座標は px）
     * @param {Object} colors - getSchematicColors() の戻り値
     * @param {number} outlineWidth - 輪郭の太さ（px）
     * @param {number[]} outlineColor - 輪郭の色
     * @returns {void}
     */
    function drawSchematicShape(canvasGraphics, shape, colors, outlineWidth, outlineColor) {
        if (shape.filled) {
            traceSchematicPoints(canvasGraphics, joinSchematicOutlines(shape.outlines), true);
            canvasGraphics.fillPath(canvasGraphics.newBrush(canvasGraphics.BrushType.SOLID_COLOR, colors[shape.kind]));
        }
        var outlinePen = canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, outlineColor, outlineWidth);
        for (var i = 0; i < shape.outlines.length; i++) {
            traceSchematicPoints(canvasGraphics, shape.outlines[i].points, shape.outlines[i].closed);
            canvasGraphics.strokePath(outlinePen);
        }
        var corners = shape.outlines[0].points;
        if (shape.kind === "image") {
            /* 画像は対角線で示す / images are marked with diagonals */
            traceSchematicPoints(canvasGraphics, [corners[0], corners[2]], false);
            canvasGraphics.strokePath(outlinePen);
            traceSchematicPoints(canvasGraphics, [corners[1], corners[3]], false);
            canvasGraphics.strokePath(outlinePen);
        } else if (shape.kind === "text" && shape.text) {
            drawSchematicText(canvasGraphics, shape.text, corners, outlinePen);
        }
    }

    /**
     * 指定した文字サイズでの、文字列の幅と高さを返す。
     * Illustrator の measureString は文字サイズの指定を無視して 13px 相当で測るので、比率で直す
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {string} text - 文字列
     * @param {number} fontSize - 文字サイズ（px）
     * @returns {number[]} [幅, 高さ]（px）
     */
    function measureSchematicText(canvasGraphics, text, fontSize) {
        if (schematicIgnoresFontSize === null) {
            schematicIgnoresFontSize = measureThumbnailText(canvasGraphics, "MMMM", getThumbnailFont(canvasGraphics, 10))[0] ===
                measureThumbnailText(canvasGraphics, "MMMM", getThumbnailFont(canvasGraphics, 20))[0];
        }
        var measuredSize = measureThumbnailText(canvasGraphics, text, getThumbnailFont(canvasGraphics, fontSize));
        var sizeRatio = schematicIgnoresFontSize ? fontSize / SCHEMATIC_MEASURED_FONT_SIZE : 1;
        return [measuredSize[0] * sizeRatio, measuredSize[1] * sizeRatio];
    }

    /**
     * 枠に収まる大きさで文字を描く（小さくなりすぎるときは描かない）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {string} text - 文字列
     * @param {Array} corners - 枠の角（左上・右上・右下・左下）
     * @param {ScriptUIPen} textPen - 文字の色
     * @returns {void}
     */
    function drawSchematicText(canvasGraphics, text, corners, textPen) {
        var boxWidth = corners[2][0] - corners[0][0], boxHeight = corners[2][1] - corners[0][1];
        var fontSize = Math.floor(Math.min(SCHEMATIC_TEXT_MAX_SIZE, boxHeight * 0.7));
        while (fontSize >= SCHEMATIC_TEXT_MIN_SIZE) {
            var textFont = getThumbnailFont(canvasGraphics, fontSize);
            var textSize = measureSchematicText(canvasGraphics, text, fontSize);
            if (textSize[0] <= boxWidth - 4 && textSize[1] <= boxHeight) {
                canvasGraphics.drawString(text, textPen, corners[0][0] + (boxWidth - textSize[0]) / 2,
                    corners[0][1] + (boxHeight - textSize[1]) / 2, textFont);
                return;
            }
            fontSize--;
        }
    }

    /**
     * グループの中の図形を、破線の枠で囲む
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Object} unit - まとまり
     * @param {number} shiftX - 右へずらす量（px）
     * @param {number} shiftY - 下へずらす量（px）
     * @param {Object} colors - getSchematicColors() の戻り値
     * @param {number} frameWidth - 枠の太さ（px）
     * @returns {void}
     */
    function drawSchematicGroupFrame(canvasGraphics, unit, shiftX, shiftY, colors, frameWidth) {
        var left = unit.canvasBox.left + shiftX, top = unit.canvasBox.top + shiftY;
        var right = unit.canvasBox.right + shiftX, bottom = unit.canvasBox.bottom + shiftY;
        var framePen = canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, colors.groupFrame, frameWidth);
        var dashStep = SCHEMATIC_GROUP_FRAME_DASH[0] + SCHEMATIC_GROUP_FRAME_DASH[1];
        /* ScriptUI に破線は無いので、短い線を並べる / ScriptUI has no dashed pen, so draw short segments */
        for (var x = left; x < right; x += dashStep) {
            var dashRight = Math.min(x + SCHEMATIC_GROUP_FRAME_DASH[0], right);
            traceSchematicPoints(canvasGraphics, [[x, top], [dashRight, top]], false);
            canvasGraphics.strokePath(framePen);
            traceSchematicPoints(canvasGraphics, [[x, bottom], [dashRight, bottom]], false);
            canvasGraphics.strokePath(framePen);
        }
        for (var y = top; y < bottom; y += dashStep) {
            var dashBottom = Math.min(y + SCHEMATIC_GROUP_FRAME_DASH[0], bottom);
            traceSchematicPoints(canvasGraphics, [[left, y], [left, dashBottom]], false);
            canvasGraphics.strokePath(framePen);
            traceSchematicPoints(canvasGraphics, [[right, y], [right, dashBottom]], false);
            canvasGraphics.strokePath(framePen);
        }
    }

    /**
     * まとまりの左上に、文字の札（番号など）を描く（札より小さい図形には描かない）
     * @param {ScriptUIGraphics} canvasGraphics - 描画先
     * @param {Object} unit - まとまり
     * @param {string} badgeText - 札の文字
     * @param {number} shiftX - 右へずらす量（px）
     * @param {number} shiftY - 下へずらす量（px）
     * @param {Object} colors - getSchematicColors() の戻り値
     * @returns {void}
     */
    function drawSchematicBadge(canvasGraphics, unit, badgeText, shiftX, shiftY, colors) {
        var badgeFont = getThumbnailFont(canvasGraphics, SCHEMATIC_BADGE_FONT_SIZE);
        var badgeTextSize = measureSchematicText(canvasGraphics, badgeText, SCHEMATIC_BADGE_FONT_SIZE);
        var badgeWidth = badgeTextSize[0] + SCHEMATIC_BADGE_PADDING[0] * 2, badgeHeight = badgeTextSize[1] + SCHEMATIC_BADGE_PADDING[1] * 2;
        if (unit.canvasBox.right - unit.canvasBox.left < badgeWidth && unit.canvasBox.bottom - unit.canvasBox.top < badgeHeight) return;
        var badgeLeft = unit.canvasBox.left + shiftX, badgeTop = unit.canvasBox.top + shiftY;
        fillThumbnailRect(canvasGraphics, badgeLeft, badgeTop, badgeWidth, badgeHeight, unit.isGroup ? colors.groupFrame : colors.outline);
        canvasGraphics.drawString(badgeText, canvasGraphics.newPen(canvasGraphics.PenType.SOLID_COLOR, colors.background, 1),
            badgeLeft + SCHEMATIC_BADGE_PADDING[0], badgeTop + SCHEMATIC_BADGE_PADDING[1], badgeFont);
    }

    // 模式図（再利用パーツ）ここまで / End of the reusable schematic

    // 模式図から1つ選ぶ（再利用パーツ） / Schematic picker (reusable)

    /**
     * オブジェクトの模式図を描き、クリックで1つ選べるようにする
     * @param {Window|Panel|Group} parent - 追加先
     * @param {PageItem[]} items - 選ぶ対象（選択と同じ、前面→背面の順）
     * @param {number[]} canvasSize - 描画域の [幅, 高さ]（px）
     * @param {Object} [pickerOptions] - selectedIndex（最初に選んでおく番号）/ badgeText（選んだ図形に付ける札の文字）/ onChange（選び直したときに番号を渡して呼ぶ関数）
     * @returns {{canvas: Group, getIndex: Function, setIndex: Function}} canvas＝描画域、getIndex()＝選んでいる番号（描けるものが無ければ -1）、setIndex(index)＝選び直す（onChange は呼ばない）
     */
    function addSchematicPicker(parent, items, canvasSize, pickerOptions) {
        var settings = pickerOptions || {};
        var colors = getSchematicColors();
        var units = collectSchematicUnits(items);
        var allShapes = [];
        var i;
        for (i = 0; i < units.length; i++) allShapes = allShapes.concat(units[i].shapes);
        if (units.length > 0) fitSchematicToCanvas(allShapes, canvasSize);
        for (i = 0; i < units.length; i++) units[i].canvasBox = getSchematicCanvasBox(units[i].shapes, units[i].isGroup);
        var selectedUnit = findUnitByIndex(settings.selectedIndex) || units[0] || null;

        var pickerCanvas = addThumbnailCanvas(parent, canvasSize, function (canvasGraphics, canvasWidth, canvasHeight) {
            fillThumbnailRect(canvasGraphics, 0, 0, canvasWidth, canvasHeight, colors.background);
            for (var j = 0; j < units.length; j++) {
                /* グループの地色は、ほかの図形を隠さないようにいちばん背面に描く / group fills go at the back so they hide nothing */
                if (units[j].isGroup) fillBox(canvasGraphics, units[j].canvasBox);
            }
            for (var k = 0; k < units.length; k++) {
                if (units[k] !== selectedUnit) drawUnitShapes(canvasGraphics, units[k], 1);
            }
            /* 選んだものは、ほかに隠れないようにいちばん前面に太い輪郭で描く / the chosen one goes on top with a thick outline */
            if (selectedUnit) {
                drawUnitShapes(canvasGraphics, selectedUnit, 3);
                if (settings.badgeText) drawSchematicBadge(canvasGraphics, selectedUnit, settings.badgeText, 0, 0, colors);
            }
            strokeThumbnailRect(canvasGraphics, 0, 0, canvasWidth, canvasHeight, colors.frame);
        });
        pickerCanvas.addEventListener("mousedown", function (mouseEvent) {
            var clickedUnit = findUnitAtPoint(mouseEvent.clientX, mouseEvent.clientY);
            if (!clickedUnit || clickedUnit === selectedUnit) return;
            selectedUnit = clickedUnit;
            redrawThumbnailCanvas(pickerCanvas);
            if (settings.onChange) settings.onChange(selectedUnit.itemIndex);
        });

        function fillBox(canvasGraphics, box) {
            fillThumbnailRect(canvasGraphics, box.left, box.top, box.right - box.left, box.bottom - box.top, colors.groupFill);
        }

        function drawUnitShapes(canvasGraphics, unit, outlineWidth) {
            if (unit.isGroup) drawSchematicGroupFrame(canvasGraphics, unit, 0, 0, colors, outlineWidth);
            for (var n = 0; n < unit.shapes.length; n++) drawSchematicShape(canvasGraphics, unit.shapes[n], colors, outlineWidth, colors.outline);
        }

        function findUnitByIndex(itemIndex) {
            for (var n = 0; n < units.length; n++) {
                if (units[n].itemIndex === itemIndex) return units[n];
            }
            return null;
        }

        /* 前面のものから探す。図形に当たらなければ、グループの枠の中のアキも当たりにする
           Search from the front; if no shape is hit, the space inside a group frame counts too */
        function findUnitAtPoint(x, y) {
            var n;
            for (n = units.length - 1; n >= 0; n--) {
                for (var m = 0; m < units[n].shapes.length; m++) {
                    if (isPointNearSchematicShape(units[n].shapes[m], x, y)) return units[n];
                }
            }
            for (n = units.length - 1; n >= 0; n--) {
                var box = units[n].canvasBox;
                if (units[n].isGroup && x >= box.left && x <= box.right && y >= box.top && y <= box.bottom) return units[n];
            }
            return null;
        }

        return {
            canvas: pickerCanvas,
            getIndex: function () { return selectedUnit ? selectedUnit.itemIndex : -1; },
            setIndex: function (itemIndex) {
                selectedUnit = findUnitByIndex(itemIndex) || selectedUnit;
                redrawThumbnailCanvas(pickerCanvas);
            }
        };
    }

    // 模式図から1つ選ぶ（再利用パーツ）ここまで / End of the reusable schematic picker

})();
