#target photoshop
// ============================================================================
//  气泡贴纸助手  BubbleSticker  v1.2.4
//  Photoshop 2023 / 2024 / 2025 / 2026 及以上（Windows，中文界面优先）
//
//  作用：给「气泡贴纸」图片自动加文字 —— 文字永远在气泡正中央；
//        大段文字自动缩放换行，不会顶出气泡；
//        气泡可以左右镜像 / 上下镜像 / 调不透明度，文字完全不受影响。
//
//  用法：先在「图层」面板选中气泡贴纸图层，再
//        菜单「文件 > 脚本 > 浏览...」选择本文件；
//        推荐把本文件复制到 Photoshop 的 Presets\Scripts 文件夹，
//        以后直接「文件 > 脚本 > 气泡贴纸助手」打开。
//
//  卸载：删掉本文件即可，不改注册表、不写系统目录。
// ============================================================================

(function () {

    var VERSION = "1.2.4";
    var TEXT_NAME = "气泡文字";
    var TMP_CHANNEL = "气泡贴纸_临时选区";
    var TEST_MODE = !!$.global.BUBBLE_STICKER_TEST_MODE;

    // ========================================================================
    //  一、基础小工具（全部 ES3 写法，兼容所有 PS 版本）
    // ========================================================================

    function toPx(v) {
        if (v && typeof v.as === "function") { return v.as("px"); }
        return Number(v) || 0;
    }
    function round2(v) { return Math.round(v * 100) / 100; }
    function clampNum(v, a, b) { return v < a ? a : (v > b ? b : v); }
    function numOr(v, def) {
        var n = parseFloat(String(v));
        return isNaN(n) ? def : n;
    }
    function trimStr(s) {
        return String(s == null ? "" : s).replace(/^\s+|\s+$/g, "");
    }
    function normNewlines(s) {
        s = String(s == null ? "" : s);
        s = s.replace(/\r\n/g, "\n");
        s = s.replace(/\r/g, "\n");
        s = s.replace(/\n/g, "\r");
        return s;
    }
    function errMsg(e) {
        var msg = "";
        try { msg = e.message ? e.message : String(e); } catch (e2) { msg = String(e); }
        return msg;
    }

    // 像素 <-> Photoshop 文字属性（点）：TextItem 的 size / width / height / position
    // 在 ExtendScript 里都以「点」为直接数值，所以统一在这里换算，任何分辨率都不会错。
    function ptOf(doc, pxVal) {
        return new UnitValue(pxVal * 72 / doc.resolution, "pt");
    }

    function layerIdOf(layer) {
        try { return layer.id; } catch (e) { return -1; }
    }
    function isArtLayer(l) { return !!l && l.typename === "ArtLayer"; }
    function isLayerSet(l) { return !!l && l.typename === "LayerSet"; }
    function isTextLayer(l) {
        try { return isArtLayer(l) && l.kind === LayerKind.TEXT; } catch (e) { return false; }
    }
    function layerNameOf(l) {
        try { return String(l.name); } catch (e) { return ""; }
    }
    function isOurTextLayer(l) {
        return isTextLayer(l) && layerNameOf(l) === TEXT_NAME;
    }

    // 图层内容包围盒（像素）。透明贴纸 = 实际有像素的范围；置入的智能对象 = 置入框。
    function layerBoundsPx(layer) {
        var b = layer.bounds;
        var l = toPx(b[0]), t = toPx(b[1]), r = toPx(b[2]), bo = toPx(b[3]);
        return {
            l: l, t: t, r: r, b: bo,
            w: r - l, h: bo - t,
            cx: (l + r) / 2, cy: (t + bo) / 2
        };
    }

    function layersOf(container) {
        try { return container.layers; } catch (e) { return []; }
    }

    function indexInParent(layer) {
        var par = layer.parent;
        if (!par) { return -1; }
        var list = layersOf(par);
        var id = layerIdOf(layer);
        for (var i = 0; i < list.length; i++) {
            if (layerIdOf(list[i]) === id) { return i; }
        }
        // 万一拿不到 id，就退回按名字找
        var nm = layerNameOf(layer);
        for (var j = 0; j < list.length; j++) {
            if (layerNameOf(list[j]) === nm) { return j; }
        }
        return -1;
    }

    function colorFromRGB(r, g, b) {
        var c = new SolidColor();
        c.rgb.red = clampNum(Math.round(r), 0, 255);
        c.rgb.green = clampNum(Math.round(g), 0, 255);
        c.rgb.blue = clampNum(Math.round(b), 0, 255);
        return c;
    }
    function colorToRGB(c) {
        try {
            return { r: Math.round(c.rgb.red), g: Math.round(c.rgb.green), b: Math.round(c.rgb.blue) };
        } catch (e) {
            return { r: 0, g: 0, b: 0 };
        }
    }
    function hex2(n) {
        var s = Math.round(n).toString(16).toUpperCase();
        return s.length < 2 ? "0" + s : s;
    }
    function rgbToHex(c) {
        return "#" + hex2(c.r) + hex2(c.g) + hex2(c.b);
    }

    // 用 suspendHistory 把一次操作合成一步撤销；失败时退回直接执行
    function runHistory(label, fn) {
        var doc = app.activeDocument;
        $.global.__bubbleStickerFn = fn;
        $.global.__bubbleStickerResult = null;
        var ok = false;
        try {
            doc.suspendHistory(label, "$.global.__bubbleStickerResult = $.global.__bubbleStickerFn();");
            ok = true;
        } catch (e) {
            ok = false;
        }
        var result = $.global.__bubbleStickerResult;
        $.global.__bubbleStickerFn = null;
        $.global.__bubbleStickerResult = null;
        if (!ok) {
            result = fn();
        }
        return result;
    }

    // ========================================================================
    //  二、选区保护（镜像时不能误伤用户的选区）
    // ========================================================================

    function saveSelection(doc) {
        var st = { saved: false, channel: null };
        try {
            var b = doc.selection.bounds; // 没有选区会抛异常
            if (b && b.length === 4) {
                var ch = doc.channels.add();
                try { ch.name = TMP_CHANNEL; } catch (e0) { }
                doc.selection.store(ch);
                st.saved = true;
                st.channel = ch;
            }
        } catch (e1) { }
        return st;
    }
    function restoreSelection(doc, st) {
        try {
            if (st && st.saved && st.channel) { doc.selection.load(st.channel); }
        } catch (e1) { }
        try {
            if (st && st.channel) { st.channel.remove(); }
        } catch (e2) { }
    }
    function deselectQuiet(doc) {
        try { doc.selection.deselect(); } catch (e) { }
    }

    // ========================================================================
    //  三、识别「气泡图层 / 文字图层」
    // ========================================================================

    function findSiblingTextAbove(bubble) {
        // 只认「正上方紧挨着」的 气泡文字 图层，避免误删别的贴纸的文字
        var idx = indexInParent(bubble);
        if (idx <= 0) { return null; }
        var list = layersOf(bubble.parent);
        if (idx - 1 < 0) { return null; }
        var cand = list[idx - 1];
        if (isOurTextLayer(cand)) { return cand; }
        return null;
    }

    function findTextInsideGroup(group) {
        var list = layersOf(group);
        for (var i = 0; i < list.length; i++) {
            if (isOurTextLayer(list[i])) { return { text: list[i], index: i }; }
        }
        return null;
    }

    // 根据当前选中的图层，推出 { bubble, textLayer, parent, note }
    function resolveTargets(doc) {
        var active = null;
        try { active = doc.activeLayer; } catch (e) { }
        if (!active) { return { error: "当前没有选中的图层。请先在「图层」面板里选中气泡贴纸图层。" }; }

        // 1) 选中的是插件自己生成的气泡文字图层 → 自动找它下面的气泡
        if (isOurTextLayer(active)) {
            var idx = indexInParent(active);
            var list = layersOf(active.parent);
            var below = (idx >= 0 && idx + 1 < list.length) ? list[idx + 1] : null;
            if (!below) {
                return { error: "当前选中的是「气泡文字」图层，但下方没有找到气泡图层。请选中气泡贴纸图层后再打开。" };
            }
            return { bubble: below, textLayer: active, parent: below.parent, note: "已从文字层自动识别下方气泡" };
        }

        // 2) 选中的是一个图层组：先看组里有没有插件生成的气泡文字
        if (isLayerSet(active)) {
            var found = findTextInsideGroup(active);
            if (found && found.index + 1 < layersOf(active).length) {
                var childList = layersOf(active);
                var bub2 = childList[found.index + 1];
                if (!isTextLayer(bub2)) {
                    return { bubble: bub2, textLayer: found.text, parent: active, note: "已从组内文字层识别气泡" };
                }
            }
            // 否则把这个组本身当气泡（文字放到组的上方）
            return { bubble: active, textLayer: null, parent: active.parent, note: "" };
        }

        // 3) 普通图层：默认当下是气泡；再看正上方有没有已有的气泡文字
        if (!isArtLayer(active)) {
            return { error: "当前选中的图层无法作为气泡使用，请选中气泡贴纸图层。" };
        }
        if (isTextLayer(active)) {
            return { error: "当前选中的是普通文字图层，不是气泡贴纸。请先选中气泡贴纸图层。" };
        }
        var above = findSiblingTextAbove(active);
        return { bubble: active, textLayer: above, parent: active.parent, note: above ? "已读取该气泡原有的文字" : "" };
    }

    function checkBubbleUsable(bubble) {
        if (!bubble) { return "没有气泡图层。"; }
        var b;
        try { b = layerBoundsPx(bubble); } catch (e) { return "无法读取气泡图层的大小。"; }
        if (b.w < 8 || b.h < 8) {
            return "气泡图层太小或没有可见内容（" + round2(b.w) + " × " + round2(b.h) + " px）。请换一个图层。";
        }
        return "";
    }

    // ========================================================================
    //  三·五、分析气泡「主体区域」（排除小尾巴 / 省略号小圈 / 尖刺等）
    //  方法：把气泡图层单独放进临时文档 → 存成 BMP → 直接读 BMP 像素，
    //        按行统计墨迹范围，找出「主体」行段，得到主体包围盒和视觉中心。
    //        这样带尾巴的气泡，文字也会居中在圆泡里，而不是被尾巴拉低。
    // ========================================================================

    function tempBmpPath() {
        var f = null;
        try { f = Folder.temp; } catch (e) { f = null; }
        var base = f ? f.fsName : "C:/Windows/Temp";
        var stamp = (new Date().getTime()) + "_" + Math.floor(Math.random() * 100000);
        return base + "/bubble_sticker_" + stamp + ".bmp";
    }

    function readBmpBody(file, w, h) {
        var f = new File(file);
        f.encoding = "BINARY";
        if (!f.open("r")) { return null; }
        var result = null;
        try {
            var head = f.read(54);
            if (!head || head.length < 54) { f.close(); return null; }
            function u16(s, o) { return s.charCodeAt(o) + (s.charCodeAt(o + 1) << 8); }
            function u32(s, o) {
                return s.charCodeAt(o) + (s.charCodeAt(o + 1) << 8) +
                    (s.charCodeAt(o + 2) << 16) + (s.charCodeAt(o + 3) << 24);
            }
            var dataOffset = u32(head, 10);
            var bmpW = u32(head, 18);
            var signedH = u32(head, 22) | 0;
            var bpp = u16(head, 28);
            if (bpp !== 24) { f.close(); return null; }
            var topDown = signedH < 0;
            var H = Math.abs(signedH);
            var W = bmpW;
            if (W < 8 || H < 8) { f.close(); return null; }
            var rowStride = (W * 3 + 3) & ~3;
            var stepX = Math.ceil(W / 420);
            if (stepX < 1) { stepX = 1; }
            var stepY = Math.ceil(H / 420);
            if (stepY < 1) { stepY = 1; }
            var sampleCols = Math.ceil(W / stepX);

            // 逐行扫描：找出每行「被墨迹夹在中间的白色长条」= 气泡内部宽度
            var sampY = [], runS = [], runE = [];
            for (var y = 0; y < H; y += stepY) {
                var rowIdx = topDown ? y : (H - 1 - y);
                var pos = dataOffset + rowIdx * rowStride;
                f.seek(pos);
                var line = f.read(rowStride);
                if (!line || line.length < rowStride) { break; }
                var bestS = -1, bestE = -1, bestLen = 0;
                var curS = -1;
                for (var s = 0; s < sampleCols; s++) {
                    var x = s * stepX;
                    var o = x * 3;
                    if (o + 2 >= line.length) { break; }
                    var bl = line.charCodeAt(o), gr = line.charCodeAt(o + 1), rd = line.charCodeAt(o + 2);
                    var lum = (rd + gr + bl) / 3;
                    if (lum >= 240) {
                        if (curS < 0) { curS = s; }
                    } else {
                        if (curS >= 0) {
                            var e = s - 1;
                            var len = e - curS + 1;
                            // 只认两侧都被墨迹包围的白色段（排除画面外空白）
                            if (curS > 0 && e < sampleCols - 1 && len > bestLen) {
                                bestLen = len; bestS = curS; bestE = e;
                            }
                            curS = -1;
                        }
                    }
                }
                if (bestLen >= 2) {
                    sampY.push(y); runS.push(bestS); runE.push(bestE);
                }
            }
            f.close();
            if (sampY.length < 3) { return null; }

            var maxRun = 0, i;
            for (i = 0; i < sampY.length; i++) {
                var rl = runE[i] - runS[i] + 1;
                if (rl > maxRun) { maxRun = rl; }
            }
            var thr = maxRun * 0.55;

            // 连续「主体行」段（行内部宽度 ≥ 最大内部宽度的 55%）
            var bestTopS = -1, bestBotS = -1, bestCnt = 0, runStart = -1;
            for (i = 0; i < sampY.length; i++) {
                var isBody = ((runE[i] - runS[i] + 1) >= thr);
                if (isBody) {
                    if (runStart < 0) { runStart = i; }
                } else if (runStart >= 0) {
                    if (i - runStart > bestCnt) { bestCnt = i - runStart; bestTopS = runStart; bestBotS = i - 1; }
                    runStart = -1;
                }
            }
            if (runStart >= 0 && sampY.length - runStart > bestCnt) {
                bestCnt = sampY.length - runStart; bestTopS = runStart; bestBotS = sampY.length - 1;
            }
            if (bestTopS < 0) { return null; }
            if (bestBotS <= bestTopS) { return null; }

            var bodyT = sampY[bestTopS] - Math.floor(stepY / 2);
            if (bodyT < 0) { bodyT = 0; }
            var bodyB = sampY[bestBotS] + Math.floor(stepY / 2);
            if (bodyB > H - 1) { bodyB = H - 1; }

            // 水平范围：主体行内部白色段的最左 / 最右
            var minL = 1e9, maxR = -1, sumC = 0, cnt = 0;
            for (i = bestTopS; i <= bestBotS; i++) {
                var l = runS[i] * stepX;
                var r = runE[i] * stepX + (stepX - 1);
                if (l < minL) { minL = l; }
                if (r > maxR) { maxR = r; }
                sumC += (l + r) / 2;
                cnt++;
            }
            if (cnt < 1) { return null; }
            var bw = maxR - minL + 1, bh = bodyB - bodyT + 1;
            if (bw < W * 0.3 || bh < H * 0.2) { return null; }

            result = {
                bodyL: minL, bodyT: bodyT, bodyR: maxR, bodyB: bodyB,
                cx: (minL + maxR) / 2,
                cy: (bodyT + bodyB) / 2
            };
        } catch (e) {
            try { if (f.isOpen) { f.close(); } } catch (e2) { }
        }
        return result;
    }
    // 返回气泡主体区域（文档坐标，像素），失败返回 null
    function computeBodyBox(doc, bubble) {
        var b;
        try { b = layerBoundsPx(bubble); } catch (e0) { return null; }
        if (b.w < 8 || b.h < 8) { return null; }
        if (b.w * b.h > 4500000) { return null; }
        try {
            if (doc.mode !== DocumentMode.RGB) { return null; }
            if (doc.bitsPerChannel !== BitsPerChannelType.EIGHT) { return null; }
        } catch (e1) { return null; }

        var tmpDoc = null;
        var bmpFile = null;
        var result = null;
        try {
            var wPx = Math.ceil(b.w), hPx = Math.ceil(b.h);
            tmpDoc = app.documents.add(new UnitValue(wPx, "px"), new UnitValue(hPx, "px"), 72,
                "气泡贴纸_临时分析", NewDocumentMode.RGB, DocumentFill.WHITE);
            // 复制图层要求「源文档」在最前面：先把原文档切回前台，再复制进临时文档
            app.activeDocument = doc;
            var dup = bubble.duplicate(tmpDoc, ElementPlacement.PLACEATBEGINNING);
            app.activeDocument = tmpDoc;
            dup.translate(new UnitValue(-b.l, "px"), new UnitValue(-b.t, "px"));
            tmpDoc.flatten();
            var bmpPathStr = tempBmpPath();
            bmpFile = new File(bmpPathStr);
            var opt = new BMPSaveOptions();
            try { opt.alphaChannels = false; } catch (e2) { }
            try { opt.depth = BMPDepthType.TWENTYFOUR; } catch (e3) { }
            try { opt.rleCompression = false; } catch (e4) { }
            try { opt.flipRowOrder = false; } catch (e5) { }
            tmpDoc.saveAs(bmpFile, opt, true, Extension.LOWERCASE);
            tmpDoc.close(SaveOptions.DONOTSAVECHANGES);
            tmpDoc = null;
            var raw = readBmpBody(bmpPathStr, wPx, hPx);
            if (raw) {
                result = {
                    l: b.l + raw.bodyL,
                    t: b.t + raw.bodyT,
                    r: b.l + raw.bodyR,
                    b: b.t + raw.bodyB,
                    w: raw.bodyR - raw.bodyL + 1,
                    h: raw.bodyB - raw.bodyT + 1,
                    cx: b.l + raw.cx,
                    cy: b.t + raw.cy
                };
            }
        } catch (e6) {
            result = null;
        }
        try { if (tmpDoc) { tmpDoc.close(SaveOptions.DONOTSAVECHANGES); } } catch (e7) { }
        try { if (bmpFile && bmpFile.exists) { bmpFile.remove(); } } catch (e8) { }
        try { app.activeDocument = doc; } catch (e9) { }
        return result;
    }

    // ========================================================================
    //  三·六、内置气泡形状库（直接在 Photoshop 里画出来，不依赖任何外部图片）
    // ========================================================================

    function shapeArcPts(cx, cy, rx, ry, a0, a1, steps) {
        var pts = [];
        for (var i = 0; i <= steps; i++) {
            var a = a0 + (a1 - a0) * i / steps;
            pts.push([cx + Math.cos(a) * rx, cy + Math.sin(a) * ry]);
        }
        return pts;
    }

    function shapeRoundRect(x0, y0, x1, y1, r, steps) {
        var pts = [];
        pts = pts.concat(shapeArcPts(x0 + r, y0 + r, r, r, Math.PI, Math.PI * 1.5, steps));
        pts = pts.concat(shapeArcPts(x1 - r, y0 + r, r, r, Math.PI * 1.5, Math.PI * 2, steps));
        pts = pts.concat(shapeArcPts(x1 - r, y1 - r, r, r, 0, Math.PI * 0.5, steps));
        pts = pts.concat(shapeArcPts(x0 + r, y1 - r, r, r, Math.PI * 0.5, Math.PI, steps));
        return pts;
    }

    function shapeRoundRectTail(x0, y0, x1, y1, r, tx0, tx1, tipX, tipY, steps) {
        var pts = [];
        pts = pts.concat(shapeArcPts(x0 + r, y0 + r, r, r, Math.PI, Math.PI * 1.5, steps));
        pts = pts.concat(shapeArcPts(x1 - r, y0 + r, r, r, Math.PI * 1.5, Math.PI * 2, steps));
        pts = pts.concat(shapeArcPts(x1 - r, y1 - r, r, r, 0, Math.PI * 0.5, steps));
        pts.push([tx1, y1]);
        pts.push([tipX, tipY]);
        pts.push([tx0, y1]);
        pts = pts.concat(shapeArcPts(x0 + r, y1 - r, r, r, Math.PI * 0.5, Math.PI, steps));
        return pts;
    }

    function shapeEllipseTail(cx, cy, rx, ry, a1, a2, tipX, tipY, steps) {
        var pts = [];
        var total = Math.PI * 2 - (a2 - a1);
        for (var i = 0; i <= steps; i++) {
            var a = a2 + total * i / steps;
            pts.push([cx + Math.cos(a) * rx, cy + Math.sin(a) * ry]);
        }
        pts.push([tipX, tipY]);
        return pts;
    }

    function shapeBlob(cx, cy, rx, ry, harm, steps) {
        var pts = [];
        for (var i = 0; i < steps; i++) {
            var a = Math.PI * 2 * i / steps;
            var k = 1 + harm.a1 * Math.sin(harm.k1 * a + harm.p1)
                      + harm.a2 * Math.sin(harm.k2 * a + harm.p2)
                      + harm.a3 * Math.sin(harm.k3 * a + harm.p3);
            pts.push([cx + Math.cos(a) * rx * k, cy + Math.sin(a) * ry * k]);
        }
        return pts;
    }

    function shapeBlobTail(cx, cy, rx, ry, harm, a1, a2, tipX, tipY, steps) {
        var pts = [];
        var total = Math.PI * 2 - (a2 - a1);
        for (var i = 0; i <= steps; i++) {
            var a = a2 + total * i / steps;
            var k = 1 + harm.a1 * Math.sin(harm.k1 * a + harm.p1)
                      + harm.a2 * Math.sin(harm.k2 * a + harm.p2)
                      + harm.a3 * Math.sin(harm.k3 * a + harm.p3);
            pts.push([cx + Math.cos(a) * rx * k, cy + Math.sin(a) * ry * k]);
        }
        pts.push([tipX, tipY]);
        return pts;
    }

    function shapeBurst(cx, cy, rx, ry, spikes, innerRatio, jitter, seed) {
        var pts = [];
        var s = seed || 12345;
        function rnd() {
            s = (s * 1103515245 + 12345) % 2147483648;
            return s / 2147483648;
        }
        for (var i = 0; i < spikes * 2; i++) {
            var a = Math.PI * i / spikes;
            var base = (i % 2 === 0) ? 1 : innerRatio;
            var j = 1 + (rnd() - 0.5) * 2 * jitter * (i % 2 === 0 ? 1 : 0.7);
            pts.push([cx + Math.cos(a) * rx * base * j, cy + Math.sin(a) * ry * base * j]);
        }
        return pts;
    }

    function shapeRotate(pts, cx, cy, deg) {
        var rad = deg * Math.PI / 180;
        var ca = Math.cos(rad), sa = Math.sin(rad);
        var out = [];
        for (var i = 0; i < pts.length; i++) {
            var dx = pts[i][0] - cx, dy = pts[i][1] - cy;
            out.push([cx + dx * ca - dy * sa, cy + dx * sa + dy * ca]);
        }
        return out;
    }

    function shapeBBox(pts) {
        var l = 1e9, t = 1e9, r = -1e9, b = -1e9;
        for (var i = 0; i < pts.length; i++) {
            if (pts[i][0] < l) { l = pts[i][0]; }
            if (pts[i][0] > r) { r = pts[i][0]; }
            if (pts[i][1] < t) { t = pts[i][1]; }
            if (pts[i][1] > b) { b = pts[i][1]; }
        }
        return [l, t, r, b];
    }

    function shapeRotateBox(box, cx, cy, deg) {
        var pts = [[box[0], box[1]], [box[2], box[1]], [box[2], box[3]], [box[0], box[3]]];
        return shapeBBox(shapeRotate(pts, cx, cy, deg));
    }

    function makeShapeDefs() {
        var defs = [];

        defs.push({ name: "方形对话气泡", aspect: 0.78, build: function () {
            return { pts: shapeRoundRectTail(0.04, 0.03, 0.96, 0.73, 0.12, 0.52, 0.76, 0.65, 0.99, 8),
                     body: [0.07, 0.06, 0.93, 0.70], extras: [] };
        } });

        defs.push({ name: "长方形气泡", aspect: 0.52, build: function () {
            return { pts: shapeRoundRectTail(0.03, 0.04, 0.97, 0.66, 0.10, 0.44, 0.62, 0.93, 0.99, 8),
                     body: [0.06, 0.07, 0.94, 0.62], extras: [] };
        } });

        defs.push({ name: "椭圆对话气泡", aspect: 0.40, build: function () {
            return { pts: shapeEllipseTail(0.50, 0.40, 0.47, 0.36, 0.90, 1.45, 0.95, 0.98, 48),
                     body: [0.12, 0.12, 0.88, 0.66], extras: [] };
        } });

        defs.push({ name: "椭圆气泡 2", aspect: 0.67, build: function () {
            var bb = [0.12, 0.14, 0.88, 0.68];
            var pts = shapeEllipseTail(0.50, 0.42, 0.46, 0.34, 2.05, 2.55, 0.08, 0.98, 48);
            pts = shapeRotate(pts, 0.5, 0.5, -7);
            return { pts: pts, body: shapeRotateBox(bb, 0.5, 0.5, -7), extras: [] };
        } });

        defs.push({ name: "云朵思考气泡", aspect: 0.76, build: function () {
            var hm = { a1: 0.10, k1: 7, p1: 0.9, a2: 0.05, k2: 11, p2: 2.2, a3: 0.032, k3: 5, p3: 4.0 };
            return { pts: shapeBlob(0.41, 0.41, 0.41, 0.34, hm, 120),
                     body: [0.13, 0.15, 0.72, 0.68],
                     extras: [[0.73, 0.79, 0.076], [0.86, 0.88, 0.052], [0.95, 0.96, 0.030]] };
        } });

        defs.push({ name: "爆炸气泡", aspect: 1.00, build: function () {
            return { pts: shapeBurst(0.47, 0.45, 0.47, 0.43, 12, 0.70, 0.10, 777),
                     body: [0.25, 0.27, 0.71, 0.65], extras: [] };
        } });

        defs.push({ name: "手绘气泡", aspect: 0.55, build: function () {
            var hm = { a1: 0.05, k1: 5, p1: 1.2, a2: 0.025, k2: 9, p2: 3.4, a3: 0.014, k3: 15, p3: 0.7 };
            return { pts: shapeBlobTail(0.50, 0.34, 0.46, 0.32, hm, 0.90, 1.35, 0.78, 0.99, 120),
                     body: [0.14, 0.12, 0.86, 0.60], extras: [] };
        } });

        defs.push({ name: "长条气泡", aspect: 1.60, build: function () {
            var hm = { a1: 0.035, k1: 4, p1: 0.9, a2: 0.02, k2: 7, p2: 2.7, a3: 0.01, k3: 12, p3: 5.1 };
            return { pts: shapeBlobTail(0.50, 0.42, 0.42, 0.40, hm, 0.80, 1.30, 0.88, 0.99, 120),
                     body: [0.16, 0.10, 0.84, 0.78], extras: [] };
        } });

        defs.push({ name: "倾斜气泡", aspect: 0.59, build: function () {
            var bb = [0.07, 0.08, 0.93, 0.62];
            var pts = shapeRoundRectTail(0.03, 0.05, 0.97, 0.66, 0.14, 0.55, 0.72, 0.95, 0.99, 8);
            pts = shapeRotate(pts, 0.5, 0.5, -8);
            return { pts: pts, body: shapeRotateBox(bb, 0.5, 0.5, -8), extras: [] };
        } });

        defs.push({ name: "漫画气泡", aspect: 0.47, build: function () {
            return { pts: shapeRoundRectTail(0.06, 0.10, 0.94, 0.72, 0.16, 0.52, 0.66, 0.60, 0.98, 8),
                     body: [0.10, 0.14, 0.90, 0.68], extras: [] };
        } });

        return defs;
    }

    function uniqueGroupName(doc, baseName) {
        var names = {};
        try {
            for (var i = 0; i < doc.layers.length; i++) { names[layerNameOf(doc.layers[i])] = true; }
        } catch (e) { }
        if (!names[baseName]) { return baseName; }
        var n = 2;
        while (names[baseName + " " + n]) { n++; }
        return baseName + " " + n;
    }

    function bodyFromFrac(layer, frac) {
        var lb = layerBoundsPx(layer);
        var l = lb.l + frac[0] * lb.w;
        var t = lb.t + frac[1] * lb.h;
        var r = lb.l + frac[2] * lb.w;
        var b = lb.t + frac[3] * lb.h;
        return { l: l, t: t, r: r, b: b, w: r - l, h: b - t, cx: (l + r) / 2, cy: (t + b) / 2 };
    }

    // 在文档里画出气泡贴纸（黑色描边 + 白色填充），返回图层和「文字可用区域」
    function drawBubbleShape(doc, def, targetLeft, targetTop, targetW, targetH, strokePx) {
        var shape = def.build();
        var pts = shape.pts;
        var docPts = [];
        for (var i = 0; i < pts.length; i++) {
            docPts.push([targetLeft + pts[i][0] * targetW, targetTop + pts[i][1] * targetH]);
        }
        var layer = doc.artLayers.add();
        layer.name = "气泡贴纸图";
        try { doc.activeLayer = layer; } catch (eA) { }
        var ink = colorFromRGB(12, 12, 12);
        var paper = colorFromRGB(255, 255, 255);
        try {
            doc.selection.select(docPts, SelectionType.REPLACE, 0, true);
            doc.selection.fill(ink, ColorBlendMode.NORMAL, 100, false);
            if (strokePx > 0) {
                doc.selection.contract(Math.round(strokePx));
            }
            doc.selection.fill(paper, ColorBlendMode.NORMAL, 100, false);
            doc.selection.deselect();
        } catch (eD) {
            try { doc.selection.deselect(); } catch (eD2) { }
        }
        var extras = shape.extras || [];
        for (var e = 0; e < extras.length; e++) {
            var ex = extras[e];
            var ccx = targetLeft + ex[0] * targetW;
            var ccy = targetTop + ex[1] * targetH;
            var rr = ex[2] * Math.min(targetW, targetH);
            if (rr < 2) { continue; }
            try {
                var circ = shapeCircle(ccx, ccy, rr, 40);
                doc.selection.select(circ, SelectionType.REPLACE, 0, true);
                doc.selection.fill(ink, ColorBlendMode.NORMAL, 100, false);
                if (rr > strokePx * 1.6) {
                    doc.selection.contract(Math.round(strokePx));
                    doc.selection.fill(paper, ColorBlendMode.NORMAL, 100, false);
                }
                doc.selection.deselect();
            } catch (eE) {
                try { doc.selection.deselect(); } catch (eE2) { }
            }
        }
        var bd = shape.body;
        var body = {
            l: targetLeft + bd[0] * targetW,
            t: targetTop + bd[1] * targetH,
            r: targetLeft + bd[2] * targetW,
            b: targetTop + bd[3] * targetH
        };
        body.w = body.r - body.l;
        body.h = body.b - body.t;
        body.cx = (body.l + body.r) / 2;
        body.cy = (body.t + body.b) / 2;
        return { layer: layer, body: body };
    }

    function shapeCircle(cx, cy, r, steps) {
        var pts = [];
        for (var i = 0; i < steps; i++) {
            var a = Math.PI * 2 * i / steps;
            pts.push([cx + Math.cos(a) * r, cy + Math.sin(a) * r]);
        }
        return pts;
    }


    // ========================================================================
    //  三·七、形状参考图（缩略图以 base64 内嵌，只做展示，选择用上面的下拉框）
    // ========================================================================

    var THUMB_CACHE = null;
    var B64_MAP = null;

    function b64ToBinary(b64) {
        if (!B64_MAP) {
            var mapChars = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
            B64_MAP = [];
            for (var mk = 0; mk < 256; mk++) { B64_MAP[mk] = -1; }
            for (var mk2 = 0; mk2 < mapChars.length; mk2++) { B64_MAP[mapChars.charCodeAt(mk2)] = mk2; }
        }
        var parts = [];
        var chunk = [];
        var buffer = 0, bits = 0;
        for (var i = 0; i < b64.length; i++) {
            var v = B64_MAP[b64.charCodeAt(i)];
            if (v < 0) { continue; }
            buffer = (buffer << 6) | v;
            bits += 6;
            if (bits >= 8) {
                bits -= 8;
                chunk.push((buffer >> bits) & 255);
                if (chunk.length >= 3000) {
                    parts.push(String.fromCharCode.apply(null, chunk));
                    chunk = [];
                }
            }
        }
        if (chunk.length) { parts.push(String.fromCharCode.apply(null, chunk)); }
        return parts.join("");
    }

    function writeB64File(b64, pathStr) {
        var bin = b64ToBinary(b64);
        var f = new File(pathStr);
        f.encoding = "BINARY";
        if (!f.open("w")) { return false; }
        f.write(bin);
        f.close();
        return true;
    }

    function cleanupStaleThumbFolders() {
        try {
            var items = Folder.temp.getFiles("bubble_sticker_thumbs_*");
            for (var i = 0; i < items.length; i++) {
                var it = items[i];
                if (!it || !it.exists) { continue; }
                try {
                    if (it instanceof Folder) {
                        var sub = it.getFiles();
                        for (var j = 0; j < sub.length; j++) { try { sub[j].remove(); } catch (e1) { } }
                        try { it.remove(); } catch (e2) { }
                    } else {
                        try { it.remove(); } catch (e3) { }
                    }
                } catch (e4) { }
            }
        } catch (e) { }
    }

    function materializeThumbFiles() {
        if (THUMB_CACHE) { return THUMB_CACHE; }
        cleanupStaleThumbFolders();
        var res = { n: [], dir: null };
        var folder = new Folder(Folder.temp.fsName + "/bubble_sticker_thumbs_" + (new Date().getTime()));
        try { folder.create(); } catch (eC) { }
        for (var i = 0; i < THUMBS_N.length; i++) {
            var fn = folder.fsName + "/n" + i + ".png";
            writeB64File(THUMBS_N[i], fn);
            res.n.push(new File(fn));
        }
        res.dir = folder;
        THUMB_CACHE = res;
        return res;
    }

    function cleanupThumbFiles() {
        if (!THUMB_CACHE) { return; }
        try {
            for (var i = 0; i < THUMB_CACHE.n.length; i++) {
                var f1 = THUMB_CACHE.n[i];
                if (f1 && f1.exists) { f1.remove(); }
            }
            if (THUMB_CACHE.dir && THUMB_CACHE.dir.exists) { THUMB_CACHE.dir.remove(); }
        } catch (e) { }
        THUMB_CACHE = null;
    }

    var THUMBS_N = [
        [
            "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"
        ].join(""),
        [
            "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"
        ].join(""),
        [
            "iVBORw0KGgoAAAANSUhEUgAAAHgAAABsCAIAAAAuQeEIAAAR/klEQVR42u2de1AT1/fAbzYhJISHPBJeIQIqylsdnOKDl4iAQltHlFIsBVqtImCrjlaLM45CW+yoIFRQSqsUa6WOQaqMqCiCxYoiYCSSBBEJQuIjEAvknfz+uD938g3IG0Xd80dmk9zdvfvZc8899+y5d3HnyioAJhMvBADA8qV+GIgJlfMXryEYhdcjGGgMNAYaEww0BhoDjSHAQGOgMcFAY6Ax0JhgoDHQmGCgMdAYaEww0BhoTDDQGGjw3j8Fn7Si0WgG3NYRHA6ns4GBfiVNjUaDooQbCIIgCNKf5iDHUavVarW6P3ocDvfG7wHhtdGEgnspOgQHBKFWq+VyuUKhUCgUcrlcLperVCo9PT3twvr6+mQyWV9fn0Ag4HA47Xszisq8laDVajXUMgRB8Hh8/+uBHAUCAZ/Pb29vb29vf/r06fPnz0UikUgk6unpUSgU6peiUqng0fB4/P90MghCIBDQTyKRaGpqamVlRaVSqVSqpaWllZWVg4ODra0tiUQaUMHhwREEGeZ9miygIQ4AACQCPyUSybNnz7q6ujo6OjgcDofDuX//PpfL7ejogFpJIpFIJBKZTCYSiXp6ekQikUQiWVtbT5kyRU9Pj0QiEYlECoWCw+G0jbVcLu/p6enr6+vp6ZFIJPCzra2tublZLpfLZDK5XN7X1yeVSgEAdDrd0dHR0dHRxcXFzc2NTqebmppOmTLF0NAQ5atSqeDNG3c1J4yX8sL6QX2BcJ88eXL37l0Oh8Plcpuamu7fv8/n82GBqVOnMhiMwMBAGxsbCwsLGo1mbm5Oo9EsLCyMjY2NjIyIROKoK6NSqbq6usRicVdXV3d3t1AoFAgEQqGws7Ozs7Ozurr6999/h0AZDIajo6OrqytE7+bmZmZm9qrresOgVSqVdotTKBR37969ePHi1atXeTwevGAEQdzc3EJCQry8vGbNmgVpQlUa5M7pdGvD9E/gbbawsLCwsOhfTCKRdHd3Q/psNvvevXu3bt3KyclRq9VmZmZTpkyxt7dfunRpaGioq6srHo+H1wWt1oDWb/iCO1dWMbokR7VajRq7x48fczickpKSoqKizs5OIyMjKpXq5OQUEBCwYMECDw8PY2PjAenAa9AxnYN0j8PveHX8GXgDBjymWCy+",
            "c+fO9evXq6uruVyuUCjs7e1lMBgfffTRhx9+6ObmZmVlhR5ndNp9/uK1EYPWOV95efnZs2fLysq4XK6enl5QUNCiRYvmzp3r5eVlbm4+oPkeF5pj8SNR3e9/dpFIdOPGjdu3b9+8efPq1atSqdTV1TU4ODgoKCgkJKS/hg0fNDhXVqEZtiiVSrghlUqPHTvm4+NDJpMBAP7+/nl5eY2NjRKJRLuwUqmERkAziQV6HbC26I99fX1sNjs3N9fb2xt21z4+Pn/++adcLtdBMRw5V1YxAtCwmUul0jNnzsyZMwcAYGdnt27duoaGBu1i0O2Fhd86UalUsP7at4HNZm/cuNHW1hYA4Obmdvr0aUh5+KxHABpq5b1798LDw6GrlJ6ezufzdfRikivvSNVc+3IePnz4448/2tvbAwAiIiLq6upQLOMGGqpnYWEhjUZDEGTnzp2tra2o/r4zcAeBjup4W1vb5s2bAQBUKrWoqAiFM1bQarUaNpCsrCwAgIuLy5UrV1Aj9Zbah7FYFbhdVVXl5uYGAMjIyIAoBte2YYHWaDRnzpwhEAhLly7t7OyEp3yvEOvghkz4fP6SJUsIBMLZs2eHtCFDgIY7i8XiqVOnurq6tre3j7S3fVcFQuDz+c7OznZ2di9evBic9bmyCmRIx5PJZLa1tSUkJNja2ioUCp2YzvspeDxeLpfT6fTExEQ+n3/27NnBI+ZDPGGBe966dYvBYISGhsJhKEb5/2MXBIJGowkJCWEwGNXV1WMCDYVIJEokkq6uriGP9V4JRCEWi2UyGYVCGdMzQzjKDAkJefLkCZPJxOFw0AxhlNFYwl9//SUUCkNDQ4cOJwzpR0ul0iVLlhgbG1dXVw/HlXnnBXV5q6qqTE1NfX19h/TBhugMYQBFX19///79ZDI5MjKyqqoKxsDgmd5DRVYqlTAQePny5YiICCMjo8OHDyMIMiSNIUAjCKJSqTw8PE6dOqVWqwMDA9PT08ViMYFAQOPi74nAiyUQCCKR6ODBg8uXLycSib/++qurqysMyg+x//CH4PX19UuWLAEA+Pn5QS/9nYxy9I94aFuG4uLi+fPnAwACAgLu378/bkNwHdb//fffgQMHDA0NcTjc4sWLS0pKtE8jl8vfGQuuUqnQiCi0GEwmE+qZubl5ZmamWCweJuURh0nRMWFLS0tSUhKVSgUAeHh4/Pzz",
            "z01NTTp9xVuKG1YexadWqzkcTn5+vru7OwwkJSQkoAG1CQmTajcluN3U1LRr1y4PDw8AgJGRUVRUVG5uLovFelXre7vMC4fD+eWXXyIjI01MTGA0bc+ePRwORyfiMVGgdfwbjUYjFAovXLjw2WefkUgkeM+9vb2/++67ysrK3t7e/vvCVBiFQgEVZ1KhV6vVFRUV27dvnz9/PnxOSCaTY2Jizp8/39HRgWrxKOp8rqxiTA9ntQflYrH4ypUrTCazpqZGIBCIxWIymbxw4cLAwMAPPvjA2tra3NzczMxMZxAPtUPn+eEbyaVTqVSnT5/esmVLd3e3nZ3d7Nmzw8LCli1bZmpqCgsolUqdLLWJfTg7SEYHlL6+vpqamoaGhoaGhrq6uvr6evjMzcnJafr06TNmzLC3t7e1taXT6TY2NlBxxjc3aqSJXnCXnp6e0NBQPB6fkZExa9Ys2EDHK7vj/MVrY83rQE+PNhMDAwN/f39/f38AwNOnTwUCQWtra0NDQ319fV1dHZPJRBCEQqFQKBQDAwMKhUKj0eh0Oo1Gs7a2tra2trKyotFoJiYmJiYmZDJ5RElD2iwUCgVMOBkmdBwOZ2Fhcf369aqqqtmzZ8M0KJjnNy4JNGPV6EGyOmHWoc5f3d3dzc3NPB6vubm5ubm5paUFxmXkcrlEIpHL5VKpFD7LgKMDU1NTY2NjAwMDfX19AABMD8PhcFKpVC6X43A4uAuFQvHy8vLz83NxcbGystJuKGhcYhDicFz34MGDhISES5cuffzxx1lZWXQ6fRSZBRNlOsaetKnRaEQiUVdXF5re2Nvb29PTg35KJBKpVAoPJZPJ0AwmEokEx74kEqmjo6O+vl4oFAIAnJ2dPTw8YIqXu7v7tGnTXhUS0q4VrKdMJktLS9u7d6+jo+PRo0cDAwOh6RijUo84r2NcenbtPIqRPq9RaYn27xKJpKWl5fr16xkZGStWrID5YAYGBra2tnPnzo2Pjz927BiPx+s/voDJBdCXQP8tKSmxsbHB4/Hp6emjyOIYN/dugoa5SqVSOxUaeoHDcQH7F1AoFI2NjUeOHFmzZo2np6e1tTXs3GxsbKKionJycm7cuNHa2qqd7gNpokkdXC43KCgIALBq1Sr4pHQso7AxuXdvZILFcHLV+tuopqamu3fvstlsFotVX1/f0tICALC1tfX09HR3d3d1",
            "dXV3d3d3d9dxPfv6+vbs2ZOenu7k5JSbmxsQEDBqM/IGTMfrT/TSVkOlUtne3l5bW3vs2LH4+Pjp06fDLtfS0tLFxSUiIuLgwYO3b99GuwSNRlNaWmptbY0gCGpGtPOY3ibT8XqI6yR6oX+1t7efOnUqKSnJ29ubwWAYGRkBAAwNDYODg9PS0i5dutTW1lZTUxMREYEgyOrVqwUCwShM9tthOibIEepvAdrb21ksVmNjI4vFYrFYdXV1AABjY+P58+c7OTn9888/Dx8+ZDAYWVlZPj4+IzIj77LpGKmF0XFInj59ymKxTp8+vXnz5jlz5uBwOBqNBgOWJBJp//792tFjTKNHPIKHBr3/UEskElVXV9+8eZPFYrW0tLS2tgYFBaWmpjo7O7+mIfi7JGjMCJ3vhA7rzczMwsLCwsLCIPTGxsYbN26Ul5dTqVSYbz/k6BEDPXDco3/wQPNyxoaZmZmPjw800729vcMcoGOgR4weHd/q6ekNJ3UGAz166Hg8Ho/Ho9OcsNUNJpw4towEtl4HBhoTDDQGGhMMNAYaA40JBhoDjQkGGgONgcYEA42BxgQDjYHGQGOCgcZAYwKG/RT86vVbGIjXATpg0TwMBMBewI7ZaEzeEOiysrK8vDydHysrKzMzM8HLKQ5eXl7h4eHO/SQ8PHzu3LltbW2DHD8zM7OgoAAAIBAINmzYoFQqAQAvXrzgcrmVlZVFRUU//PBDXFzcokWLBAIB3CU7O7u4uPhVB+zo6FizZg2bzQYAnD9/ft++fW/TGv88Hi82NtbU1NTBwSErK6u2tnbWrFnov97e3tnZ2YmJiSkpKXA24LNnz1JSUnJzc+Pi4gAAR48e/eOPP2DhZ8+elZeXW1pa6pzCysrK0NAwLS1t586dn3/+uYmJCZVKraqqWrt2bUBAgL29PTyySqUqKSnR19fPz8/vX899+/Y5Oztv27bt+++/z8nJycnJkUgkZWVl4GUKr6Gh4d9//z2pX6YQFBTk4eHB4XAiIiJ4PN6MGTPy8/MDAgLgtD0oW7du1dPTAwAoFArtpdHXrVu3bt06uL1o0aKqqqrs7Gz4taenB0GQixcvFhYW7t69Ozk5WSaTMZlM+G94ePjy5cu1p3JeunRp6dKlW7duHaSqHh4ehYWFmZmZvr6+27ZtQ38XCAQbN26cjBq9b9++CxcuaDSa9vZ2HA53",
            "+fLl7du3z5s3j8vlJiQkoKYDbdGvOg6Xyy0oKEhNTX3+/LmlpWVERERERARqOkxNTWNiYgAAFAolPz8/IyMDVbonT55ERUXBdGZPT8+0tLRDhw4lJyeju2vLN998s3DhwgMHDhCJxE8//bS6uprNZpeXlwMAent7V6xYsWrVqrG8Z2ACQW/btq2zs5PBYISFhR0/flwgEFhaWq5fv16j0Vy7do3P5xcWFoKX6wh4e3vDRVShNDY21tTUwG0nJ6fOzs4LFy7gcDhPT0+JRLJhw4bc3FztWfCJiYksFiskJGTHjh1ff/01qtF5eXmoRqenp4e8lFfVOTk5+cCBA0wmMzc3Nzo6urS0FABQUlLC4/EUCsUkBd3d3V1fX19bWyuTyQgEgqura1ZWFpVKjY6ODg4O1m6VAABHR8fffvstJyfHwcEhJCRER+n27t0bExPj4OAQHx9PJpOdnJwyMjK+/fZbtEB2dnZpaWlDQ8Mg9bGwsOju7oarXWuLVCqdNm1abm4unPgGKwaXT9SWyQs6MzPT39/f3Ny8qanJwsIiOjq6qKjIx8cnKyvrxIkTLS0t69evB/+bQ3/z5s3Gxsb+00BsbGzi4uL2798PcSQnJ69du7anp2fA8xYUFBw5cgSuExMfH69QKGg02okTJ7744gsAwJYtW3TK19fXHz58GP167ty5tra2qKgoPp8fHBwMf4yMjJTJZNptaBKBptPpdDq9ra1t06ZNJ06cMDMz4/P51tbWSUlJOhotEoliY2M3bdoUHh7u4+Nz9OjRBQsW9Pb2ah+Nw+Hg8fji4uKVK1caGhqePHlykFPHxsauXbsWbre0tOzatWuQwiQSqa+vD/16+/ZtOCvfzs4Omg4ox48fnzp16mT0o6EGoVoTHR3t6+sLAMjKyoqJiYHLpEJhs9kUCuWnn35auXIljUZLSUlZtmwZ6vkCAO7cucNisU6ePHnw4EH46qFxFBsbGz6fL5FIvvrqKwBAbW3tvHnz0JRylUrl7+/v6+tbWlo6b948bXs1Gd272bNn7969GwCQl5cHNToxMRHOtP73338fPXo04F6PHz8GAPD5/B07dhw6dGj69OlxcXGVlZWffPIJNJo8Hs/Pzw99eVNBQUFBQUFsbGxJSQnq5EHTMUjdjI2NjY2Ni4uLKRQKfOOQk5MTAEAsFguFQktLy4qKCgCAUqk8cuQI",
            "XCTk7Xj7W1dX1+rVq6Fh4fF4cMAyYEk4YCksLExNTZ05cybaSkQi0cKFC/X09GbOnLl48WJY+NGjR35+fpGRka2trSMyHQCApKSklJSU1NTUBw8e+Pr6Qo9wy5YtX375JWpVEASxtbXds2fPeHF4OyZ0yuXy8fUBsOgdeNUa1lhQCZNh2+jzF69hICZa/g/ZZ4VlQJJ+OgAAAABJRU5ErkJggg=="
        ].join(""),
        [
            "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"
        ].join(""),
        [
            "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"
        ].join(""),
        [
            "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"
        ].join(""),
        [
            "iVBORw0KGgoAAAANSUhEUgAAAHgAAABsCAIAAAAuQeEIAAARL0lEQVR42u2de1AT1/fAbzZPkphAouERkJcIFJGi/EZpf2Bbihqxyiv4nGkVa+0f0nHwUTvWTm1tLaJjLeOragdbKtjaOgoijsw3dsqjAhpAEUwwEZDwTIgJBJLd7O+PO90vvyA0IKEIe/5gNstmN/u555577jln71Lyi2SAFMcLDQAQt3QJCcKhUnDzNkJSmBghQZOgSdCkkKBJ0CRoEgEJmgRNCgmaBE2CJoUEDaZY9G7yC47jOI7DDZt/USgUmw2bbRK0XWQRBIHgxoud1WrFcZzyt0xZ0MMpps2/aDQaQcFqtWo0murq6oaGhra2tu7ubhRFKRQKj8ebOXOmQCAQiUQzZ850cXFxdnbmcDhMJtPJyYloIZt2gvuhWCwWCoVCpVIngDhtApgSGwiCDL7/EWRgYKClpaW+vv7mzZuFhYUKhYJOp/P5fA6Hw2AwmEwmiqIDAwMWi8VsNpvNZovFYrFYMAyDCkucBx7M4/FEIpFYLA4ICJg3b15ISIi7u7tYLKbT6fAwDMMcreO0cezpsEsSKkNo0+AjzWZzX19ff38/hmEAAJPJBLlYrdbe3t7u7u6nT582NjbK5fLy8vKuri4ulxsZGZmcnBwYGOjn5+fh4cHn87lcrtls1uv1BoNBr9frdDqDwWA0Gk0mE8GdQqGgKGo2mwcGBvR6vVar1Wg0VVVVGo0GADB79uyIiIgFCxZEREQsXryYz+cPti02ij8pQOM4jqIonU63AYrj+LNnz5RKpUKhaGxsVKvVarVaq9VCxJAy0Xnh8RCK0Wg0m83e3t6rV6+WSCShoaFisZjD4dhcl8Vi8Xi8UZlm2CodHR01NTUymayoqOi3337jcrlubm6hoaErVqyQSCQeHh4QMYqiNNp4dndKfpFszDlDq9VKtHxLS0tnZ2dDQ0N1dXV1dfWDBw+ampoAAFwul8PhsNlsNpvN5XJnzZolEom4XC40o1QqlcPhwN7AYrEEAoGXl1dgYCBxw1BQFB1saom2Gc4hgduENUAQZKhNQFG0pqamoKCguLi4sbGxra0NRdE333wzNTU1JibGzc1t8N2BF84Zjh00NBQmkykvL6+4uLisrKyxsREA4OLiMmfOHD8/P29vby8vLy8vL7FY7O7u7ubmRqVSR9uQ4+Jy",
            "EG0w1L5BUavVJSUl5eXlBQUFKpUqKCjoiy++SE5OBuOXnAX5RTJ89IJhGI7jRUVF4eHhAAAmk5mQkHDixInS0lKlUqnVap/7LRRFLRYLOoxgfwsc0CZArFYrvC6x58mTJxcuXPD29gYA5Obmwt/84hfKL5KNBTS8dmVlpaenp0AgOHTo0HPJQpcAkp1IfGPTG+i0wI/t7e1z5swJCgpqb2+Hbf+vgUZRdNu2bQCAioqKoQpitVonM9aRiUM1ys7OBgDk5OTA+3pBRckvko3a2EOXU6vV3rp1KzY2NiIiAjY4NKZUKhWOPJNwEmxX6AdBKBQKjuNLly6dN2/e7t277969SwynsBngyOHYoBIxkuTk5CiVyg0bNsBpyEuKdTjWOI67urpmZWVhGBYZGbl379579+7pdDoqlUqj0RAEgQo+uvPabzoIU3X06FEAwLJly7Ra7SQ3vi8yTuI4XlZWtmLFCggqMjJy586dubm5ra2tQ5mMm42GZ1QqlQkJCZCyTqez/0ovqb3Gcby/v7+0tPTzzz8PCwuDc3ovL6+kpKTi4mL7WdsLGjavTCbz9PSkUCi7du3q7+8n9k9hGezbWa1WlUqVlZUVGxsrEAgAABKJpK6uzh7WdoGGLkRXV1doaKinp+fNmzdH1WumgA0Zah6rqqrS09NpNJq7u3tpaek/0rDL64ADYFtbm0ajefvtt2NjYy0WCxwDp0NmZPAMnuC+YMGCzMzMW7duUanUtWvXqlQqOIS+kNcB3Z3AwEBfX9+ysrKuri4iujjdBEKnUqlwgrNkyZKzZ8+2tLSkpaVBWzoCa7tAW61WGo0WHx/f1tZWW1tLRCGmrUA/D8OwZcuW7dmzJz8/Pzs7G0GQEbAgdrYkACAsLIxGo5nNZjLTSmg3iqL79+/38/O7ePHis2fPqFTqcEo9Cjur0WgwDBttBG4KC47jNBqtt7fXarWazeYRsnT2goZfrqio4HK5MLJFCoZhCII8fvw4Pj6+paVlx44dfD5/hBA2zX7QOp2OyWTCrM9UmnOPLeNBpVLr6uqSkpIePXp05swZqVQ6cqJgFDZ6/vz5MA80QgeZJhYDQRC1Wp2cnPz06dOrV6+mpqb+o7+L2BlnAQAsXbrUYDBMc68D+tEYhn300UePHz++dOlSXFwckQJ9UdBQo0NDQ2HeenpqMfSdYc3J9evXr127tmXL",
            "luXLl6Moak/8kjYq8z/d4BJzEOrf0t/fX1ZWlp6eLhQKd+3aheO4nfU3NPvD0CqVikqlwngKDIA8t3JjChgHyiCBO3t7e+VyeWVl5a1bt/Lz84VCYXZ2tre3NyQDxreuA5qnJ0+eAACYTCaxE9YCEImVl5c7DGXAiQKO452dneXl5Xfu3Llz545are7u7tZqtS4uLjt37nz//ffnzp07qnoEmv02Ojg4ePny5YcOHZLL5ampqWFhYSKRiM/n21wMWpiXDjqkRqVSlUrljRs3cnJyysvLYQ92dnaePXt2UlJSbGzs4sWL2Wy2TU3LeGo0juMMBuP8+fOZmZk///yzVCrl8Xjz588PDg729vYWi8WwfsPLy2toVRFRnjFp7QykptPpvvvuu+PHj3d3d4eFhW3fvj08PDw4OPiVV16xqYoaQ23NKApoCHukUqnkcnlpaWlZWVl1dbXRaKTT6URF0qxZs4KCghYtWhQVFRUQEDB4yg6ND+X/y2SwGBQK5caNG5988sm9e/eio6P37t0bHh7u6uo6tJuOLTg86kqloQWAGIZpNJqGhgaFQqFQKB4+fNjc3NzT09Pd3W0ymXx9fePi4mJiYgIDA93d3Z2dnYf6TP8udOhX/PDDD1u2bHF1df3ss88++OADeIMw3g8rYF/wt42lJMymRPy5olAoamtra2pqysvLy8vL9Xo9g8GIiIgICQkJCAjw9/eHpWJubm4jF4rbM3K8uKAoKhQKX3311VOnTgUHBzuioLTg5m3aGMKDQwtHB9cb0mi0gICAgICAxMREk8nU0tLS2Nj4559/ymSyn376yWQywWpHDofD5/P9/PwWLly4aNGihQsXQn23uT3i5DbXJZIdNgPvGHoGNG5vvfVWcHDwwMAAk8l0RPKINi6RWRsEkAIAwMnJCUJfvnw5AMBsNisUigcPHjQ0NDx8+FCpVMrlcplMptVqEQSJiIiIiYmJjIz08fERCAQzZszgcrnDdVuiTPS5Eyv75xHwB1OpVK1WC/Mb4GWp+B+MwEYfGQxGSEhISEgIcXBHR0d9fX1dXd39+/flcvmxY8e+/vprAICPj4+Hh4erqyubzWaxWBQKBZbxgUGl/Fwu19nZ2cXFBZaqQhEIBMTwa+dsgkKh0Ol0aIsdN/ulOToN8Vw7AwVBEJFIJBKJoqOjAQB6vR6mgO/fv19fX69Wq1tb",
            "Ww0GA3xihUKhODk5QYgYhhkMhq6urp6eHgAAi8Vis9lOTk7wL4vF8vb2/uqrr+bMmWNnpgJBEJg5gglSRwzLtInPAA2+DTj0wfkYn8/n8/mBgYFvvPGGnS4QfNRFpVKpVCq1Wt3c3Nza2trX1/f777/X19dfuXLFz8/vH31eCoXCZrMdHcmh/euFbsRwNNy4N8J3iTHA5l+FhYVr1qxZvXr1tWvXfHx87NFrYlyd+k/OQss+WqeVKPGBYWJY6y6RSC5evKhUKletWgVjYSMrrJOTk6OTzsjUyEbDMAWsAqDT6RaLJS4u7pdffnn06FFSUlJzczOVSh2pFuCfyl9I0M8XOp2OYdjKlSsvX77c0NCwatWqpqamEZwKOp1ODIYkaDDaaQiGYXFxcTk5OQ8ePEhMTIR6/VzWTCbT0ck5ZGrXE6EoGh8fn5eXV1NTI5VKNRrNc20IgiAWi8WhrKd4oSKNRrNarQkJCXl5eXK5fNWqVU+fPh1qQ1gs1pifmSBB/1dbMQxLSEj48ccfq6qqkpOTh+o1/OjQ8RCZJjWJFotFKpXm5eVVVFRIpdLOzs7BNYkMBsNsNjt0zjJdVqCBNkQqlebk5Pz111+wMpZgzWAwSPduPN1tDMPWrFmTnZ1dWlqakpIC9RoGN8xmM8wyk6DHzQ9Zv359Tk5OSUlJSkqKTqejUCgsFot4WpIEPW6srVbr+vXrs7Ozb9++nZCQ0NXVxWQyHe3e0cD0KyCHa6Zs3LgRRdFNmza9++67YrGYWEVkioRJJ8/YiKLoe++9h+P4tm3bBAKBv7+/Q03HNAVN2JBNmzYBADZv3uzp6enQwZA2nR9Cgc/Rb9q0yWg0njt3zqF+9PQFPVivt2/f7uvrO7iiigTtqOUMVq5c6dBVIMm1Sf/70Co5M5wg1iRoclljUkjQJGgSNCkkaBI0KSRoEjQJmhQSNAmaFBI0mHQvvPnPnxUkiIkA/eb//g8JApAvYCdtNCmTGLTZbNbpdM3NzbW1tX/88cfly5ePHz++Z8+exMTEffv2wWOampq2bt1KfKWtrS08PLyurs7mVFlZWVeuXBnuQq2trRs3boTfKigoyMjI+HdBv9ALb0YrRqMxJibG+W/p7Oxks9nx8fGenp6enp7u7u7wIbWMjAwfH5+UlBQAAI7jH374oVgsVqlUZ8+eJZ4YxDBMIpEQC+HYSEZG",
            "RnBwcE1NTUZGxsmTJ9etWzd4zS2r1crlcq9duzaRNnqM72EZFzl37lxmZqbNzp6entWrV1sslm3btrW3t3/77bfp6ek4jp86derIkSPEYYWFhYcPH7bnKseOHfvmm28G79FoNImJiRN5p/lFsklXbnDmzJm1a9fev3/farXm5ubevXv35MmTAICtW7d++umnmZmZO3bsMJvNx48fT0tLe+7Lf3bs2PH6668fPXqUwWCsX7++tLS0rq6uuLgYANDb25uQkCCVShkMxlQ2HQAAiUQCH+AGAPT39wMAWCwW/Dhv3rzvv//+wIEDjx49qq2tzcrKKi4u5nA4lZWV8AAejxcZGWkymYxGo5OTU1paGhhxFY6jR48KhcLExMQNGzZcv34dAHD16lWFQhEfH3/gwAH4ppUJMx0TrdGFhYXE9vnz53U6XXp6+uAD9u/fX1JSkp+fHxUVFRUV9dyTnDt3rqen55133rHZ39/f7+/vf+rUKVjGuHv3bgCATqezOcxisUy8Rk8602E0Gg8fPnz69OnW1tbs7Oyqqiq1Wu3i4kK8cvDChQupqakAAJsWAgDI5fITJ04QH/Pz85uamtatW9fc3Lxs2TK4c82aNQMDA0Q3mpqg09LSKioqBisgAODXX38l9gQFBYWEhHR0dHz88cdhYWF79+7VarXx8fG5ubmXLl3y9fWFC6wMJywWq6+vj/hYWVnp7+8PAPDy8oKmAwpcG3CiNWiyeR0dHR3Pnj3r7Oysq6tDUfTgwYNnzpzBcby2tva1114b7r1yUPR6fXR0dF9f39atW2E53cOHD3U6nUQige/6WLJkSVRUVEpKikwm27Nnz7TwOuBL1oZ24cOHD1dUVAiFQqFQuHnz5pKSkkuXLhkMBpFI5OHhkZmZefDgweHOyePxeDzelStXOBxOW1tbe3v73LlzAQB6vb69vd3V1VUmk8Fx8vTp08P54FPHRuv1+sWLFwMAhELhkSNHhs41iO1169ahKLp582a4vtLcuXNra2sNBsOMGTOGO/n27dv37dv35ZdfNjY2RkdHwwlOenr6li1bCKuCIIhYLD5w4MBUdu8I6zzxw9F0jN5NK8pk9G7C3buCm7dJEI6W/wPC8+XCXpxslAAAAABJRU5ErkJggg=="
        ].join(""),
        [
            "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"
        ].join(""),
        [
            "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"
        ].join(""),
        [
            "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"
        ].join("")
    ];

    // ========================================================================
    //  四、字体列表
    // ========================================================================

    function buildFontEntries() {
        var all = [];
        try { all = app.fonts; } catch (e) { all = []; }

        // 收集：家族名 -> [{style, ps}]
        var famMap = {};
        var famOrder = [];
        for (var i = 0; i < all.length; i++) {
            var f = all[i];
            var fam = "", sty = "", ps = "";
            try { fam = String(f.family ? f.family : ""); } catch (e1) { }
            try { sty = String(f.style ? f.style : ""); } catch (e2) { }
            try { ps = String(f.postScriptName ? f.postScriptName : ""); } catch (e3) { }
            if (!fam) { continue; }
            if (!famMap[fam]) { famMap[fam] = []; famOrder.push(fam); }
            famMap[fam].push({ style: sty, ps: ps });
        }

        function pickRegular(list) {
            var i, st;
            for (i = 0; i < list.length; i++) {
                st = list[i].style.toLowerCase();
                if (st === "regular" || st.indexOf("常规") >= 0 || st.indexOf("标准") >= 0 || st.indexOf("book") >= 0) {
                    return list[i].ps;
                }
            }
            for (i = 0; i < list.length; i++) {
                st = list[i].style.toLowerCase();
                if (st.indexOf("bold") < 0 && st.indexOf("粗") < 0 && st.indexOf("light") < 0 && st.indexOf("细") < 0 && st.indexOf("heavy") < 0) {
                    return list[i].ps;
                }
            }
            return list.length ? list[0].ps : "";
        }
        function pickBold(list) {
            var i, st;
            for (i = 0; i < list.length; i++) {
                st = list[i].style.toLowerCase();
                if (st === "bold" || st === "粗体" || st.indexOf("bold") >= 0) { return list[i].ps; }
            }
            return "";
        }

        var used = {};
        var entries = [];
        function addEntry(fam) {
            if (!fam || used[fam]) { return; }
            var list = famMap[fam];
            if (!list || !list.length) { return; }
            used[fam] = true;
            entries.push({
                family: fam,
                regularPS: pickRegular(list),
                boldPS: pickBold(list)
            });
        }

        // 1) 常用中文字体，按优先级
        var curated = [
            "微软雅黑", "Microsoft YaHei",
            "等线", "DengXian",
            "黑体", "SimHei",
            "宋体", "SimSun",
            "新宋体", "NSimSun",
            "楷体", "KaiTi",
            "仿宋", "FangSong",
            "幼圆", "YouYuan",
            "隶书", "LiSu",
            "华文楷体", "STKaiti",
            "华文行楷", "STXingkai",
            "华文细黑", "STXihei",
            "华文中宋", "STSong",
            "思源黑体", "Source Han Sans SC", "Source Han Sans CN",
            "思源宋体", "Source Han Serif SC", "Source Han Serif CN"
        ];
        var curIdx;
        for (var c = 0; c < curated.length; c++) {
            if (famMap[curated[c]]) { addEntry(curated[c]); continue; }
            // 大小写不敏感匹配
            for (curIdx = 0; curIdx < famOrder.length; curIdx++) {
                if (famOrder[curIdx].toLowerCase() === curated[c].toLowerCase()) { addEntry(famOrder[curIdx]); break; }
            }
        }

        // 2) 其它「带中文字符」的字体，过滤掉日文假名 / 韩文 / 阿拉伯文等
        for (var k = 0; k < famOrder.length; k++) {
            var nm = famOrder[k];
            if (used[nm]) { continue; }
            var hasCJK = false, hasOther = false;
            for (var p = 0; p < nm.length; p++) {
                var code = nm.charCodeAt(p);
                if (code >= 0x3040 && code <= 0x30FF) { hasOther = true; break; }      // 日文假名
                if (code >= 0xAC00 && code <= 0xD7AF) { hasOther = true; break; }      // 韩文
                if (code >= 0x0590 && code <= 0x08FF) { hasOther = true; break; }      // 阿拉伯/希伯来
                if (code > 127) { hasCJK = true; }
            }
            if (hasCJK && !hasOther) { addEntry(nm); }
        }

        return entries;
    }

    function findEntryByPS(entries, ps) {
        if (!ps) { return null; }
        for (var i = 0; i < entries.length; i++) {
            if (entries[i].regularPS === ps || entries[i].boldPS === ps) { return entries[i]; }
        }
        return null;
    }

    // 如果既有文字用的字体不在列表里（比如英文字体），按 PostScript 名补一个条目
    function ensureEntryForPS(entries, ps) {
        if (!ps) { return null; }
        var hit = findEntryByPS(entries, ps);
        if (hit) { return hit; }
        var all = [];
        try { all = app.fonts; } catch (e) { all = []; }
        for (var i = 0; i < all.length; i++) {
            var p = "";
            try { p = String(all[i].postScriptName); } catch (e1) { }
            if (p === ps) {
                var fam = "";
                try { fam = String(all[i].family); } catch (e2) { }
                if (fam) {
                    var entry = { family: fam, regularPS: ps, boldPS: "" };
                    entries.push(entry);
                    return entry;
                }
            }
        }
        return null;
    }

    function defaultFontEntry(entries) {
        var prefer = ["微软雅黑", "等线", "黑体", "宋体", "楷体", "仿宋"];
        for (var p = 0; p < prefer.length; p++) {
            for (var i = 0; i < entries.length; i++) {
                if (entries[i].family === prefer[p]) { return entries[i]; }
            }
        }
        return entries.length ? entries[0] : null;
    }

    // ========================================================================
    //  五、核心：生成文字 → 自动适配字号 → 居中
    // ========================================================================

    function estimateUnits(text) {
        var total = 0;
        var paras = String(text).split("\r");
        for (var p = 0; p < paras.length; p++) {
            var line = paras[p];
            var u = 0;
            for (var i = 0; i < line.length; i++) {
                var c = line.charCodeAt(i);
                if (c === 32 || c === 9) { u += 0.34; }
                else if (c < 128) { u += 0.56; }
                else if (c >= 0x2E80 && c <= 0x9FFF) { u += 1.0; }      // 中日韩汉字
                else if (c >= 0x3000 && c <= 0x303F) { u += 0.9; }       // 中文标点
                else if (c >= 0xFF00 && c <= 0xFFEF) { u += 0.9; }       // 全角符号
                else { u += 0.85; }
            }
            if (u < 0.5) { u = 0.5; }  // 空行也占一行
            total += u;
        }
        return total > 0.5 ? total : 0.5;
    }

    // 首次估算字号（像素）
    function estimateFontPx(availW, availH, text) {
        var units = estimateUnits(text);
        var est = Math.sqrt(availW * availH / (units * 1.55));
        return est;
    }

    // 找一个「能放得下」的最大字号，并返回放好位置的文字图层
    // cfg: { text, fontPS, bold, color, pad, ox, oy, autoFit, sizePx }
    function fitAndPlaceText(doc, targets, cfg) {

        var bubble = targets.bubble;
        var bub = layerBoundsPx(bubble);
        if (bub.w < 4 || bub.h < 4) {
            throw new Error("气泡图层没有可见内容，请重新选择气泡贴纸图层。");
        }
        // 主体区域：排除尾巴/小圈/尖刺后的「真正气泡」范围
        var region = targets.bodyBox;
        if (!region) { region = computeBodyBox(doc, bubble); }
        if (!region) {
            region = { l: bub.l, t: bub.t, r: bub.r, b: bub.b, w: bub.w, h: bub.h, cx: bub.cx, cy: bub.cy };
        }
        var pad = clampNum(cfg.pad, 0, Math.min(region.w, region.h) / 2 - 1);
        var availW = region.w - pad * 2;
        var availH = region.h - pad * 2;
        if (availW < 4) { availW = 4; }
        if (availH < 4) { availH = 4; }
        var targetCx = region.cx + cfg.ox;
        var targetCy = region.cy + cfg.oy;
        var docRes = doc.resolution;

        // ---- 找到可复用的文字图层，或新建 ----
        var L = targets.textLayer;
        var reused = false;
        if (L) {
            try {
                if (isTextLayer(L)) { reused = true; } else { L = null; }
            } catch (e0) { L = null; }
        }
        var isNew = false;
        if (!L) {
            L = doc.artLayers.add();
            isNew = true;
            try { L.name = TEXT_NAME; } catch (e1) { }
            try { L.kind = LayerKind.TEXT; } catch (e2) { }
        }
        try { if (layerNameOf(L) !== TEXT_NAME) { L.name = TEXT_NAME; } } catch (e3) { }
        try { L.visible = true; } catch (e4) { }
        // 放到气泡正上方（同一父级，坐标自然正确）
        try { L.move(bubble, ElementPlacement.PLACEBEFORE); } catch (e5) { }
        var ti = L.textItem;
        try { ti.kind = TextType.PARAGRAPHTEXT; } catch (e6) { }
        if (isNew) {
            try { ti.justification = Justification.CENTER; } catch (e7) { }
            try { ti.antiAliasMethod = AntiAlias.SMOOTH; } catch (e8) { }
            if (cfg.fontPS) { try { ti.font = cfg.fontPS; } catch (e9) { } }
            try { ti.fauxBold = !!cfg.bold; } catch (e10) { }
            try { ti.color = cfg.color; } catch (e11) { }
            try { ti.contents = cfg.text; } catch (e12) { }
        } else {
            // 复用已有文字层：只改真正变化的属性（能省一半时间）
            try { if (ti.justification !== Justification.CENTER) { ti.justification = Justification.CENTER; } } catch (e7b) { }
            var curFont = "";
            try { curFont = String(ti.font); } catch (e9b) { }
            if (cfg.fontPS && curFont !== cfg.fontPS) { try { ti.font = cfg.fontPS; } catch (e9c) { } }
            var curBold = false;
            try { curBold = !!ti.fauxBold; } catch (e10b) { }
            if (curBold !== !!cfg.bold) { try { ti.fauxBold = !!cfg.bold; } catch (e10c) { } }
            var sameColor = false;
            try {
                var cc2 = ti.color;
                sameColor = (Math.round(cc2.rgb.red) === Math.round(cfg.color.rgb.red) &&
                             Math.round(cc2.rgb.green) === Math.round(cfg.color.rgb.green) &&
                             Math.round(cc2.rgb.blue) === Math.round(cfg.color.rgb.blue));
            } catch (e11b) { sameColor = false; }
            if (!sameColor) { try { ti.color = cfg.color; } catch (e11c) { } }
            var curText = "";
            try { curText = String(ti.contents); } catch (e12b) { }
            if (curText !== cfg.text) { try { ti.contents = cfg.text; } catch (e12c) { } }
        }

        // 盒子：宽 = 可用宽度；高先给一个足够测量用的值，保证测量时不裁切
        var hugePx = Math.max(1500, availH * 2.2 + 200);
        if (hugePx > 20000) { hugePx = 20000; }
        try { ti.width = ptOf(doc, availW); } catch (e13) { }
        try { ti.height = ptOf(doc, hugePx); } catch (e14) { }

        var tries = 0;
        var bestPx = 0;
        var bestBox = null;
        var minPx = 3;
        var maxPx = Math.min(availW, availH) * 1.1 + 2;
        if (maxPx < 6) { maxPx = 6; }
        var lastSizePx = -1;

        function measureAt(sizePx) {
            ti.size = ptOf(doc, sizePx);
            lastSizePx = sizePx;
            tries++;
            return layerBoundsPx(L);
        }
        function fitsInside(b) {
            return (b.w <= availW + 1.0 && b.h <= availH + 1.0);
        }

        if (!cfg.autoFit) {
            // 固定字号：用户给多少就是多少
            bestPx = clampNum(cfg.sizePx, 1, 3000);
            bestBox = measureAt(bestPx);
        } else {
            var est = clampNum(estimateFontPx(availW, availH, cfg.text), minPx, maxPx);
            var cur = est;
            var box = measureAt(cur);
            if (fitsInside(box)) {
                bestPx = cur;
                bestBox = box;
            } else {
                // 太大：按比例缩小（最多 3 次）
                for (var k = 0; k < 3; k++) {
                    var fH = box.h > 0.5 ? Math.sqrt(availH / box.h) : 1;
                    var fW = box.w > 0.5 ? (availW / box.w) : 1;
                    var f = Math.min(fH, fW) * 0.97;
                    if (f > 0.98) { f = 0.98; }
                    if (f < 0.35) { f = 0.35; }
                    var ns = cur * f;
                    if (ns < minPx) { ns = minPx; }
                    if (ns >= cur) { ns = cur * 0.9; }
                    cur = ns;
                    box = measureAt(cur);
                    if (fitsInside(box)) { bestPx = cur; bestBox = box; break; }
                }
                if (bestPx <= 0) {
                    // 缩到最小也放不下：就用最小字号
                    bestPx = minPx;
                    bestBox = measureAt(minPx);
                }
            }
            // 明显还有空间时放大一次，尽量填满（只花一次排版时间）
            if (bestBox && fitsInside(bestBox)) {
                var gH = bestBox.h > 0.5 ? Math.sqrt(availH / bestBox.h) : 1;
                var gW = bestBox.w > 0.5 ? (availW / bestBox.w) : 1;
                var gf = Math.min(gH, gW);
                if (gf > 1.06) {
                    var nextPx = bestPx * Math.min(1.3, gf);
                    if (nextPx > maxPx) { nextPx = maxPx; }
                    if (nextPx > bestPx * 1.02) {
                        var nb = measureAt(nextPx);
                        if (fitsInside(nb)) {
                            bestPx = nextPx;
                            bestBox = nb;
                        }
                    }
                }
            }
        }

        // ---- 定稿：最终字号 / 盒子高度 / 位置 ----
        if (Math.abs(lastSizePx - bestPx) > 0.01) {
            ti.size = ptOf(doc, bestPx);
            tries++;
        }
        var ib = layerBoundsPx(L);

        // 盒子高度：至少可用高度，别裁切文字
        var finalHeightPx = Math.max(availH, ib.h + 8);
        if (finalHeightPx < 8) { finalHeightPx = 8; }
        try { ti.height = ptOf(doc, finalHeightPx); } catch (e15) { }
        // 位移：把「文字墨迹中心」对到「气泡中心 + 偏移」
        try {
            var pos = ti.position;
            var px0 = toPx(pos[0]), py0 = toPx(pos[1]);
            ti.position = [ptOf(doc, px0 + (targetCx - ib.cx)), ptOf(doc, py0 + (targetCy - ib.cy))];
        } catch (e16) { }
        // 校验一次，误差超过 0.6px 再补一次（防止个别版本 position 语义有细微差异）
        try {
            var ib2 = layerBoundsPx(L);
            if (Math.abs(ib2.cx - targetCx) > 0.6 || Math.abs(ib2.cy - targetCy) > 0.6) {
                var pos2 = ti.position;
                ti.position = [
                    ptOf(doc, toPx(pos2[0]) + (targetCx - ib2.cx)),
                    ptOf(doc, toPx(pos2[1]) + (targetCy - ib2.cy))
                ];
            }
        } catch (e17) { }
        var finalBox = layerBoundsPx(L);
        var fitsOk = (finalBox.w <= availW + 1.5 && finalBox.h <= availH + 1.5);
        return {
            layer: L,
            reused: reused,
            sizePx: bestPx,
            sizePt: bestPx * 72 / docRes,
            tries: tries,
            fits: fitsOk,
            inkW: finalBox.w,
            inkH: finalBox.h,
            availW: availW,
            availH: availH,
            bubbleW: bub.w,
            bubbleH: bub.h
        };
    }

    // ========================================================================
    //  六、镜像 / 不透明度 / 重新居中
    // ========================================================================

    function flipBubble(doc, targets, horizontal) {
        var layer = targets.bubble;
        if (!layer) { throw new Error("没有气泡图层。"); }
        if (layer.isBackgroundLayer) {
            throw new Error("气泡图层是「背景」层，不能镜像。请先双击背景层解锁（或先栅格化/另存为普通图层）。");
        }
        if (layer.allLocked) {
            throw new Error("气泡图层被完全锁定了，请先在「图层」面板解锁。");
        }
        var hadSel = saveSelection(doc);
        deselectQuiet(doc);
        var oldActive = null;
        try { oldActive = doc.activeLayer; } catch (e0) { }
        try {
            doc.activeLayer = layer;
            var desc = new ActionDescriptor();
            var ref = new ActionReference();
            ref.putEnumerated(charIDToTypeID("Lyr "), charIDToTypeID("Ordn"), charIDToTypeID("Trgt"));
            desc.putReference(charIDToTypeID("null"), ref);
            desc.putEnumerated(charIDToTypeID("Axis"), charIDToTypeID("Axis"),
                charIDToTypeID(horizontal ? "Hrzn" : "Vrtc"));
            executeAction(charIDToTypeID("Flip"), desc, DialogModes.NO);
        } finally {
            try { if (oldActive) { doc.activeLayer = oldActive; } } catch (e1) { }
            restoreSelection(doc, hadSel);
        }
    }

    function setBubbleOpacity(doc, targets, value) {
        var layer = targets.bubble;
        if (!layer) { throw new Error("没有气泡图层。"); }
        var v = clampNum(value, 0, 100);
        layer.opacity = v;
    }

    function recenterExistingText(doc, targets, ox, oy) {
        var L = targets.textLayer;
        if (!L) { throw new Error("还没有生成文字，请先点「生成 / 更新文字」。"); }
        var region = targets.bodyBox;
        if (!region) {
            var bub = layerBoundsPx(targets.bubble);
            region = { cx: bub.cx, cy: bub.cy };
        }
        var tc = { cx: region.cx + ox, cy: region.cy + oy };
        var tb = layerBoundsPx(L);
        var ti = L.textItem;
        var pos = ti.position;
        var px0 = toPx(pos[0]), py0 = toPx(pos[1]);
        ti.position = [ptOf(doc, px0 + (tc.cx - tb.cx)), ptOf(doc, py0 + (tc.cy - tb.cy))];
        var tb2 = layerBoundsPx(L);
        if (Math.abs(tb2.cx - tc.cx) > 0.6 || Math.abs(tb2.cy - tc.cy) > 0.6) {
            var p2 = ti.position;
            ti.position = [
                ptOf(doc, toPx(p2[0]) + (tc.cx - tb2.cx)),
                ptOf(doc, toPx(p2[1]) + (tc.cy - tb2.cy))
            ];
        }
        return { cx: tc.cx, cy: tc.cy };
    }

    // ========================================================================
    //  七、界面
    // ========================================================================

    function main() {
        if (app.documents.length === 0) {
            alert("请先打开一张图片（或新建画布），再运行「气泡贴纸助手」。");
            return;
        }
        app.bringToFront();
        var doc = app.activeDocument;
        var shapeList = makeShapeDefs();

        // ---- 尝试识别当前选中的图层（自带的气泡图片也可以当气泡用）----
        var targets = null;
        var selErr = "";
        try { targets = resolveTargets(doc); } catch (eT) { targets = null; selErr = "读取当前图层失败。"; }
        if (targets && targets.error) { selErr = targets.error; targets = null; }
        var selectedUsable = false;
        if (targets) {
            if (targets.bubble && targets.bubble.isBackgroundLayer) {
                selErr = "当前选中的是「背景」层，不能当气泡用。用下方「内置气泡形状」直接生成一个即可。";
                targets = null;
            } else {
                var badSel = checkBubbleUsable(targets.bubble);
                if (badSel) { selErr = badSel; targets = null; }
                else { selectedUsable = true; }
            }
        }

        // ---- 已有文字信息 ----
        var exInfo = { text: "", fontPS: "", bold: false, color: { r: 0, g: 0, b: 0 }, sizePt: 24 };
        if (targets && targets.textLayer) {
            try { exInfo.text = String(targets.textLayer.textItem.contents); } catch (e0) { }
            try { exInfo.fontPS = String(targets.textLayer.textItem.font); } catch (e1) { }
            try { exInfo.bold = !!targets.textLayer.textItem.fauxBold; } catch (e2) { }
            try { exInfo.color = colorToRGB(targets.textLayer.textItem.color); } catch (e3) { }
            try { exInfo.sizePt = targets.textLayer.textItem.size.as("pt"); } catch (e4) { }
        }
        if (!exInfo.text) { exInfo.text = "你好呀"; }

        var selBubble = targets ? targets.bubble : null;
        var selText = targets ? targets.textLayer : null;
        var selBody = null;
        if (selBubble) {
            try { selBody = computeBodyBox(doc, selBubble); } catch (eB) { selBody = null; }
        }

        // ---- 编辑状态 ----
        // 默认：如果选中的图层上已经有插件生成的「气泡文字」，说明是在编辑已有贴纸 → 用选中图层模式
        // 否则默认「内置形状」模式（空画布/只有背景层时直接画一个）
        var mode = "shape";   // shape = 内置形状直接画；selected = 用选中图层
        if (selectedUsable && targets && targets.textLayer) { mode = "selected"; }
        var drawnLayer = null, drawnText = null, drawnFrac = null;
        var drawnGroup = null, drawnShapeName = "";
        var drawnFlipH = false, drawnFlipV = false;
        var curBubble = null, curTextLayer = null, curBodyBox = null;
        var lastOpacity = 100;

        var fontEntries = buildFontEntries();
        var selEntry = null;
        if (targets && targets.textLayer && exInfo.fontPS) {
            selEntry = ensureEntryForPS(fontEntries, exInfo.fontPS);
        }
        if (!selEntry) { selEntry = defaultFontEntry(fontEntries); }

        var curColorRGB = { r: exInfo.color.r, g: exInfo.color.g, b: exInfo.color.b };
        var curColor = colorFromRGB(curColorRGB.r, curColorRGB.g, curColorRGB.b);
        var initialPad = selBody ? Math.round(clampNum(Math.min(selBody.w, selBody.h) * 0.08, 4, 200)) : 20;

        // ---- 建界面（不要给窗口传 bounds，某些 PS 版本会因此画不出控件）----
        var win = new Window("dialog", "气泡贴纸助手  v" + VERSION);
        win.orientation = "column";
        win.alignChildren = ["fill", "top"];
        win.margins = 16;
        win.spacing = 8;

        var info1 = win.add("statictext", undefined, "就绪");
        info1.preferredSize = [560, 20];

        // 气泡来源
        var rowSrc = win.add("group");
        rowSrc.alignment = ["fill", "top"];
        rowSrc.add("statictext", undefined, "气泡来源");
        var rbShape = rowSrc.add("radiobutton", undefined, "内置气泡形状（在 PS 里画）");
        var rbSel = rowSrc.add("radiobutton", undefined, "用当前选中的图层当气泡");
        rbShape.value = (mode === "shape");
        rbSel.value = (mode === "selected");
        if (!selectedUsable) { rbSel.enabled = false; }

        var rowShape = win.add("group");
        rowShape.alignment = ["fill", "top"];
        rowShape.add("statictext", undefined, "气泡形状");
        var shapeLabels = [];
        for (var sL = 0; sL < shapeList.length; sL++) { shapeLabels.push(shapeList[sL].name); }
        var ddShape = rowShape.add("dropdownlist", undefined, shapeLabels);
        ddShape.preferredSize = [220, 24];
        ddShape.selection = 0;
        rowShape.add("statictext", undefined, "线条");
        var etLine = rowShape.add("edittext", undefined, "");
        etLine.characters = 5;
        rowShape.add("statictext", undefined, "px（空=自动）");

        win.add("statictext", undefined, "形状参考图（看中哪个，用上面的「气泡形状」下拉框选它的名字）：");
        var thumbSelLabel = win.add("statictext", undefined, "当前选中：方形对话气泡");
        thumbSelLabel.preferredSize = [300, 20];
        var thumbFiles = materializeThumbFiles();
        for (var tr = 0; tr < 2; tr++) {
            var thumbRow = win.add("group");
            thumbRow.orientation = "row";
            thumbRow.spacing = 8;
            for (var tc = 0; tc < 5; tc++) {
                var thumbIdx = tr * 5 + tc;
                var imgEl = thumbRow.add("image", undefined, thumbFiles.n[thumbIdx]);
                imgEl.preferredSize = [120, 108];
            }
        }

        win.add("statictext", undefined, "文字内容（回车换行，建议 40 字以内）：");
        var etText = win.add("edittext", undefined, exInfo.text, { multiline: true, scrollable: true });
        etText.preferredSize = [560, 92];

        // 字体行
        var rowFont = win.add("group");
        rowFont.alignment = ["fill", "top"];
        rowFont.add("statictext", undefined, "字体");
        var labels = [];
        for (var fi = 0; fi < fontEntries.length; fi++) { labels.push(fontEntries[fi].family); }
        if (!labels.length) { labels.push("（默认字体）"); }
        var ddFont = rowFont.add("dropdownlist", undefined, labels);
        ddFont.preferredSize = [190, 24];
        var selIndex = 0;
        for (var si = 0; si < fontEntries.length; si++) {
            if (fontEntries[si] === selEntry) { selIndex = si; break; }
        }
        ddFont.selection = selIndex;
        var chkBold = rowFont.add("checkbox", undefined, "加粗");
        chkBold.value = !!exInfo.bold;
        var btnColor = rowFont.add("button", undefined, "文字颜色…");
        btnColor.preferredSize = [110, 24];
        var lblColor = rowFont.add("statictext", undefined, "■ " + rgbToHex(curColorRGB));
        lblColor.preferredSize = [92, 20];

        // 字号行
        var rowSize = win.add("group");
        rowSize.alignment = ["fill", "top"];
        var chkAuto = rowSize.add("checkbox", undefined, "自动适配字号（填满气泡）");
        chkAuto.value = true;
        rowSize.add("statictext", undefined, "    字号");
        var etSize = rowSize.add("edittext", undefined, String(Math.round(exInfo.sizePt * 10) / 10));
        etSize.characters = 6;
        rowSize.add("statictext", undefined, "pt");
        etSize.enabled = false;

        // 边距 / 偏移行
        var rowPad = win.add("group");
        rowPad.alignment = ["fill", "top"];
        rowPad.add("statictext", undefined, "内边距");
        var etPad = rowPad.add("edittext", undefined, String(initialPad));
        etPad.characters = 5;
        rowPad.add("statictext", undefined, "px   水平偏移");
        var etOx = rowPad.add("edittext", undefined, "0");
        etOx.characters = 5;
        rowPad.add("statictext", undefined, "px   垂直偏移");
        var etOy = rowPad.add("edittext", undefined, "0");
        etOy.characters = 5;
        rowPad.add("statictext", undefined, "px");

        // 生成按钮
        var rowApply = win.add("group");
        var btnApply = rowApply.add("button", undefined, "生成气泡贴纸 + 文字（自动居中）");
        btnApply.preferredSize = [300, 30];
        var btnRecenter = rowApply.add("button", undefined, "仅重新居中");
        btnRecenter.preferredSize = [140, 30];

        win.add("statictext", undefined, "──────────────────────────────────────────────");

        // 镜像 / 不透明度
        var rowFlip = win.add("group");
        var btnFlipH = rowFlip.add("button", undefined, "↔  左右镜像");
        btnFlipH.preferredSize = [150, 28];
        var btnFlipV = rowFlip.add("button", undefined, "↕  上下镜像");
        btnFlipV.preferredSize = [150, 28];

        var rowOp = win.add("group");
        rowOp.alignment = ["fill", "top"];
        rowOp.add("statictext", undefined, "气泡不透明度");
        var initOp = 100;
        if (selBubble) { try { initOp = Math.round(selBubble.opacity); } catch (eOp) { } }
        var sl = rowOp.add("slider", undefined, initOp, 0, 100);
        sl.preferredSize = [300, 22];
        var lblOp = rowOp.add("statictext", undefined, initOp + "%");
        lblOp.preferredSize = [48, 20];

        var status = win.add("statictext", undefined, "就绪。选一个气泡形状 → 输入文字 → 点「生成气泡贴纸 + 文字」。");
        status.preferredSize = [560, 36];

        var rowBottom = win.add("group");
        rowBottom.alignment = ["right", "top"];
        var btnClose = rowBottom.add("button", undefined, "关闭");
        btnClose.preferredSize = [120, 30];

        win.defaultElement = null;
        win.cancelElement = btnClose;

        // ---- 小工具 ----
        function setStatus(msg, isError) {
            try { status.text = (isError ? "【提示】" : "") + msg; } catch (e) { }
        }
        function refreshScreen() {
            try { app.refresh(); } catch (e) { }
        }
        function readCommon() {
            var pad = numOr(etPad.text, initialPad);
            var ox = numOr(etOx.text, 0);
            var oy = numOr(etOy.text, 0);
            return { pad: pad, ox: ox, oy: oy };
        }
        function currentFontEntry() {
            var i = 0;
            try { i = ddFont.selection ? ddFont.selection.index : 0; } catch (e) { i = 0; }
            if (i < 0 || i >= fontEntries.length) { return null; }
            return fontEntries[i];
        }
        function currentFontPS() {
            var entry = currentFontEntry();
            if (!entry) { return ""; }
            if (!!chkBold.value && entry.boldPS) { return entry.boldPS; }
            return entry.regularPS;
        }
        function currentShapeIndex() {
            var i = 0;
            try { i = ddShape.selection ? ddShape.selection.index : 0; } catch (e) { i = 0; }
            if (i < 0 || i >= shapeList.length) { return 0; }
            return i;
        }
        function currentShape() { return shapeList[currentShapeIndex()]; }
        function updateThumbSelection(idx) {
            if (idx < 0 || idx >= shapeList.length) { return; }
            try { thumbSelLabel.text = "当前选中：" + shapeList[idx].name; } catch (eL) { }
        }
        function mirrorBox(box, bubbleBounds, horizontal) {
            if (!box) { return null; }
            var out = { l: box.l, t: box.t, r: box.r, b: box.b, w: box.w, h: box.h, cx: box.cx, cy: box.cy };
            if (horizontal) {
                out.l = 2 * bubbleBounds.cx - box.r;
                out.r = 2 * bubbleBounds.cx - box.l;
                out.cx = 2 * bubbleBounds.cx - box.cx;
            } else {
                out.t = 2 * bubbleBounds.cy - box.b;
                out.b = 2 * bubbleBounds.cy - box.t;
                out.cy = 2 * bubbleBounds.cy - box.cy;
            }
            return out;
        }
        function getDrawnBody() {
            if (!drawnLayer || !drawnFrac) { return null; }
            var lb = layerBoundsPx(drawnLayer);
            var body = bodyFromFrac(drawnLayer, drawnFrac);
            if (drawnFlipH) { body = mirrorBox(body, lb, true); }
            if (drawnFlipV) { body = mirrorBox(body, lb, false); }
            return body;
        }
        function setActiveFromMode() {
            if (mode === "shape") {
                curBubble = drawnLayer;
                curTextLayer = drawnText;
                curBodyBox = drawnLayer ? getDrawnBody() : null;
            } else {
                curBubble = selBubble;
                curTextLayer = selText;
                curBodyBox = selBody;
            }
            if (curBubble) {
                try {
                    lastOpacity = Math.round(curBubble.opacity);
                    sl.value = lastOpacity;
                    lblOp.text = lastOpacity + "%";
                } catch (eO) { }
            }
        }
        function updateModeUI() {
            setActiveFromMode();
            var isShape = (mode === "shape");
            ddShape.enabled = isShape;
            etLine.enabled = isShape;
            btnApply.text = isShape
                ? (drawnLayer ? "重新生成文字（自动居中）" : "生成气泡贴纸 + 文字（自动居中）")
                : "生成 / 更新文字（自动居中）";
            if (isShape && !drawnLayer) {
                info1.text = "内置气泡形状：" + shapeList.length + " 种 · 当前：" + currentShape().name + " · 生成后放到画布中央，可整组拖动/缩放";
            } else if (curBubble) {
                var bb = layerBoundsPx(curBubble);
                info1.text = "气泡图层：" + layerNameOf(curBubble) + "（" + Math.round(bb.w) + " × " + Math.round(bb.h) + " px）" + (curTextLayer ? "    文字：已有" : "    文字：将新建");
            }
        }

        function collectCfg() {
            var text = normNewlines(String(etText.text));
            if (!trimStr(text)) { return { error: "文字是空的：请先在上面的输入框里写点内容。" }; }
            var common = readCommon();
            var autoFit = !!chkAuto.value;
            var sizePt = clampNum(numOr(etSize.text, exInfo.sizePt), 1, 3000);
            return {
                text: text,
                fontPS: currentFontPS(),
                bold: !!chkBold.value,
                color: curColor,
                pad: clampNum(common.pad, 0, 2000),
                ox: common.ox,
                oy: common.oy,
                autoFit: autoFit,
                sizePx: sizePt * doc.resolution / 72
            };
        }

        // ---- 生成 / 更新 ----
        function doGenerate() {
            var cfg = collectCfg();
            if (cfg.error) { setStatus(cfg.error, true); return; }
            var shapeChanged = (mode === 'shape' && !!drawnLayer && drawnShapeName !== currentShape().name);
            var isFirstDraw = (mode === 'shape' && (!drawnLayer || shapeChanged));
            if (mode === "selected" && !curBubble) {
                if (!selectedUsable) {
                    setStatus(selErr || "没有可用的气泡：请选中气泡图层，或用「内置气泡形状」。", true);
                } else {
                    setStatus("没有可用的气泡图层。", true);
                }
                return;
            }
            setStatus(isFirstDraw ? "正在画气泡并排版文字…" : "正在计算字号并居中…", false);
            var autoPadValue = -1;
            try {
                var packed = runHistory(isFirstDraw ? "气泡贴纸：生成气泡+文字" : "气泡贴纸：更新文字", function () {
                    if (isFirstDraw) {
                        if (shapeChanged && drawnGroup) {
                            try { drawnGroup.remove(); } catch (eDel) { }
                            drawnLayer = null; drawnText = null; drawnFrac = null; drawnGroup = null;
                        }
                        var def = currentShape();
                        var cw = doc.width.as("px");
                        var chh = doc.height.as("px");
                        var maxW = cw * 0.62;
                        var maxH = chh * 0.62;
                        var W = maxW;
                        var H = W * def.aspect;
                        if (H > maxH) { H = maxH; W = H / def.aspect; }
                        var left = (cw - W) / 2;
                        var top = (chh - H) / 2;
                        var strokeVal = numOr(etLine.text, 0);
                        if (isNaN(strokeVal) || strokeVal <= 0) {
                            strokeVal = Math.round(clampNum(Math.min(W, H) * 0.016, 3, 40));
                        }
                        strokeVal = clampNum(strokeVal, 0, Math.min(W, H) / 6);
                        var drawn = drawBubbleShape(doc, def, left, top, W, H, strokeVal);
                        var layer = drawn.layer;
                        var body = drawn.body;
                        var group = doc.layerSets.add();
                        try { group.name = uniqueGroupName(doc, "气泡贴纸"); } catch (eN) { }
                        try { layer.move(group, ElementPlacement.INSIDE); } catch (eM) { }
                        var lb = layerBoundsPx(layer);
                        var frac = [
                            (body.l - lb.l) / lb.w,
                            (body.t - lb.t) / lb.h,
                            (body.r - lb.l) / lb.w,
                            (body.b - lb.t) / lb.h
                        ];
                        autoPadValue = Math.round(clampNum(Math.min(body.w, body.h) * 0.07, 4, 200));
                        cfg.pad = autoPadValue;
                        var fit = fitAndPlaceText(doc, { bubble: layer, textLayer: null, bodyBox: body }, cfg);
                        return { layer: layer, group: group, text: fit.layer, body: body, frac: frac, fit: fit, first: true, shapeName: def.name, stroke: strokeVal };
                    }
                    var activeBubble = (mode === "shape") ? drawnLayer : selBubble;
                    var activeText = (mode === "shape") ? drawnText : selText;
                    var body2 = (mode === "shape") ? getDrawnBody() : selBody;
                    var fit2 = fitAndPlaceText(doc, { bubble: activeBubble, textLayer: activeText, bodyBox: body2 }, cfg);
                    return { layer: activeBubble, text: fit2.layer, body: body2, fit: fit2, first: false };
                });
                if (!packed || !packed.layer) { setStatus("生成失败：没有返回结果。", true); return; }
                if (packed.first) {
                    drawnLayer = packed.layer;
                    drawnText = packed.text;
                    drawnFrac = packed.frac;
                    drawnGroup = packed.group;
                    drawnShapeName = packed.shapeName;
                    drawnFlipH = false;
                    drawnFlipV = false;
                    if (autoPadValue > 0) { try { etPad.text = String(autoPadValue); } catch (eP) { } }
                    try { doc.activeLayer = packed.group; } catch (eA) { }
                } else if (mode === "shape") {
                    drawnText = packed.text;
                } else {
                    selText = packed.text;
                }
                updateModeUI();
                var extra = "";
                if (!packed.fit.fits && cfg.autoFit) {
                    extra = "（文字太多，已缩到最小字号仍可能超出，建议减少字数或加大内边距）";
                } else if (!packed.fit.fits && !cfg.autoFit) {
                    extra = "（当前固定字号偏大，文字可能超出气泡）";
                }
                var prefix = packed.first ? ("已画好「" + packed.shapeName + "」，") : "";
                setStatus(prefix + "字号 " + (Math.round(packed.fit.sizePt * 10) / 10) + " pt，已居中。" + extra, !packed.fit.fits);
                refreshScreen();
            } catch (e) {
                setStatus("生成失败：" + errMsg(e), true);
                refreshScreen();
            }
        }

        // ---- 重新居中 ----
        function doRecenter() {
            if (!curBubble) { setStatus("还没有气泡：请先生成气泡贴纸，或选中气泡图层。", true); return; }
            var common = readCommon();
            try {
                runHistory("气泡贴纸：重新居中", function () {
                    if (mode === "shape" && drawnLayer) { curBodyBox = getDrawnBody(); }
                    recenterExistingText(doc, { bubble: curBubble, textLayer: curTextLayer, bodyBox: curBodyBox }, common.ox, common.oy);
                });
                setStatus("已重新居中（水平偏移 " + common.ox + " px，垂直偏移 " + common.oy + " px）。", false);
                refreshScreen();
            } catch (e) {
                setStatus("重新居中失败：" + errMsg(e), true);
            }
        }

        // ---- 镜像 ----
        function doFlip(horizontal) {
            if (!curBubble) { setStatus("还没有气泡：请先生成气泡贴纸，或选中气泡图层。", true); return; }
            try {
                runHistory("气泡贴纸：镜像", function () {
                    var bubBb = layerBoundsPx(curBubble);
                    flipBubble(doc, { bubble: curBubble, textLayer: curTextLayer }, horizontal);
                    if (mode === "shape" && drawnLayer) {
                        if (horizontal) { drawnFlipH = !drawnFlipH; } else { drawnFlipV = !drawnFlipV; }
                        curBodyBox = getDrawnBody();
                    } else if (curBodyBox) {
                        curBodyBox = mirrorBox(curBodyBox, bubBb, horizontal);
                    }
                    if (curTextLayer && curBodyBox) {
                        try { recenterExistingText(doc, { bubble: curBubble, textLayer: curTextLayer, bodyBox: curBodyBox }, 0, 0); } catch (eR) { }
                    }
                });
                setStatus((horizontal ? "已左右镜像" : "已上下镜像") + "气泡（文字保持不变，并重新对齐中心）。", false);
                refreshScreen();
            } catch (e) {
                setStatus("镜像失败：" + errMsg(e), true);
            }
        }

        // ---- 不透明度 ----
        function applyOpacity(v) {
            if (!curBubble) { setStatus("还没有气泡：请先生成气泡贴纸，或选中气泡图层。", true); return; }
            var val = Math.round(clampNum(v, 0, 100));
            try {
                runHistory("气泡贴纸：不透明度", function () {
                    setBubbleOpacity(doc, { bubble: curBubble }, val);
                });
                lastOpacity = val;
                setStatus("气泡不透明度：" + val + "%（文字始终 100%，不受影响）", false);
                refreshScreen();
            } catch (e) {
                setStatus("设置不透明度失败：" + errMsg(e), true);
            }
        }

        // ---- 事件绑定 ----
        chkAuto.onClick = function () { etSize.enabled = !chkAuto.value; };
        etSize.enabled = !chkAuto.value;

        rbShape.onClick = function () { mode = "shape"; updateModeUI(); };
        rbSel.onClick = function () { mode = "selected"; updateModeUI(); };
        ddShape.onChange = function () { updateModeUI(); updateThumbSelection(currentShapeIndex()); };

        btnApply.onClick = doGenerate;
        btnRecenter.onClick = doRecenter;
        btnFlipH.onClick = function () { doFlip(true); };
        btnFlipV.onClick = function () { doFlip(false); };
        btnClose.onClick = function () { win.close(0); };

        sl.onChanging = function () {
            lblOp.text = Math.round(sl.value) + "%";
        };
        sl.onChange = function () {
            var v = Math.round(sl.value);
            lblOp.text = v + "%";
            if (v !== lastOpacity) { applyOpacity(v); }
        };

        btnColor.onClick = function () {
            var init = (curColorRGB.r << 16) | (curColorRGB.g << 8) | curColorRGB.b;
            var picked = null;
            try { picked = $.colorPicker(init); } catch (e) { picked = null; }
            if (picked === null || picked === undefined || typeof picked !== "number" || picked < 0) {
                setStatus("已取消选择颜色。", false);
                return;
            }
            var r = (picked >> 16) & 255, g = (picked >> 8) & 255, b = picked & 255;
            curColorRGB = { r: r, g: g, b: b };
            curColor = colorFromRGB(r, g, b);
            lblColor.text = "■ " + rgbToHex(curColorRGB);
            setStatus("文字颜色已改为 " + rgbToHex(curColorRGB) + "。点生成按钮应用。", false);
        };

        updateModeUI();
        updateThumbSelection(0);
        if (selErr && mode === "shape") { setStatus(selErr, false); }
        try { etText.active = true; } catch (eA2) { }

        win.show();
        cleanupThumbFiles();
    }

    // ========================================================================
    //  八、测试接口（正常运行时不影响使用）
    // ========================================================================

    $.global.BUBBLE_STICKER_API = {
        version: VERSION,
        TEXT_NAME: TEXT_NAME,
        shapeCount: function () { return makeShapeDefs().length; },
        makeShapeDefs: makeShapeDefs,
        drawBubbleShape: drawBubbleShape,
        shapeBBox: shapeBBox,
        bodyFromFrac: bodyFromFrac,
        resolveTargets: resolveTargets,
        checkBubbleUsable: checkBubbleUsable,
        computeBodyBox: computeBodyBox,
        fitAndPlaceText: fitAndPlaceText,
        flipBubble: flipBubble,
        setBubbleOpacity: setBubbleOpacity,
        recenterExistingText: recenterExistingText,
        buildFontEntries: buildFontEntries,
        defaultFontEntry: defaultFontEntry,
        ensureEntryForPS: ensureEntryForPS,
        runHistory: runHistory,
        layerBoundsPx: layerBoundsPx,
        makeColor: colorFromRGB,
        colorToRGB: colorToRGB,
        saveSelection: saveSelection,
        restoreSelection: restoreSelection,
        normNewlines: normNewlines,
        estimateUnits: estimateUnits
    };

    if (!TEST_MODE) {
        main();
    }

})();
