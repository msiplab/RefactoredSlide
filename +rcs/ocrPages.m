function [res, msgs] = ocrPages(pdf, outDir, opts)
% OCRPAGES  文字の無いページ (スキャン・字を図形にした PDF) を OCR で読み、字と、字を消した背景の絵を作る
%
%   [res, msgs] = rcs.ocrPages("slides.pdf", workDir)
%   [res, msgs] = rcs.ocrPages(…, Model="english", Pages=[1 3], Dpi=300, MinConf=0.3)
%
%   res … 構造体。フィールド "p<ページ>" = struct(bg = 字を消した背景の PNG, chars = 字の並び)
%         chars(i) = struct(text, x0, x1, top, bottom, base, size, rgb)   (位置は PDF の bp、上から。rgb は 0〜255)
%   msgs … 知らせ (読んだページの数・確かさの低い語の数)
%
%   文字の無いページ = pdftotext で何も取れないページ (Pages を省いたとき)。Computer Vision Toolbox の ocr で読む
%   (Model: "japanese" (英数字も読む) / "english")。Computer Vision Toolbox Model for Text Detection があれば、
%   detectTextCRAFT で字の場所を見つけてから、場所ごとに (白地に黒になるように 2 値にして) 読む。
%   語ごとに、字の画素 (語の箱の縁の色と違う画素) から 左・右・基準線 (列ごとのいちばん下の字の画素の中央値)・
%   色 (字の画素の中央値) を測る。行 (OCR の語の箱の上下の真ん中が近い語) の語は同じ基準線と大きさにし、
%   大きさは字の場所の高さから (CRAFT の箱 ÷ 1.2、無ければ Tesseract の行の箱 ÷ 1.1。場所が無ければ字の高さから)。
%   確かさが MinConf より低い語、行の頭の 1 字の印 (項目の玉を読み違えたもの) は字にせず、絵のまま残す。
%   字にした語のある場所の、読んだ字の近くの字の画素を (線の間のすき間・にじみまで)、まわりの色で埋めて (regionfill) 消す。

arguments
    pdf string
    outDir string
    opts.Pages double = []
    opts.Model string = "japanese"
    opts.Dpi (1,1) double = 300
    opts.MinConf (1,1) double = 0.3        % 和文の 1 字の語は正しく読めても確かさが低めに出る (ロゴの読み違いは 0.1 前後)
    opts.Progress = []
    opts.Bar = []                          % 進み具合 fn(割合 0〜1, 文)。読むページごと
    opts.Cancel = []                       % 中止するか fn() → true なら rcs:cancelled のエラー (ページの間で見る)
end
res = struct(); msgs = strings(0, 1);
if ~isfolder(outDir), mkdir(outDir); end
pages = opts.Pages;
if ~isempty(opts.Bar), opts.Bar(0, rcs.tr("文字の無いページを探しています…")); end
if isempty(pages), pages = textlessPages(pdf); end
if isempty(pages), return; end
useCraft = true;
nWords = 0; nLow = 0;
for i = 1:numel(pages)
    k = pages(i);
    if ~isempty(opts.Cancel) && opts.Cancel(), error("rcs:cancelled", rcs.tr("中止しました。")); end
    if ~isempty(opts.Bar), opts.Bar((i - 1) / numel(pages), sprintf(rcs.tr("OCR で読んでいます (%d / %d ページ)…"), i, numel(pages))); end
    say(opts.Progress, sprintf(rcs.tr("OCR で読んでいます: %d ページ"), k));
    I = renderPage(pdf, k, opts.Dpi, outDir);
    sc = opts.Dpi / 72;
    [W, rois, lineSize, useCraft] = readWords(I, opts.Model, opts.Dpi, useCraft);
    low = [W.conf] < opts.MinConf | strlength(strtrim([W.text])) == 0;
    nLow = nLow + nnz([W.conf] < opts.MinConf);
    lowBoxes = boxesOf(W([W.conf] < opts.MinConf));               % 確かさの低い語は絵に残す
    [W, bulletBoxes] = dropBullets(W(~low));
    [W, mask] = measure(I, W, rois, [bulletBoxes; lowBoxes]);
    nWords = nWords + numel(W);
    bg = I;
    if any(mask(:))
        for c = 1:size(I, 3)
            bg(:, :, c) = regionfill(I(:, :, c), mask);
        end
    end
    f = fullfile(outDir, sprintf("ocr-bg-%d.png", k));
    imwrite(bg, f);
    res.("p" + k) = struct("bg", f, "chars", toChars(W, sc, lineSize));
end
msgs(end+1) = sprintf(rcs.tr("OCR: %d ページ、%d 語を文字に (確かさの低い %d 語は絵のまま)"), numel(pages), nWords, nLow);
end

function pages = textlessPages(pdf)
% pdftotext で字が取れないページ
[st, out] = system(sprintf('pdfinfo "%s"', pdf));
t = regexp(out, 'Pages:\s+(\d+)', "tokens", "once");
if st ~= 0 || isempty(t), pages = []; return; end
pages = [];
for k = 1:str2double(t{1})
    [st, txt] = system(sprintf('pdftotext -enc UTF-8 -f %d -l %d "%s" -', k, k, pdf));
    if st == 0 && strlength(strtrim(string(txt))) == 0
        pages(end+1) = k; %#ok<AGROW>
    end
end
end

function I = renderPage(pdf, k, dpi, outDir)
pre = fullfile(outDir, sprintf("ocr-page-%d", k));
[st, out] = system(sprintf('pdftoppm -r %d -f %d -l %d -singlefile -png "%s" "%s"', dpi, k, k, pdf, pre));
if st ~= 0, error("rcs:ocrRender", "pdftoppm: %s", out); end
I = imread(pre + ".png");
if size(I, 3) == 1, I = repmat(I, 1, 1, 3); end
I = I(:, :, 1:3);
end

function [W, rois, lineSize, useCraft] = readWords(I, model, dpi, useCraft)
% 語の並び struct(text, box = [x y w h] (画素), conf, line) と、字の場所 (行) の箱 rois。語の line は rois の番号。
% lineSize = 字の場所ごとの字の大きさ (画素): CRAFT の箱の高さ ÷ 1.2、Tesseract の行の箱の高さ ÷ 1.1
% (チュートリアルの PDF の本当の字の大きさと比べた。語・字ごとの字の画素や箱から測るより揺れが小さい)
W = struct("text", {}, "box", {}, "conf", {}, "line", {});
rois = zeros(0, 4); lineSize = zeros(0, 1);
G = im2gray(I);
boxes = [];
if useCraft
    try
        s = min(1, 150 / dpi);                % 字の場所は 150 dpi で十分 (300 dpi の 5 倍速い。見つかる場所は同じ)
        boxes = detectTextCRAFT(imresize(I, s));
        boxes = round((boxes - [1 1 0 0]) / s + [1 1 0 0]);
    catch
        useCraft = false;                     % サポート パッケージが無い: ページ全体を読む
    end
end
if useCraft && ~isempty(boxes)
    % 場所ごとに 2 値にして、字が黒・地が白になるようにそろえた 1 枚の絵 (白抜きの字・色の帯の上の字も読める) を、場所をまとめて 1 回で読む
    N = 255 * ones(size(G), "uint8");
    [h, w] = size(G);
    rois = zeros(size(boxes));
    for i = 1:size(boxes, 1)
        b = boxes(i, :); pad = round(0.15 * b(4));
        x0 = max(1, b(1) - pad); y0 = max(1, b(2) - pad);
        x1 = min(w, b(1) + b(3) + pad); y1 = min(h, b(2) + b(4) + pad);
        BW = imbinarize(G(y0:y1, x0:x1));
        if mean(BW(:)) < 0.5, BW = ~BW; end   % 少ない方 (字) を黒に
        N(y0:y1, x0:x1) = min(N(y0:y1, x0:x1), im2uint8(BW));
        rois(i, :) = [x0, y0, x1 - x0 + 1, y1 - y0 + 1];
    end
    lineSize = boxes(:, 4) / 1.2;
    r = ocr(N, rois, Model=model, LayoutAnalysis="line");
    for i = 1:numel(r)
        for j = 1:numel(r(i).Words)
            W(end+1) = struct("text", string(r(i).Words{j}), "box", r(i).WordBoundingBoxes(j, :), ...
                "conf", r(i).WordConfidences(j), "line", i); %#ok<AGROW>
        end
    end
    return
end
r = ocr(G, Model=model);
lb = r.TextLineBoundingBoxes;
rois = lb; lineSize = lb(:, 4) / 1.1;
for j = 1:numel(r.Words)
    bb = r.WordBoundingBoxes(j, :);
    c = bb(1:2) + bb(3:4) / 2;
    ln = find(c(1) >= lb(:, 1) & c(1) <= lb(:, 1) + lb(:, 3) & c(2) >= lb(:, 2) & c(2) <= lb(:, 2) + lb(:, 4), 1);
    if isempty(ln), ln = 0; end
    W(end+1) = struct("text", string(r.Words{j}), "box", bb, "conf", r.WordConfidences(j), "line", ln); %#ok<AGROW>
end
end

function [W, pic] = dropBullets(W)
% 行の頭の 1 字の印 (項目の玉を e・o・。などと読んだもの) は字にしない (絵に残り、PowerPoint の箇条書きの印になる)。pic = その箱
pic = zeros(0, 4);
if isempty(W), return; end
keep = true(size(W));
for ln = unique([W.line])
    idx = find([W.line] == ln);
    if numel(idx) < 2, continue; end
    [~, o] = sort(arrayfun(@(w) w.box(1), W(idx))); idx = idx(o);
    a = W(idx(1)); b = W(idx(2));
    gap = b.box(1) - (a.box(1) + a.box(3));
    if strlength(a.text) <= 2 && ~isempty(regexp(a.text, '^[eoOc0。・*●•○◦■□▪>-]+$', "once")) && gap > 0.3 * b.box(4)
        keep(idx(1)) = false;
    end
end
pic = boxesOf(W(~keep));
W = W(keep);
end

function B = boxesOf(W)
B = zeros(numel(W), 4);
for i = 1:numel(W), B(i, :) = W(i).box; end
end

function [W, mask] = measure(I, W, rois, pic)
% 語ごとに字の画素を測る (左・右・上・基準線・色)。mask = 背景から消す所: 字にした語のある字の場所 (行) の字の画素すべて
% (OCR の語の箱は字を全部は囲まないことがあり、語の箱だけを消すと字のかけらが残った)。pic (印・確かさの低い語の箱) は消さない
[h, w, ~] = size(I);
mask = false(h, w);
inkAll = false(h, w);                         % 字にした語の字の芯 (行の中の消す所を、この近くに限る)
D = double(I);
keepW = true(size(W));
for i = 1:numel(W)
    b = round(W(i).box);
    x0 = max(1, b(1) - 3); y0 = max(1, b(2) - 3); x1 = min(w, b(1) + b(3) + 2); y1 = min(h, b(2) + b(4) + 2);   % 語の箱より少し広く (字のふち)
    if W(i).line > 0 && W(i).line <= size(rois, 1)                % 上下は字の場所 (行) の中だけ (語の箱が隣の行にかかると字が大きく測れた)
        rb = round(rois(W(i).line, :));
        y0 = max(y0, rb(2)); y1 = min(y1, rb(2) + rb(4) - 1);
        if y1 - y0 < 3, keepW(i) = false; continue; end
    end
    P = D(y0:y1, x0:x1, :);
    border = [reshape(P(1, :, :), [], 3); reshape(P(end, :, :), [], 3); reshape(P(:, 1, :), [], 3); reshape(P(:, end, :), [], 3)];
    bgc = median(border, 1);
    d = max(abs(P - reshape(bgc, 1, 1, 3)), [], 3);
    ink = d > max(30, 0.35 * max(d(:)));          % 測るのは字の芯
    edge = d > max(12, 0.12 * max(d(:)));         % 消すのは字のふち (ぼかし) まで
    if nnz(ink) < 4, keepW(i) = false; continue; end
    [rr, cc] = find(ink);
    bots = accumarray(cc, rr, [size(ink, 2) 1], @max, NaN);
    W(i).l = x0 + min(cc) - 2; W(i).r = x0 + max(cc) - 1;
    W(i).t = y0 + min(rr) - 2; W(i).b = y0 + median(bots, "omitnan") - 1;
    strong = d >= 0.6 * max(d(:));
    rgb = zeros(1, 3);
    for c = 1:3
        Pc = P(:, :, c); rgb(c) = median(Pc(strong));
    end
    W(i).rgb = round(rgb);
    W(i).cjk = ~isempty(regexp(W(i).text, '[ぁ-ヿ一-鿿＀-￯]', "once"));
    mask(y0:y1, x0:x1) = mask(y0:y1, x0:x1) | imdilate(edge & imdilate(ink, strel("square", 7)), strel("square", 5));
    inkAll(y0:y1, x0:x1) = inkAll(y0:y1, x0:x1) | ink;
end
W = W(keepW);
for ln = unique([W.line])                                     % 字にした語のある字の場所 (行) は、字の画素をすべて消す
    if ln < 1 || ln > size(rois, 1), continue; end
    rb = round(rois(ln, :));
    in = [W.line] == ln;                                      % 左右は字にした語の範囲 (行の頭の項目の玉は残す)
    x0 = max([1, rb(1), min([W(in).l]) - 4]); x1 = min([w, rb(1) + rb(3) - 1, max([W(in).r]) + 4]);
    y0 = max(1, rb(2)); y1 = min(h, rb(2) + rb(4) - 1);
    P = D(y0:y1, x0:x1, :);
    border = [reshape(P(1, :, :), [], 3); reshape(P(end, :, :), [], 3); reshape(P(:, 1, :), [], 3); reshape(P(:, end, :), [], 3)];
    d = max(abs(P - reshape(median(border, 1), 1, 1, 3)), [], 3);
    edge = d > max(12, 0.12 * max(d(:)));
    near = imdilate(inkAll(y0:y1, x0:x1), strel("square", max(5, round(0.3 * rb(4)))));   % 読んだ字の近くだけ (色の帯の縁は消さない)
    mask(y0:y1, x0:x1) = mask(y0:y1, x0:x1) | imdilate(edge & near, strel("square", 5));
end
% 字の線の間のすき間 (漢字の中など) も消す所に。残すと、すき間のぼけた灰色が埋めた所に広がり、字の形の薄い影になった
% さらに少し広げて、埋めるときの縁を字のまわりのにじみ (スキャン・JPEG のノイズ) の外に
mask = imdilate(imfill(imclose(mask, strel("square", 9)), "holes"), strel("square", 7));
for i = 1:size(pic, 1)                                        % 印・確かさの低い語は絵に残す
    b = round(pic(i, :));
    mask(max(1, b(2)):min(h, b(2) + b(4)), max(1, b(1)):min(w, b(1) + b(3))) = false;
end
end

function C = toChars(W, sc, lineSize)
% 語 → 字 (1 語を 1 つの字として)。字の大きさは見た目の行ごと (基準線の近い語。字の場所が行の途中で分かれていても 1 つに):
% 字の高さの中央値から (和文 ÷ 0.85、英数字 ÷ 0.72)
C = struct("text", {}, "x0", {}, "x1", {}, "top", {}, "bottom", {}, "base", {}, "size", {}, "rgb", {});
if isempty(W), return; end
% 行は OCR の語の箱の上下の真ん中で分ける (字の画素では「ー」「・」「ャ」などが上にずれて別の行になり、小さな上付きの字になった)。
% 行の語はすべて同じ基準線 (高さのある語の基準線の中央値) と大きさ
est = arrayfun(@(w) (w.b - w.t + 1) / ifelse(w.cjk, 0.85, 0.72), W);
cy = arrayfun(@(w) w.box(2) + w.box(4) / 2, W);
hh = arrayfun(@(w) w.box(4), W);
[~, o] = sort(cy);
row = zeros(size(W)); n = 0; ry = -inf; rh = 0;
for i = o
    if abs(cy(i) - ry) < 0.5 * max(hh(i), rh)
        row(i) = n;
    else
        n = n + 1; row(i) = n; ry = cy(i); rh = hh(i);
    end
end
for ln = 1:n
    idx = find(row == ln);
    cj = idx([W(idx).cjk]);                                    % 和文の語があれば和文の語で (英数字の字の高さは語によって違う)
    if ~isempty(cj), pool = cj; else, pool = idx; end
    ls = [W(idx).line]; ls = ls(ls >= 1 & ls <= numel(lineSize));
    if ~isempty(ls)
        sz = median(lineSize(ls)) / sc;                       % 字の場所の高さから
    else
        sz = median(est(pool)) / sc;                          % 字の画素から (中央値)
    end
    base = median([W(pool).b]) / sc;
    for i = idx
        C(end+1) = struct("text", W(i).text, "x0", (W(i).l - 1) / sc, "x1", W(i).r / sc, ...
            "top", base - 0.88 * sz, "bottom", base + 0.12 * sz, "base", base, "size", sz, "rgb", W(i).rgb); %#ok<AGROW>
    end
end
end

function v = ifelse(c, a, b)
if c, v = a; else, v = b; end
end

function say(fn, m)
if ~isempty(fn), fn(m); end
end
