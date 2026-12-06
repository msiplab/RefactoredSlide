function res = panelShapes(pdf, outDir, opts)
% PANELSHAPES  飾りだけの PDF (record の deco) の、文字を囲む枠 (ブロックの題と本文の箱・色の帯・枠の線) を、
%   PowerPoint の図形にするための四角に分ける (Image Processing Toolbox)
%
%   res = rcs.panelShapes(decoPdf, workDir)
%   res = rcs.panelShapes(…, Pages=[1 2], Dpi=150)
%
%   res … 構造体。フィールド "p<ページ>" = 図形の並び (N×12、上からの bp):
%         [左 上 右 下  R G B  線の太さ (0 = 塗り)  角の丸み (左上 右上 右下 左下)]
%   同じ色の画素のつながった塊のうち、外の四角を (穴を埋めて) 8.5 割以上埋めるものを四角とする。
%   塊が穴を埋めた面積の 6 割未満なら枠の線 (太さ = 面積 / 周り)。角の丸みは、角から対角線に沿って空いている画素の数から
%   (丸みの半径 r の角は、角から r(√2−1) 空く)。影 (灰色のぼかし) は色がそろわず塊が小さいので採らない。

arguments
    pdf string
    outDir string
    opts.Pages double = []
    opts.Dpi (1,1) double = 150
end
res = struct();
if ~license("test", "Image_Toolbox") || exist("bwconncomp", "file") ~= 2 || ~isfile(pdf), return; end
if ~isfolder(outDir), mkdir(outDir); end
pages = opts.Pages;
if isempty(pages)
    [st, out] = system(sprintf('pdfinfo "%s"', pdf));
    t = regexp(out, 'Pages:\s+(\d+)', "tokens", "once");
    if st ~= 0 || isempty(t), return; end
    pages = 1:str2double(t{1});
end
pre = fullfile(outDir, "shape");
[st, ~] = system(sprintf('pdftoppm -r %d -f %d -l %d -png "%s" "%s"', opts.Dpi, min(pages), max(pages), pdf, pre));
if st ~= 0, return; end
f = dir(pre + "-*.png");
sc = opts.Dpi / 72;
for k = pages(:)'
    hit = f(endsWith({f.name}, sprintf("-%d.png", k)) | endsWith({f.name}, sprintf("-%02d.png", k)) | endsWith({f.name}, sprintf("-%03d.png", k)));
    if isempty(hit), continue; end
    I = imread(fullfile(hit(1).folder, hit(1).name));
    if size(I, 3) == 1, I = repmat(I, 1, 1, 3); end
    S = shapesOf(double(I(:, :, 1:3)));
    if ~isempty(S)
        S(:, [1:4 8:12]) = S(:, [1:4 8:12]) / sc;
        res.("p" + k) = S;
    end
end
end

function S = shapesOf(I)
[h, w, ~] = size(I);
S = zeros(0, 12);
ink = max(abs(I - 255), [], 3) > 12;
if ~any(ink(:)), return; end
q = floor(I / 12);
key = q(:, :, 1) * 10000 + q(:, :, 2) * 100 + q(:, :, 3);
key(~ink) = -1;
[u, ~, j] = unique(key(ink));
n = accumarray(j, 1);
minPx = 0.0015 * h * w;
for c = find(n >= minPx)'
    M = key == u(c);
    cc = bwconncomp(M);
    for i = 1:cc.NumObjects
        px = cc.PixelIdxList{i};
        if numel(px) < minPx / 3, continue; end
        [r, cl] = ind2sub([h w], px);
        x0 = min(cl); x1 = max(cl); y0 = min(r); y1 = max(r);
        bw = x1 - x0 + 1; bh = y1 - y0 + 1;
        if bw < 8 || bh < 6 || bw > 0.98 * w && bh > 0.98 * h, continue; end
        B = false(bh, bw); B(sub2ind([bh bw], r - y0 + 1, cl - x0 + 1)) = true;
        F = imfill(B, "holes");
        if nnz(F) < 0.85 * bw * bh, continue; end
        rgb = zeros(1, 3);
        for ch = 1:3
            P = I(:, :, ch); rgb(ch) = round(median(P(px)));
        end
        if nnz(B) < 0.6 * nnz(F)
            lw = nnz(B) / (2 * (bw + bh));                       % 枠の線
            if lw > 0.25 * min(bw, bh), continue; end
            rad = zeros(1, 4);
        else
            lw = 0;
            rad = [cornerRadius(F), cornerRadius(fliplr(F)), cornerRadius(rot90(F, 2)), cornerRadius(flipud(F))];
        end
        % 縁の画素 (なめらかにした縁は色が少し違い、塊に入らない) の分だけ外へ
        S(end+1, :) = [x0 - 1.5, y0 - 1.5, x1 + 0.5, y1 + 0.5, rgb, lw, rad]; %#ok<AGROW>
    end
end
end

function r = cornerRadius(F)
% 左上の角の丸みの半径 (画素)。角から対角線に沿って、塊の外の画素がいくつ続くか
m = min(size(F));
d = 0;
while d < m && ~F(d + 1, d + 1), d = d + 1; end
if d <= 1, r = 0; else, r = d * sqrt(2) / (sqrt(2) - 1); end   % 対角線の 1 歩 = √2 画素
end
