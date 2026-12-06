function res = panelRegions(pdf, outDir, opts)
% PANELREGIONS  ページの中の色の付いた枠 (beamer のブロック・色の箱・図) の範囲を見つける (Image Processing Toolbox)
%
%   res = rcs.panelRegions("slides.pdf", workDir)
%   res = rcs.panelRegions(…, Pages=[1 2], Dpi=100)
%
%   res … 構造体。フィールド "p<ページ>" = 範囲の並び (N×4、[左 上 右 下]、PDF の bp、上から)
%   ページを描き、地の色 (いちばん多い色) と違う画素を集め、字 (細い線) を開く演算で消してから、
%   つながった塊のうち、大きく (ページの 1% 以上) 四角に近い (塊の面積 / 外の四角の面積 ≥ 0.8) ものを枠とする
%   (ページのほぼ全体を覆うものは除く)。pptx_build.py は、枠をまたいで字を 1 行にしたり、行を段落・リストにつないだりしない
%   (ブロックの中の行と、ブロックの横の図の説明の行が同じ高さにあると 1 行につながっていた)。

arguments
    pdf string
    outDir string
    opts.Pages double = []
    opts.Dpi (1,1) double = 100
    opts.Bar = []                         % 進み具合 fn(割合 0〜1, 文)。ページごと
end
res = struct();
if ~license("test", "Image_Toolbox") || exist("bwconncomp", "file") ~= 2, return; end
if ~isfolder(outDir), mkdir(outDir); end
pages = opts.Pages;
if isempty(pages)
    [st, out] = system(sprintf('pdfinfo "%s"', pdf));
    t = regexp(out, 'Pages:\s+(\d+)', "tokens", "once");
    if st ~= 0 || isempty(t), return; end
    pages = 1:str2double(t{1});
end
pre = fullfile(outDir, "panel");
[st, ~] = system(sprintf('pdftoppm -r %d -f %d -l %d -png "%s" "%s"', opts.Dpi, min(pages), max(pages), pdf, pre));
if st ~= 0, return; end
f = dir(pre + "-*.png");
sc = opts.Dpi / 72;
for k = pages(:)'
    if ~isempty(opts.Bar), opts.Bar((k - min(pages)) / numel(pages), sprintf(rcs.tr("色の付いた枠を探しています (%d / %d ページ)…"), k, max(pages))); end
    hit = f(endsWith({f.name}, sprintf("-%d.png", k)) | endsWith({f.name}, sprintf("-%02d.png", k)) | endsWith({f.name}, sprintf("-%03d.png", k)));
    if isempty(hit), continue; end
    I = imread(fullfile(hit(1).folder, hit(1).name));
    if size(I, 3) == 1, I = repmat(I, 1, 1, 3); end
    B = boxesOf(double(I(:, :, 1:3)));
    res.("p" + k) = B / sc;
end
end

function B = boxesOf(I)
% 地の色と違う大きな四角い塊の外の四角 [左 上 右 下] (画素)
[h, w, ~] = size(I);
q = floor(I / 8);                                     % 地の色 = 少し丸めた色でいちばん多いもの
key = q(:, :, 1) * 1024 + q(:, :, 2) * 32 + q(:, :, 3);
bgKey = mode(key(:));
bg = reshape([floor(bgKey / 1024), mod(floor(bgKey / 32), 32), mod(bgKey, 32)] * 8 + 4, 1, 1, 3);
M = max(abs(I - bg), [], 3) > 12;
M = imopen(M, strel("square", 7));                    % 字・細い線を消す (枠の中の地は残る)
M = imfill(M, "holes");
cc = bwconncomp(M);
s = regionprops(cc, "BoundingBox", "Area");
B = zeros(0, 4);
for i = 1:numel(s)
    bb = s(i).BoundingBox;                            % [x y w h] (画素の縁)
    ext = s(i).Area / (bb(3) * bb(4));
    if s(i).Area >= 0.01 * h * w && ext >= 0.8 && bb(3) * bb(4) <= 0.9 * h * w
        B(end + 1, :) = [bb(1), bb(2), bb(1) + bb(3), bb(2) + bb(4)]; %#ok<AGROW>
    end
end
end
