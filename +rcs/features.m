function T = features(opts)
% FEATURES  この PC で使える機能の一覧 (機能・使えるか・要るもの)
%
%   T = rcs.features()             % 入っているかを見る (数秒)
%   T = rcs.features(Try=true)     % OCR と字の場所 (CRAFT) は小さな絵で実際に試す (単独アプリで動くかを確かめる)
%
%   T は table: Feature (機能)、Ok (使えるか)、Needs (要るもの・入れ方)、Detail (見つけた場所や版)。
%   画面の［使える機能］も同じ表を出す。

arguments
    opts.Try (1,1) logical = false
end
rows = cell(0, 4);
    function add(f, ok, needs, detail)
        rows(end+1, :) = {string(f), logical(ok), string(needs), string(detail)};
    end

[py, ok] = rcs.pythonEnv();
add(rcs.tr("PowerPoint を書く"), ok, rcs.tr("Python 3.10 以上と部品 (python-pptx・pdfplumber)。［Python の準備］で入れる"), pick(ok, py));
[ok, d] = tool("pdfinfo -v", "pdfinfo");
add(rcs.tr("PDF を読む (ページ数)"), ok, rcs.tr("Poppler の pdfinfo (TeX Live にも入っている)"), d);
[ok, d] = tool("latexmk -v", "latexmk");
add(rcs.tr("TeX (beamer) から変換"), ok, rcs.tr("TeX Live (latexmk・LuaLaTeX)"), d);
[ok, d] = tool("synctex help", "synctex");
add(rcs.tr("数式の絵に元の TeX (IguanaTeX の印)"), ok, rcs.tr("TeX Live の SyncTeX (TeX から変換するとき)"), d);
[ok, d] = tool("pdfdetach -v", "pdfdetach");
add(rcs.tr("PDF のセリフを発表者ノートに"), ok, rcs.tr("Poppler の pdfdetach (無ければ PDF の横の .s2v を読む)"), d);
ok = rcs.hasPowerPoint();
add(rcs.tr("元の PDF との照合"), ok, "PowerPoint (Windows)", "");
ok = rcs.hasOcr();
d = "";
if ok && opts.Try, [ok, d] = tryOcr(); end
add(rcs.tr("文字の無いページの OCR"), ok, rcs.tr("Computer Vision Toolbox と Poppler の pdftoppm・pdftotext"), d);
ok = rcs.hasOcr() && exist("detectTextCRAFT", "file") == 2;
d = "";
if ok && opts.Try, [ok, d] = tryCraft(); end
add(rcs.tr("OCR の前に字の場所を見つける"), ok, rcs.tr("Computer Vision Toolbox Model for Text Detection (アドオン。無くても OCR はできる)"), d);
ok = license("test", "Image_Toolbox") && exist("bwconncomp", "file") == 2;
add(rcs.tr("色の付いた枠で分ける"), ok, "Image Processing Toolbox", "");
[py, ok] = rcs.mathOcrEnv();
add(rcs.tr("数式 OCR (pix2tex)"), ok, rcs.tr("Python 3.10〜3.12 と pix2tex・PyTorch。［数式 OCR の準備］で入れる"), pick(ok, py));

T = cell2table(rows, VariableNames=["Feature", "Ok", "Needs", "Detail"]);
end

function s = pick(ok, s)
if ~ok, s = ""; end
end

function [ok, d] = tool(cmd, name)
% 外のコマンドがあるか (版の表示に名前が出るか。終わりの番号は版によって 0 でないことがある)
[~, out] = system(cmd);
L = splitlines(strtrim(string(out)));
ok = contains(lower(out), lower(name)) && ~contains(lower(out), ["is not recognized", "not found", "認識されていません"]);
d = "";
if ok, d = L(find(contains(lower(L), lower(name)), 1)); end
end

function I = sample()
% 白地に黒の小さな字の絵 (OCR を試す)
I = insertText(255 * ones(80, 360, 3, "uint8"), [10 15], "Sample 123", FontSize=36, TextColor="black", BoxOpacity=0);
end

function [ok, d] = tryOcr()
try
    r = ocr(im2gray(sample()), Model="english");
    ok = contains(r.Text, "123");
    d = sprintf(rcs.tr("読めた字: %s"), strtrim(string(r.Text)));
catch e
    ok = false; d = e.message;
end
end

function [ok, d] = tryCraft()
try
    b = detectTextCRAFT(sample());
    ok = ~isempty(b);
    d = sprintf(rcs.tr("見つけた字の場所: %d"), size(b, 1));
catch e
    ok = false; d = e.message;
end
end
