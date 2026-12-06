function [F, msgs] = fitPptx(pptx, infoFile, work, opts)
% FITPPTX  書き出した .pptx を PowerPoint で描かせ、元の PDF の字の位置と照合して文字の箱を直す (Windows の PowerPoint)
%
%   [F, msgs] = rcs.fitPptx("x.pptx", "fitinfo.json", workDir)
%
%   pptx_build.py が書いた fitinfo.json (箱ごとの行の字の箱と、元の字の画素の絵 fit-mask-<スライド>.png) から、
%   元の行の範囲 (左・右・上・基準線・字の高さ) を MATLAB の行列の計算で測り (ツールボックスは要らない)、5 回くり返す:
%     tools/pptx_fit.py probe (確かめ用の .pptx) → tools/pptx_render.ps1 (PowerPoint で PNG に)
%     → ここで測る (色で箱を見分け、行に分けて範囲) → tools/pptx_fit.py step (箱を直し、次の回の確かめ用も作る)
%   測り方: 行 = 横の投影で字の無い列で区切り、薄い行 (上付き・下付き) は近い行に。左右・上 = 字の画素の端、
%   基準線 = 列ごとのいちばん下の字の画素の中央値と、そこから 1 画素以内の列の平均 (1 画素より細かく)、字の高さ = 列ごとの高さの中央値。
%   F … まとめ (boxes, spacing, size, moved, width, pitch, breaks_set, mismatch, breaks, residual, seconds)

arguments
    pptx string
    infoFile string
    work string
    opts.Progress = []
    opts.Bar = []                          % 進み具合 fn(割合 0〜1, 文)。回ごと
    opts.Cancel = []                       % 中止するか fn() → true なら回の初めで rcs:cancelled のエラー (.pptx はその前の回のまま)
end
t0 = tic;
msgs = strings(0, 1);
DPI = 216;                                    % pptx_build.py の FIT_DPI と同じ
sc = DPI / 72;
[py, ok] = rcs.pythonEnv();
if ~ok, error("rcs:noPython", rcs.tr("PowerPoint を書く Python の部品がまだありません。［Python の準備］を押してください。")); end
tools = fullfile(rcs.appRoot(), "tools");
if ~isfolder(work), mkdir(work); end

% 元の行の範囲
info = jsondecode(slc.readText(infoFile));
if ~iscell(info), info = num2cell(info); end
stats = containers.Map("KeyType", "char", "ValueType", "any");
masks = containers.Map("KeyType", "char", "ValueType", "any");
lineBoxes = containers.Map("KeyType", "char", "ValueType", "any");   % 箱ごと: 元の字の画素の絵の名前と、行の字の箱 (bp)
for i = 1:numel(info)
    b = info{i};
    if ~isKey(masks, b.mask), masks(b.mask) = imread(b.mask) > 0; end
    M = masks(b.mask);
    L = b.lines; if ~iscell(L), L = num2cell(L); end
    lineBoxes(b.name) = struct("mask", b.mask, "boxes", cell2mat(cellfun(@(l) l.box(:)', L(:), UniformOutput=false)));
    st = cell(numel(L), 1);
    for j = 1:numel(L)
        bx = L{j}.box(:)';
        x0 = max(1, floor(bx(1) * sc) - 1); y0 = max(1, floor(bx(2) * sc));
        x1 = min(size(M, 2), ceil(bx(3) * sc) + 3); y1 = min(size(M, 1), ceil(bx(4) * sc) + 2);
        s = lineStats(M(y0:y1, x0:x1));
        if isempty(s), st{j} = []; else, st{j} = (s + [x0 - 1, x0 - 1, y0 - 1, y0 - 1, 0]) / sc; end
    end
    stats(b.name) = st;
end
statsFile = fullfile(work, "stats.json");
writeJson(statsFile, stats);
fitFile = fullfile(work, "fit.json");
writeJson(fitFile, struct("pptx", pptx, "info", infoFile, "stats", statsFile, "work", work));

ROUNDS = 5;
ppt = openPowerPoint();                       % 5 回とも同じ PowerPoint で描く (毎回起動すると 1 回 3〜4 秒)
try                                           % 終わったら (エラーでも) 自分で起動した PowerPoint を閉じる (つなぎ直したときは新しい方)
    runPy(py, fullfile(tools, "pptx_fit.py"), "probe", fitFile, 0);
    for rnd = 0:ROUNDS - 1
        if ~isempty(opts.Cancel) && opts.Cancel(), error("rcs:cancelled", rcs.tr("中止しました。")); end
        if ~isempty(opts.Bar), opts.Bar(rnd / ROUNDS, sprintf(rcs.tr("元の PDF と照合しています (%d / %d 回目)…"), rnd + 1, ROUNDS)); end
        say(opts.Progress, sprintf(rcs.tr("照合 %d / %d 回目…"), rnd + 1, ROUNDS));
        D = jsondecode(slc.readText(fullfile(work, "round" + rnd, "decks.json")));
        decks = D.decks; if ~iscell(decks), decks = num2cell(decks); end
        files = cellfun(@(d) string(d.pptx), decks); dirs = cellfun(@(d) string(d.png), decks);
        ppt = render(ppt, fullfile(tools, "pptx_render.ps1"), files, dirs, D.width);
        got = containers.Map("KeyType", "char", "ValueType", "any");
        single = containers.Map("KeyType", "char", "ValueType", "any");
        poc = containers.Map("KeyType", "char", "ValueType", "any");   % 位相限定相関で測った箱のずれ [dx dy 山の高さ] (bp)
        for d = 1:numel(decks)
            dk = decks{d};
            C = triples(dk.colors);
            for s = unique(cellfun(@(c) c{1}, C))'
                Mc = colorMasks(readRgb(fullfile(dk.png, sprintf("p-%d.png", s))));
                for c = C(cellfun(@(c) c{1}, C) == s)'
                    nm = char(c{1}{2}); o = stats(nm); o = vertcat(o{:});   % 元の行 (数と高さ)
                    if isempty(o), hx = inf; else, hx = median(o(:, 4) - o(:, 3)) * sc; end
                    got(nm) = rowsOf(Mc{c{1}{3} + 1}, size(o, 1), hx) / sc;
                    lb = lineBoxes(nm);
                    v = pocShift(masks(lb.mask), Mc{c{1}{3} + 1}, lb.boxes * sc);
                    if ~isempty(v), poc(nm) = [v(1:2) / sc, v(3)]; end
                end
            end
            Ls = triples(dk.lines);
            for s = unique(cellfun(@(c) c{1}, Ls))'
                Mc = colorMasks(readRgb(fullfile(dk.png, sprintf("p-%d.png", s))));
                R = rowsOf(Mc{7}) / sc;
                items = Ls(cellfun(@(c) c{1}, Ls) == s);
                if size(R, 1) == numel(items)               % 行の数が合うときだけ (合わなければ 1 行ずつの比較を使わない)
                    for k = 1:numel(items)
                        single(items{k}{2} + "|" + items{k}{3}) = R(k, :);
                    end
                end
            end
        end
        writeJson(fullfile(work, "round" + rnd, "measure.json"), struct("got", got, "single", single, "poc", poc));
        if rnd < ROUNDS - 1, cmd = "step"; else, cmd = "adjust"; end   % 直して次の回の確かめ用も (Python の起動を半分に)
        out = runPy(py, fullfile(tools, "pptx_fit.py"), cmd, fitFile, rnd);
    end
catch e
    closePowerPoint(ppt); rethrow(e)
end
closePowerPoint(ppt);
L = splitlines(strtrim(string(out)));
F = jsondecode(L(end));
F.seconds = toc(t0);
end

function v = pocShift(O, Q, boxes)
% 位相限定相関 (POC) で、PowerPoint の描いた箱の字 Q を元の字 O に重ねるずれ [dx dy 山の高さ] (画素。1 画素より細かく)。
% 範囲 = 箱の行の字の箱 (boxes、画素 [x0 y0 x1 y1]) を合わせた四角 + 余白 (行の高さの 0.8 倍、8 画素以上)。元の絵は行の字の箱の
% 中だけ (隣の箱・数式の絵の字を入れない)。字の端の数画素で測る基準線・左端より、字の形全体で測るので、「：」「，」など画素の
% 少ない字や、TeX と PowerPoint で字の形が少し違うときにも強い (0.15.2。文の中の数式の絵の前後の字がずれて見えていた)。
% 字が少ない、山が低い (0.25 未満)、ずれが余白を超えるときは [] (今までの左端・基準線で動かす)
v = [];
persistent hasIpt
if isempty(hasIpt), hasIpt = ~isempty(which("imregcorr")) && license("test", "Image_Toolbox"); end
if ~hasIpt, return; end                       % Image Processing Toolbox が無ければ今までの左端・基準線で
h = max(boxes(:, 4) - boxes(:, 2));
pad = max(8, round(0.8 * h));
x0 = max(1, floor(min(boxes(:, 1))) - pad); y0 = max(1, floor(min(boxes(:, 2))) - pad);
x1 = min([size(O, 2), size(Q, 2)], [], "all"); y1 = min([size(O, 1), size(Q, 1)], [], "all");
x1 = min(x1, ceil(max(boxes(:, 3))) + pad); y1 = min(y1, ceil(max(boxes(:, 4))) + pad);
if x1 - x0 < 16 || y1 - y0 < 16, return; end
keep = false(y1 - y0 + 1, x1 - x0 + 1);
for k = 1:size(boxes, 1)
    a = max(1, floor(boxes(k, 1:2)) - [x0 y0]); z = min(size(keep, [2 1]), ceil(boxes(k, 3:4)) - [x0 y0] + 2);
    keep(a(2):z(2), a(1):z(1)) = true;
end
A = O(y0:y1, x0:x1) & keep;
B = Q(y0:y1, x0:x1);
if nnz(A) < 20 || nnz(B) < 20, return; end
[tf, peak] = imregcorr(imgaussfilt(single(B), 1), imgaussfilt(single(A), 1), "translation");
t = tf.Translation;
if peak < 0.25 || any(abs(t) > pad - 2), return; end
v = [t(1), t(2), peak];
end

function s = lineStats(M)
% 字の画素 (logical) の範囲 [左 右 上 基準線 字の高さ] (画素の縁の座標: 左 = 最初の列 - 1、右 = 最後の列、上 = 最初の行 - 1、
% 基準線 = いちばん下の字の画素の行)。字が無ければ []
cols = find(any(M, 1));
if isempty(cols), s = []; return; end
Mc = M(:, cols);
n = size(M, 1);
[~, top] = max(Mc, [], 1);
[~, bf] = max(flipud(Mc), [], 1);
bot = n - bf + 1;
med = median(bot);
b = mean(bot(abs(bot - med) <= 1));           % 中央値のまわりの平均 (下に伸びる字に引かれず、1 画素より細かく)
s = [cols(1) - 1, cols(end), min(top) - 1, b, median(bot - top + 1)];
end

function R = rowsOf(M, n, hx)
% 字の画素を行に分ける (横の投影で字の無い行で区切る。行の高さの 1/4 未満の薄い行は、近くの行に足す) → [左 右 上 基準線 高さ] の並び (画素)。
% n・hx (元の行の数と高さ、画素) を渡すと、元より少ないときは、元の行の 1.6 倍より高い行 (行どうしが触れて 1 つに見えた) を
% 真ん中あたりで字の画素がいちばん少ない所で分ける
R = zeros(0, 5);
p = any(M, 2);
if ~any(p), return; end
d = diff([false; p; false]);
st = find(d == 1); en = find(d == -1) - 1;
bands = [st en];
tall = max(en - st + 1);
merged = bands(1, :);
for i = 2:size(bands, 1)
    a = merged(end, :); b = bands(i, :);
    if ((b(2) - b(1) + 1) < 0.25 * tall || (a(2) - a(1) + 1) < 0.25 * tall) && b(1) - a(2) < 0.3 * tall
        merged(end, 2) = b(2);
    else
        merged(end + 1, :) = b; %#ok<AGROW>
    end
end
if nargin >= 3 && isfinite(hx)
    % つないでも元の行の高さの 1.1 倍に収まる帯どうしは 1 行に (0.15.4。「：」だけの行は 2 つの点の間に字の無い帯があり、
    % 2 行に分かれて上の点を基準線と見て、点の間隔だけ下へ動かしていた。2 行をつなぐと 2 倍を超えるのでつながない)
    i = 1;
    while i < size(merged, 1)
        if merged(i + 1, 2) - merged(i, 1) + 1 <= 1.1 * hx
            merged(i, 2) = merged(i + 1, 2); merged(i + 1, :) = [];
        else
            i = i + 1;
        end
    end
end
if nargin >= 3
    prof = sum(M, 2);
    while size(merged, 1) < n
        hh = merged(:, 2) - merged(:, 1) + 1;
        [hm, k] = max(hh);
        if hm <= 1.6 * hx, break; end
        a = merged(k, 1); z = merged(k, 2);
        lo = a + round(0.3 * hm); hi = a + round(0.7 * hm);
        [~, m] = min(prof(lo:hi)); cut = lo + m - 1;
        merged = [merged(1:k - 1, :); [a, cut - 1]; [cut + 1, z]; merged(k + 1:end, :)];
    end
end
for i = 1:size(merged, 1)
    s = lineStats(M(merged(i, 1):merged(i, 2), :));
    if ~isempty(s), R(end + 1, :) = s + [0 0 merged(i, 1) - 1, merged(i, 1) - 1, 0]; end %#ok<AGROW>
end
end

function C = colorMasks(img)
% 黒の背景に 7 色で描いた字 → 色ごとの字の画素。字のふちのぼかしは明るさが下がるだけなので、
% いちばん明るいチャンネルの半分より明るいチャンネルの組で色を見分ける (pptx_fit.py の PALETTE の順)
pal = [1 0 0; 0 1 0; 0 0 1; 1 1 0; 0 1 1; 1 0 1; 1 1 1];
img = double(img(:, :, 1:3));
mx = max(img, [], 3);
ink = mx > 90;
on = 2 * img > mx;
C = cell(1, 7);
for k = 1:7
    m = ink;
    for c = 1:3
        if pal(k, c), m = m & on(:, :, c); else, m = m & ~on(:, :, c); end
    end
    C{k} = m;
end
end

function img = readRgb(f)
% PowerPoint の書き出した PNG (色の少ない絵は色番号の絵や灰色で書かれる) → RGB (uint8)
[img, map] = imread(f);
if ~isempty(map), img = im2uint8(ind2rgb(img, map)); end
if size(img, 3) == 1, img = repmat(img, 1, 1, 3); end
img = img(:, :, 1:3);
end

function T = triples(v)
% [[スライド, 名前, 値], …] (jsondecode でセル配列) → {{スライド, 名前 (string), 値}}
T = {};
if isempty(v), return; end
if ~iscell(v), v = num2cell(v, 2); end
for i = 1:numel(v)
    e = v{i};
    if ~iscell(e), e = num2cell(e); end
    T{end + 1} = {double(e{1}), string(e{2}), e{3}}; %#ok<AGROW>
end
T = T(:);
end

function ppt = openPowerPoint()
% PowerPoint (COM)。struct(app, owned = 自分で起動したか)。COM が使えなければ app = [] (pptx_render.ps1 で描く)
ppt = struct("app", [], "owned", false);
try
    [~, out] = system('tasklist /FI "IMAGENAME eq POWERPNT.EXE" /NH');
    running = contains(string(out), "POWERPNT", IgnoreCase=true);
    ppt.app = actxserver("PowerPoint.Application");
    ppt.owned = ~running;                     % 動いていた PowerPoint (利用者のもの) は終わらせない
catch
end
end

function closePowerPoint(ppt)
if isempty(ppt.app), return; end
try
    if ppt.owned && ppt.app.Presentations.Count == 0, ppt.app.Quit(); end
catch
end
try, delete(ppt.app); catch, end
end

function ppt = render(ppt, script, files, dirs, width)
% 確かめ用の .pptx を PNG (<dir>/p-<番号>.png) に。窓なし・読み取り専用で開いて閉じる。
% つながりが切れたら (ほかの処理が PowerPoint を終わらせたときなど) つなぎ直して 1 回だけやり直す
if ~isempty(ppt.app)
    for i = 1:numel(files)
        try
            exportCom(ppt.app, files(i), dirs(i), width);
        catch
            closePowerPoint(ppt); ppt = openPowerPoint();
            if isempty(ppt.app), break; end
            exportCom(ppt.app, files(i), dirs(i), width);
        end
    end
    if ~isempty(ppt.app), return; end
end
cmd = sprintf('powershell -NoProfile -ExecutionPolicy Bypass -File "%s" -Pptx "%s" -OutDir "%s" -Width %d', ...
    script, strjoin(files, "|"), strjoin(dirs, "|"), width);
[st, out] = system(cmd);
if st ~= 0, error("rcs:fitRender", rcs.tr("PowerPoint で描けませんでした: %s"), strtrim(out)); end
end

function exportCom(app, file, dir, width)
pres = app.Presentations.Open(char(file), -1, 0, 0);   % ReadOnly, Untitled = なし, WithWindow = なし
c = onCleanup(@() pres.Close());
if ~isfolder(dir), mkdir(dir); end
h = round(width * pres.PageSetup.SlideHeight / pres.PageSetup.SlideWidth);
for k = 1:pres.Slides.Count
    pres.Slides.Item(k).Export(char(fullfile(dir, sprintf("p-%d.png", k))), "PNG", width, h);
end
end

function out = runPy(py, script, cmd, fitFile, rnd)
[st, out] = system(sprintf('"%s" -I "%s" %s "%s" %d', py, script, cmd, fitFile, rnd));
if st ~= 0, error("rcs:fit", "pptx_fit.py %s: %s", cmd, strtrim(out)); end
end

function writeJson(f, v)
fid = fopen(f, "w", "n", "UTF-8"); fprintf(fid, "%s", jsonencode(v)); fclose(fid);
end

function say(fn, m)
if ~isempty(fn), fn(m); end
end
