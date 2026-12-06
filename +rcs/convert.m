function result = convert(inFile, opts)
% CONVERT  PDF か beamer の tex を、半編集可能な PowerPoint (.pptx) にする
%
%   r = rcs.convert("lecture.tex")                    % lecture.pptx を tex の横に
%   r = rcs.convert("slides.pdf", Out="x.pptx")
%   r = rcs.convert(…, Progress=@(msg) disp(msg))     % 進み具合を知らせる
%
%   tex (beamer): reconstructedslide.sty で 3 回組版し (rcs.compilePasses)、
%     背景 = テーマのデザインだけの絵、図 = 元の絵の切り抜き、飾り (ブロックの箱など) = 透明な絵、
%     題・本文 = 編集できる文字 (字体・大きさ・色・太字)、項目 = PowerPoint の箇条書き (印は beamer の項目の色)。
%   PDF: 背景 = 文字を消したページの絵、文字 = PDF の文字を行・段落にまとめた編集できる文字。
%   どちらも、セリフ (s2vnarration.sty で書いたもの) があれば発表者ノートに入れる (VoicedSlide・AnimatedSlide で読み戻せる形)。
%   続くページでページの番号が同じもの (beamer の \pause・<+-> などの段階) は 1 枚にまとめ、
%   後の段階で出る文字・図をクリックの「表示」、消えるものを「非表示」のアニメーションにする (Overlays=false で 1 ページ 1 枚)。
%   スライドの大きさは元の紙と同じ。
%   Fit=true (PowerPoint のある Windows の既定): 書いた .pptx を PowerPoint に描かせ、元の PDF の字の位置と照合して、
%   文字の箱の位置・字の間隔・行間・段落の前の空き・幅 (折り返し) を直す (tools/pptx_fit.py。5 回描く)。
%   数式の絵・図・背景は元の位置のまま。数式は PowerPoint の数式にしない。
%   Ocr=true (Computer Vision Toolbox があるときの既定): PDF の文字の無いページ (スキャン・字を図形にした PDF) を
%   OCR で読んで編集できる文字にし、読んだ字を背景の絵から消す (rcs.ocrPages。OcrModel = "japanese" / "english")。
%   MathOcr=true (数式 OCR の Python (rcs.mathOcrEnv) があるときの既定): 元の TeX の分からない数式の絵
%   (PDF だけのときの数式、TeX の元を見つけられなかった数式) を pix2tex で読み、IguanaTeX の印を付ける (PC の中だけ)。
%
%   Tables=true: 表 (tabular) を PowerPoint の表にする (罫線は元の絵のまま、表は線も塗りも無し)。
%   Shapes=true: 文字を囲む枠 (ブロックの題と本文の箱・\colorbox の帯・枠の線) を PowerPoint の図形にする
%   (rcs.panelShapes。角の丸みも写す。影は絵のまま)。どちらも tex のとき。見た目は元と少し違うことがある。
%   CleanNotes=true: ノートのセリフから、AnimatedSlide のポインタの印 ([*語] → 語、[*読み|語] → 読み、[*@名前]・[*x,y]・[*-] → 消す)
%   と @ で始まる行 (キャラクターの指示) を外し、普通の文にする (配る資料にするとき。既定はオフ = VoicedSlide・AnimatedSlide で読み戻せる形)。
%
%   Bar=@(割合, 文) …: 全体の進み具合 (0〜1) と今していること (画面の進み具合の帯。組版 3 回・枠と OCR はページごと・
%   PowerPoint の組み立てはページごと・照合は回ごと)。Cancel=@() …: true を返すと、区切り (ページ・回) で止めて
%   rcs:cancelled のエラーにする (組版の 3 回は終わるまで待つ。照合の途中で止めたときは .pptx はその前の回のまま)。
%
%   r.out … 書いた .pptx、r.pages … スライドごとの数 (page・pages = まとめたページ・texts・figures・steps = 段階の数)、r.msgs … 知らせ

arguments
    inFile string
    opts.Out string = ""
    opts.Progress = []
    opts.Dpi (1,1) double = 200
    opts.FigDpi (1,1) double = 300
    opts.Overlays (1,1) logical = true        % 同じページ番号の段階を 1 枚にまとめてアニメーションに
    opts.Keep (1,1) logical = false            % 作業用のフォルダを残す (確かめるとき)
    opts.Fit (1,1) logical = rcs.hasPowerPoint()   % PowerPoint で描いて元の PDF と照合し、文字の箱を直す (Windows)
    opts.Ocr (1,1) logical = rcs.hasOcr()          % 文字の無いページを OCR で読む (PDF のとき。Computer Vision Toolbox)
    opts.OcrModel string {mustBeMember(opts.OcrModel, ["japanese", "english"])} = "japanese"
    opts.MathOcr (1,1) logical = hasMathOcr()       % 元の TeX の分からない数式の絵を pix2tex で読み IguanaTeX の印を
    opts.Tables (1,1) logical = true                % 表 (tabular) を PowerPoint の表に (false: 列ごとの文字の箱)
    opts.Shapes (1,1) logical = true                % 文字を囲む枠 (ブロックの箱・色の帯) を PowerPoint の図形に (false: 絵)
    opts.CleanNotes (1,1) logical = false           % ノートのポインタの印 ([*語] など) と @ の行を外して普通の文に
    opts.Bar = []                                   % 進み具合 fn(割合 0〜1, 文)
    opts.Cancel = []                                % 中止するか fn() → logical
end
inFile = slc.toAbs(inFile);
if ~isfile(inFile), error("rcs:noInput", rcs.tr("ファイルが見つかりません: %s"), inFile); end
[folder, name, ext] = fileparts(inFile);
ext = lower(ext);
if ~ismember(ext, [".tex", ".pdf"]), error("rcs:badInput", rcs.tr("PDF か TeX (.tex) を選んでください: %s"), inFile); end
out = opts.Out;
if strlength(out) == 0, out = fullfile(folder, name + ".pptx"); end
out = slc.toAbs(out);
say = @(m) progress(opts.Progress, m);
fitOn = opts.Fit && rcs.hasPowerPoint();
% 進み具合の帯: 段階ごとの受け持ち (全体の割合)。part(a, b) は段階の中の割合 f を全体の a〜b に写す
% (f が NaN = 割合の分からない間 (組版の 3 回を並べて待つ間) は NaN のまま渡す)。
% 受け持ちはチュートリアル (28 枚) で測った時間の比: 組版 71 秒・枠 9 秒・組み立て 15 秒・照合 100 秒
part = @(a, b) @(f, m) bar(opts.Bar, a + (b - a) * min(max(f, 0), 1) + 0 * f, m);
if ext == ".tex", s0 = 0.35; elseif opts.Ocr && rcs.hasOcr(), s0 = 0.20; else, s0 = 0; end   % 組版 / OCR
s1 = s0 + 0.05;                                                    % 枠
if fitOn, s2 = s1 + 0.25 * (1 - s1); else, s2 = 0.98; end          % PowerPoint の組み立て (残りは照合)
stop = @() checkCancel(opts.Cancel);
bar(opts.Bar, 0, rcs.tr("準備しています…"));

[py, ok] = rcs.pythonEnv();
if ~ok
    error("rcs:noPython", rcs.tr("PowerPoint を書く Python の部品がまだありません。［Python の準備］を押してください。"));
end
work = string(tempname) + "-reconstructedslide";
mkdir(work);
c = onCleanup(@() cleanup(work, opts.Keep));

spec = struct("out", out, "dpi", opts.Dpi, "figdpi", opts.FigDpi, "overlays", opts.Overlays);
msgs = strings(0, 1);
if ext == ".tex"
    say(rcs.tr("tex を 3 回組版しています (ふつう・デザインだけ・飾りだけ)…"));
    f = rcs.compilePasses(inFile, work, Bar=part(0, s0));
    stop();
    spec.mode = "tex"; spec.record = f.record; spec.design = f.design; spec.deco = f.deco; spec.marks = f.marks;
    spec.synctex = f.synctex; spec.texdir = string(folder);     % 数式の絵の元の TeX (IguanaTeX の印)
    nP = pageCount(f.record);
    if f.s2v ~= ""
        [S, ~, extra] = slc.parseNarration(slc.readText(f.s2v), nP);
        notes = rcs.notesText(S, extra);
    else
        notes = containers.Map("KeyType", "char", "ValueType", "char");
    end
else
    spec.mode = "pdf"; spec.pdf = inFile;
    nP = pageCount(inFile);
    notes = containers.Map("KeyType", "char", "ValueType", "char");
    try
        [S, ~, found, extra] = slc.readPdfNarration(inFile, nP);
        if found, notes = rcs.notesText(S, extra); end
    catch e
        msgs(end+1) = sprintf(rcs.tr("セリフを読めませんでした (ノートは空): %s"), e.message);
    end
    if opts.Ocr && rcs.hasOcr()
        [O, m] = rcs.ocrPages(inFile, fullfile(work, "ocr"), Model=opts.OcrModel, Progress=say, Bar=part(0, s0), Cancel=opts.Cancel);
        if ~isempty(fieldnames(O))
            spec.ocr = O; msgs = [msgs; m(:)];
        end
    elseif opts.Ocr
        msgs(end+1) = rcs.tr("Computer Vision Toolbox が無いので、文字の無いページは絵のままです。");
    end
end
spec.notes = notesStruct(notes);
spec.cleannotes = opts.CleanNotes;
if opts.Fit && ~fitOn
    msgs(end+1) = rcs.tr("PowerPoint が無いので、元の PDF との照合はしませんでした。");
end
if fitOn, spec.fitinfo = fullfile(work, "fitinfo.json"); end
if opts.MathOcr
    [mpy, mok] = rcs.mathOcrEnv();
    if mok
        spec.mathocr = struct("python", mpy, "script", fullfile(rcs.appRoot(), "tools", "math_ocr.py"), "work", fullfile(work, "mathocr"));
    else
        msgs(end+1) = rcs.tr("数式 OCR (pix2tex) の準備がまだなので、数式の絵に IguanaTeX の印を付けられないものがあります。");
    end
end

% 色の付いた枠 (ブロック・色の箱・図)。枠をまたいで字・行をつながない (Image Processing Toolbox があるとき)
if ext == ".tex", src = spec.record; else, src = inFile; end
spec.regions = rcs.panelRegions(src, fullfile(work, "panel"), Bar=part(s0, s1));
stop();
% 表と枠: 表 (tabular) は PowerPoint の表に、文字を囲む枠 (ブロックの箱・色の帯) は PowerPoint の図形に (tex のとき)
spec.tables = opts.Tables;
if opts.Shapes && ext == ".tex"
    spec.shapes = rcs.panelShapes(spec.deco, fullfile(work, "shapes"));
end

say(rcs.tr("PowerPoint を組み立てています…"));
specFile = fullfile(work, "spec.json");
spec.progress = fullfile(work, "progress.txt");     % 組み立ての進み具合 (pptx_build.py が書く)
spec.cancel = fullfile(work, "cancel");             % これを作ると pptx_build.py が止まる
fid = fopen(specFile, "w", "n", "UTF-8"); fprintf(fid, "%s", jsonencode(spec)); fclose(fid);
builder = fullfile(rcs.appRoot(), "tools", "pptx_build.py");
[st, txt] = runBuilder(sprintf('"%s" -I "%s" "%s"', py, builder, specFile), spec, part(s1, s2), opts.Cancel);
if st == 3 && isfile(spec.cancel)
    error("rcs:cancelled", rcs.tr("中止しました。"));
end
if st ~= 0 || ~isfile(out)
    error("rcs:build", rcs.tr("PowerPoint を書けませんでした:\n%s"), txt);
end
L = splitlines(strtrim(string(txt)));
rep = jsondecode(L(end));
result = struct("out", out, "pages", rep.pages, "msgs", msgs, "notes", double(notes.Count), "fit", []);
if fitOn
    say(rcs.tr("PowerPoint で描いて、元の PDF の字の位置と照合しています (5 回)…"));
    try
        F = rcs.fitPptx(out, spec.fitinfo, fullfile(work, "fit"), Progress=say, Bar=part(s2, 1), Cancel=opts.Cancel);
        result.fit = F;
        say(sprintf(rcs.tr("照合: 文字の箱 %d、位置を直した %d、字の間隔を直した段落 %d、字の大きさ %d、改行を入れた段落 %d、幅 %d、行間 %d (%.0f 秒)"), ...
            F.boxes, F.moved, F.spacing, F.size, F.breaks_set, F.width, F.pitch, F.seconds));
        if ~isempty(F.mismatch)
            msgs(end+1) = sprintf(rcs.tr("照合: 行の数が元と違う箱が残ったスライド: %s"), strjoin(string(F.mismatch(:)'), ", "));
        end
        if ~isempty(F.breaks)
            msgs(end+1) = sprintf(rcs.tr("照合: 折り返しの位置が元と違う箱が残ったスライド: %s"), strjoin(string(F.breaks(:)'), ", "));
        end
    catch e
        if e.identifier == "rcs:cancelled", rethrow(e); end
        msgs(end+1) = sprintf(rcs.tr("元の PDF との照合ができませんでした (照合する前の .pptx のままです): %s"), e.message);
    end
end
bar(opts.Bar, 1, rcs.tr("できました"));
result.msgs = msgs;
say(sprintf(rcs.tr("できました: %s (%d 枚)"), out, numel(rep.pages)));
nAnim = sum(arrayfun(@(p) p.steps > 1, rep.pages));
if isfield(rep, "mathpics") && rep.mathpics > 0
    say(sprintf(rcs.tr("数式 OCR (pix2tex): 元の TeX の分からない数式の絵 %d のうち %d に IguanaTeX の印を付けました (読み違いは IguanaTeX で直してください)"), ...
        rep.mathpics, rep.mathocr));
end
if nAnim > 0
    say(sprintf(rcs.tr("段階のあるフレーム %d 枚をクリックのアニメーションにしました"), nAnim));
end
end

function s = notesStruct(notes)
% 構造体のフィールド名は数字で始められないので、p + ページ番号 (pptx_build.py も同じ鍵で読む)
s = struct();
for k = string(keys(notes))
    s.("p" + k) = notes(char(k));
end
end

function n = pageCount(pdf)
% ページ数 (pdfinfo の "Pages:"。Poppler・xpdf のどちらでも)
[st, out] = system(sprintf('pdfinfo "%s"', pdf));
t = regexp(out, 'Pages:\s+(\d+)', "tokens", "once");
if st == 0 && ~isempty(t), n = str2double(t{1}); else, n = 9999; end
end

function progress(fn, m)
if ~isempty(fn), fn(m); end
end

function bar(fn, f, m)
if ~isempty(fn), fn(f, m); end
end

function checkCancel(fn)
if ~isempty(fn) && fn(), error("rcs:cancelled", rcs.tr("中止しました。")); end
end

function [st, txt] = runBuilder(cmd, spec, barFn, cancelFn)
% pptx_build.py を背景のスレッドで動かし、書く進み具合 (spec.progress) を帯に出す。中止を頼まれたら spec.cancel を作る
% (Python がスライドの区切りで止まる)。背景のスレッドが使えなければ、そのまま動かす (帯は進まない)
try
    F = parfeval(backgroundPool, @system, 2, cmd);
catch
    [st, txt] = system(cmd); return
end
c = onCleanup(@() stopBuilder(F, spec.cancel));     % エラー・中断 (Ctrl+C) でも Python を止める
asked = false;
while ~wait(F, "finished", 0.25)
    t = "";
    try %#ok<TRYNC>
        t = strtrim(string(fileread(spec.progress)));
    end
    w = split(t);
    if numel(w) == 3
        n = str2double(w(2:3));
        switch w(1)
            case "pages", barFn(0.92 * n(1) / max(n(2), 1), sprintf(rcs.tr("スライドを作っています (%d / %d ページ)…"), n(1), n(2)));
            case "math", barFn(0.94, sprintf(rcs.tr("数式の絵を pix2tex で読んでいます (%d 個)…"), n(2)));
            case "save", barFn(0.98, rcs.tr("PowerPoint のファイルに書いています…"));
        end
    end
    if ~asked && ~isempty(cancelFn) && cancelFn()
        fclose(fopen(spec.cancel, "w")); asked = true;
    end
end
if ~isempty(F.Error), rethrow(F.Error); end
[st, txt] = fetchOutputs(F);
end

function stopBuilder(F, cancelFile)
% 終わっていなければ、cancel のファイルで Python を止めてから待ちをやめる
if F.State ~= "finished"
    try %#ok<TRYNC>
        fclose(fopen(cancelFile, "w"));
        wait(F, "finished", 30);
    end
    cancel(F);
end
end

function cleanup(work, keep)
if keep || ~isfolder(work), return; end
try
    rmdir(work, "s");
catch
    % 組版などがまだファイルをつかんでいる (中止したとき)。一時フォルダなので残しても害はない
end
end

function tf = hasMathOcr()
[~, tf] = rcs.mathOcrEnv();
end
