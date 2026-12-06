function [files, msgs] = compilePasses(texFile, workDir, opts)
% COMPILEPASSES  beamer の tex を reconstructedslide.sty で 3 回組版する (record / design / deco)
%
%   files = rcs.compilePasses("lecture.tex", workDir)
%   files.record・design・deco … 3 つの PDF、files.marks … 位置の印 (<jobname>.pptx.txt)、
%   files.s2v … セリフ (s2vnarration.sty を使っていれば。無ければ "")
%
%   利用者の tex は変えない。latexmk の -pretex で \RequirePackage{reconstructedslide} を前に足し、-jobname で
%   名前を分けて workDir に書く。tex のフォルダに latexmkrc があればその設定 (組版の方式・TEXINPUTS) に従い、
%   無ければ LuaLaTeX。3 つは並べて組版する (backgroundPool。できなければ順に)。

arguments
    texFile string
    workDir string
    opts.Parallel (1,1) logical = true
    opts.Latexmk string = "latexmk"
    opts.Bar = []                          % 進み具合 fn(割合 0〜1, 文)。3 回のうち終わった数で
end
texFile = slc.toAbs(texFile);
if ~isfile(texFile), error("rcs:noTex", rcs.tr("tex が見つかりません: %s"), texFile); end
[folder, name] = fileparts(texFile);
if ~isfolder(workDir), mkdir(workDir); end
msgs = strings(0, 1);

% TeX の検索先: RefactoredSlide の latex/ (reconstructedslide.sty) と SlideCore の latex/ (s2vnarration.sty)、アドオンの latex/ (slc.addons)
dirs = [string(fullfile(rcs.appRoot(), "latex")), string(fullfile(slc.coreRoot(), "latex")), slc.addonDirs("latex", "RefactoredSlide")'];
texinputs = join(replace(dirs, "\", "/") + "//", pathsep) + pathsep + string(getenv("TEXINPUTS"));
engine = "-lualatex";
if isfile(fullfile(folder, "latexmkrc")) || isfile(fullfile(folder, ".latexmkrc")), engine = ""; end
% 前に足す code を使わせる (%S → %P)。latexmk の -usepretex は $latex などを "latex %O %P" に置き換えるので、
% latexmkrc の組版の方式 (研究室のスライドのテンプレートの uplatex など) が消えて組版できなかった。
% latexmkrc を読んだ後に、その命令の %S だけを %P に変える (2026-11-03)
rc = fullfile(workDir, "rcs-pretex.rc");
writelines(["# RefactoredSlide: keep the user's TeX commands, but input the pre-TeX code first"
    "foreach my $c (\$latex, \$lualatex, \$pdflatex, \$xelatex) { $$c =~ s/%S/%P/g; }"], rc);

modes = ["record", "design", "deco"];
cmds = strings(1, 3);
for i = 1:3
    job = name + "-rcs-" + modes(i);
    pretex = "\def\reconstructedslidemode{" + modes(i) + "}\RequirePackage{reconstructedslide}";
    drop = "";
    if modes(i) ~= "record", drop = "S2V_DROP_NARRATION=1"; end      % セリフを書くのは record だけ
    sync = "";
    if modes(i) == "record", sync = "-synctex=1"; end                % 数式の絵の元の TeX を探す (IguanaTeX の印)
    % PATH もこの MATLAB のものを渡す (背景のスレッドの system は、MATLAB の中で setenv した PATH を見ないことがあり、
    % latexmk が見つからなかった。2026-10-31)
    if ispc
        envs = string(sprintf('set "PATH=%s" && set "TEXINPUTS=%s" && ', getenv("PATH"), texinputs));
        if drop ~= "", envs = envs + sprintf('set "%s" && ', drop); end
        cmds(i) = sprintf('cd /d "%s" && %s"%s" %s %s -interaction=nonstopmode -outdir="%s" -jobname="%s" -r "%s" "-pretex=%s" "%s.tex"', ...
            folder, envs, opts.Latexmk, engine, sync, workDir, job, rc, pretex, name);
    else
        envs = string(sprintf("PATH='%s' TEXINPUTS='%s' %s ", getenv("PATH"), texinputs, drop));
        cmds(i) = sprintf('cd "%s" && %s"%s" %s %s -interaction=nonstopmode -outdir="%s" -jobname="%s" -r "%s" "-pretex=%s" "%s.tex"', ...
            folder, envs, opts.Latexmk, engine, sync, workDir, job, rc, replace(pretex, "\", "\\"), name);
    end
end

st = zeros(1, 3); out = strings(1, 3);
done = false;
if opts.Parallel
    try
        F = parallel.FevalFuture.empty;
        for i = 1:3, F(i) = parfeval(backgroundPool, @system, 2, cmds(i)); end
        bar(opts.Bar, NaN, rcs.tr("tex を組版しています (3 回を並べて)…"));   % 3 つともほぼ同時に終わるので、割合は出さない
        for j = 1:3                                        % 終わった順に
            [i, s, o] = fetchNext(F); st(i) = s; out(i) = string(o);
            bar(opts.Bar, j / 3, sprintf(rcs.tr("tex を組版しています (%d / 3)…"), j));
        end
        done = true;
    catch
        done = false;                                      % 背景のスレッドが使えなければ順に
    end
end
if ~done
    for i = 1:3
        [st(i), o] = system(cmds(i)); out(i) = string(o);
        bar(opts.Bar, i / 3, sprintf(rcs.tr("tex を組版しています (%d / 3)…"), i));
    end
end

files = struct();
for i = 1:3
    job = name + "-rcs-" + modes(i);
    pdf = fullfile(workDir, job + ".pdf");
    if st(i) ~= 0 || ~isfile(pdf)
        lg = fullfile(workDir, job + ".log"); detail = out(i);
        if isfile(lg)
            e = regexp(slc.readText(lg), '(?m)^! .*$', 'match');
            if ~isempty(e), detail = strjoin(unique(string(e), "stable"), newline); end
        end
        error("rcs:tex", rcs.tr("tex の組版に失敗しました (%s, %s):\n%s"), texFile, modes(i), detail);
    end
    files.(modes(i)) = string(pdf);
end
files.marks = string(fullfile(workDir, name + "-rcs-record.pptx.txt"));
files.synctex = string(fullfile(workDir, name + "-rcs-record.synctex.gz"));
if ~isfile(files.synctex), files.synctex = ""; end
if ~isfile(files.marks)
    error("rcs:noMarks", rcs.tr("位置の印が書かれていません。beamer の tex ですか？ (%s)"), files.marks);
end
% s2vnarration.sty は <jobname>.s2v を tex のフォルダに書くので、作業用のフォルダに移す (tex のフォルダを汚さない)
files.s2v = "";
for i = 1:3
    s = fullfile(folder, name + "-rcs-" + modes(i) + ".s2v");
    if isfile(s)
        if modes(i) == "record"
            files.s2v = string(fullfile(workDir, name + "-rcs-record.s2v"));
            movefile(s, files.s2v, "f");
        else
            delete(s);
        end
    end
end
end

function bar(fn, f, m)
if ~isempty(fn), fn(f, m); end
end
