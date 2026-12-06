function r = makeTutorial(opts)
% MAKETUTORIAL  RefactoredSlide 入門 (refactoredslide-tutorial.tex) を組版し、PowerPoint に変換する
%
%   makeTutorial                 % 組版 (PDF) → 変換 (refactoredslide-tutorial.pptx。tex の横)
%   makeTutorial(Lang="en")      % 英語版 (refactoredslide-tutorial-en.tex)
%   r = makeTutorial(Dir=tempdir, Fit=false)   % 別の場所に書き出す・照合しない (テスト用)
%
%   変換はアプリで tex を選んで［▶ PowerPoint に書き出す］を押すのと同じ (どちらも rcs.convert)。
%   この資料そのものが変換の見本: 元の PDF と変換した .pptx を並べて配る。
%   読み上げの動画は makeTutorialVideo (AnimatedSlide で上演して録画する)。

arguments
    opts.Lang string = "ja"
    opts.Dir string = ""
    opts.Fit logical = logical.empty     % 既定はアプリと同じ (PowerPoint のある Windows なら照合する)
end
here = string(fileparts(mfilename("fullpath")));
run(fullfile(fileparts(fileparts(here)), "rcsSetup.m"));
if isempty(opts.Fit), opts.Fit = rcs.hasPowerPoint(); end
suffix = ""; if opts.Lang ~= "ja", suffix = "-" + opts.Lang; end
name = "refactoredslide-tutorial" + suffix;
tex = fullfile(here, name + ".tex");

fprintf("組版しています (LuaLaTeX)…\n"); t0 = tic;
[st, out] = system(sprintf('cd "%s" && latexmk -interaction=nonstopmode "%s.tex"', here, name));
if st ~= 0, error("rcs:tutorialTex", "組版できませんでした:\n%s", out); end
fprintf("PDF: %s (%.0f 秒)\n", fullfile(here, name + ".pdf"), toc(t0));

dst = fullfile(here, name + ".pptx");
if strlength(opts.Dir) > 0, dst = fullfile(opts.Dir, name + ".pptx"); end
t0 = tic;
r = rcs.convert(tex, Out=dst, Fit=opts.Fit, Progress=@(m) fprintf("  %s\n", m));
for m = r.msgs(:)', fprintf("  注意: %s\n", m); end
fprintf("PowerPoint: %s (%d 枚、ノートのページ %d。%.0f 秒)\n", r.out, numel(r.pages), r.notes, toc(t0));
end
