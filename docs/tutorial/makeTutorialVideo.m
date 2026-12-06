function out = makeTutorialVideo(opts)
% MAKETUTORIALVIDEO  RefactoredSlide 入門を AnimatedSlide で読み上げて録画し、MP4 にする
%
%   makeTutorialVideo              % docs/tutorial/refactoredslide-tutorial_out/RefactoredSlide入門.mp4 と .html
%   makeTutorialVideo(Lang="en")   % 英語版 (refactoredslide-tutorial-en.tex と -en_project.json。声は Kokoro)
%   makeTutorialVideo(Record=false) % 録画せず、AnimatedSlide の書き出しだけ (印 [*語] の見つからない警告を見る)
%
%   AnimatedSlide でこの tex を開いて［🎬 発表を録画する］を押すのと同じ (どちらも asl.makeVideo)。
%   AnimatedSlide は隣のフォルダ ../AnimatedSlide (か環境変数 ANIMATEDSLIDE_ROOT) から使う (開発用の道具。配るアプリには要らない)。
%   設定 (題名・声・ミッピーの位置・読み替え辞書など) は refactoredslide-tutorial_project.json にある
%   (AnimatedSlide のアプリで tex を開いて変え、［プロジェクトを保存］。このスクリプトには値を書かない)。
%   声: メイン (読み上げ) は合成音声だけで姿なし、サブはミッピー。日本語は Open JTalk (M001・Mei)、英語は Kokoro。
%   数分かかる (読み上げの実時間)。ffmpeg と、Linux では xwininfo が要る。チュートリアルの生成物 (PDF・照合した .pptx・動画) は Windows 側が作る (照合に PowerPoint が要るので 1 か所で)。

arguments
    opts.Lang string = "ja"
    opts.Record logical = true
end
here = string(fileparts(mfilename("fullpath")));
aslRoot = string(getenv("ANIMATEDSLIDE_ROOT"));
if strlength(aslRoot) == 0, aslRoot = fullfile(fileparts(fileparts(fileparts(here))), "AnimatedSlide"); end
if ~isfile(fullfile(aslRoot, "aslSetup.m"))
    error("rcs:noAnimatedSlide", "AnimatedSlide がありません: %s (隣のフォルダに clone するか、ANIMATEDSLIDE_ROOT を設定してください)", aslRoot);
end
run(fullfile(aslRoot, "aslSetup.m"));
suffix = ""; if opts.Lang ~= "ja", suffix = "-" + opts.Lang; end
name = "refactoredslide-tutorial" + suffix;
cfg = asl.loadProject(fullfile(here, name + "_project.json"));
cfg.texFile = fullfile(here, name + ".tex");          % 置き場所で決まるものだけここで (アプリの setPdf と同じ)
cfg.scriptFile = "";
cfg.outDir = fullfile(here, name + "_out");
if ~isfolder(cfg.outDir), mkdir(cfg.outDir); end
cfg.pdfFile = asl.compileTex(cfg.texFile);
n = pdfinfo(cfg.pdfFile).NumPages;
[S, T, ~, found] = asl.readTexNarration(cfg.pdfFile, n, slc.popplerTool(cfg, "pdfdetach"));
if ~found, error("rcs:noNarration", "tex にセリフが埋め込まれていません (SlideCore の s2vnarration.sty が見つかる所で組版してください)。"); end
if ~opts.Record
    out = fullfile(cfg.outDir, "viewer");
    [~, msgs] = asl.exportViewer(cfg, S, T, out);
    for m = msgs', fprintf("  注意: %s\n", m); end
    fprintf("書き出し: %s (注意 %d 件)\n", out, numel(msgs));
    return
end
[out, html, msgs] = asl.makeVideo(cfg, S, T, Progress=@(k, nn, what) fprintf("  %s %d/%d\n", what, k, nn));
for m = msgs', fprintf("  注意: %s\n", m); end
if strlength(html) > 0, d = dir(html); fprintf("1 ファイルの HTML: %s (%.1f MB)\n", html, d.bytes / 1e6); end
end
