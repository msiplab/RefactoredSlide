function dest = publishToMatlabDrive(dest)
% PUBLISHTOMATLABDRIVE  利用者に必要なファイルだけを MATLAB Drive のフォルダへコピーする
%
%   addpath tools; publishToMatlabDrive                % 既定: <MATLAB Drive>/refactoredslide
%   publishToMatlabDrive(tmp)                          % 一時フォルダへ (tools/buildApp・buildToolbox が使う)
%
%   コピーするもの (アプリの動作に要るもの):
%     RefactoredSlideApp.m, ReconstructedSlideApp.m (改名前の起動の名前), rcsSetup.m, +rcs/, latex/ (reconstructedslide.sty), tools/pptx_build.py (PowerPoint を組み立てる)・pptx_fit.py と pptx_render.ps1 (PowerPoint で描いて照合する)・math_ocr.py (数式 OCR),
%     resources/, samples/ (見本の tex), tests/, README.md, MANUAL.md・MANUAL-en.md と docs/manual/figures/ (マニュアルの画面写真)・refactoredslide-manual.pdf・-en.pdf (組版してあれば), CHANGELOG.md, LICENSE,
%     docs/tutorial/ (チュートリアルの元の tex など) と、一番上にチュートリアルの PDF・.pptx・動画・HTML (できていれば。日英),
%     SlideCore/ (共通の部品 +slc・latex・tools・resources を同梱。AnimatedSlide・VoicedSlide と同じ。rcsSetup が見つける)
%   コピーしないもの: CLAUDE.md (開発者向け), tools/ の組み立ての道具 (このファイル・buildToolbox・buildApp), dist/, .git
%   Python の部品 (python-pptx・pdfplumber・pypdf) は同梱しない (利用者の PC で［Python の準備］が入れる)。
%
%   コピー先のフォルダは作り直す (消えたファイルが残らないように)。ただしコピー先の直下にある利用者のファイルには触れない。
%   共有するときは MATLAB Drive Online でこのフォルダを「閲覧のみ」で共有し、利用者には自分の MATLAB Drive に
%   コピーして使ってもらう (次の更新で上書きされるため)。使い方: MATLAB でそのフォルダに移動 → rcsSetup → RefactoredSlideApp。
%   Drive に出すのは Windows 側 (チュートリアルの照合した .pptx・動画が Windows にしか無いので)。

arguments
    dest string = ""
end
if strlength(dest) == 0
    if ispc
        base = fullfile(getenv("USERPROFILE"), "MATLAB Drive");
    else
        base = fullfile(getenv("HOME"), "MATLAB-Drive");
        if ~isfolder(base), base = fullfile(getenv("HOME"), "MATLAB Drive"); end
    end
    dest = fullfile(base, string(slc.addonSetting("RefactoredSlide", "driveFolder", "refactoredslide")));   % 名前はアドオンの settings.json で変えられる
end
root = fileparts(fileparts(mfilename("fullpath")));
if ~isfolder(dest), mkdir(dest); end

% --- フォルダごと (作り直す) ---
for d = ["+rcs", "latex", "resources", "tests"]
    fresh(fullfile(root, d), fullfile(dest, d));
end
% samples/ は tex などの見本だけ (組版の途中のファイル・PDF・pptx は写さない)
target = fullfile(dest, "samples"); if isfolder(target), rmdir(target, "s"); end
for f = dir(fullfile(root, "samples", "**", "*"))'
    if f.isdir || ~endsWith(f.name, [".tex", ".md", ".csv"]), continue; end
    rel = extractAfter(string(f.folder), strlength(fullfile(root, "samples")));
    out = fullfile(target, rel); if ~isfolder(out), mkdir(out); end
    copyfile(fullfile(f.folder, f.name), fullfile(out, f.name));
end
% tools/ は実行時に要るもの (組み立てる pptx_build.py、照合する pptx_fit.py と pptx_render.ps1、数式 OCR の math_ocr.py) だけ
target = fullfile(dest, "tools"); if isfolder(target), rmdir(target, "s"); end; mkdir(target);
for f = ["pptx_build.py", "pptx_fit.py", "pptx_render.ps1", "math_ocr.py"]
    copyfile(fullfile(root, "tools", f), fullfile(target, f));
end

% --- 共通の部品 SlideCore を同梱する ---
rcsSetup(Quiet=true);
core = fileparts(fileparts(which("slc.version")));
target = fullfile(dest, "SlideCore");
if isfolder(target), rmdir(target, "s"); end
mkdir(target);
for d = ["+slc", "latex", "tools", "resources"]
    copyfile(fullfile(core, d), fullfile(target, d));
end
for f = ["README.md", "CHANGELOG.md", "LICENSE"]
    if isfile(fullfile(core, f)), copyfile(fullfile(core, f), fullfile(target, f)); end
end

% --- マニュアルの画面写真 (MANUAL.md が相対パスで読む) ---
fresh(fullfile(root, "docs", "manual", "figures"), fullfile(dest, "docs", "manual", "figures"));
% PDF 版 (docs/manual で latexmk。git に入れないので、組版してあるときだけ。AnimatedSlide と同じく一番上に)
for n = ["refactoredslide-manual.pdf", "refactoredslide-manual-en.pdf"]     % 日本語版・英語版
    pdf = fullfile(root, "docs", "manual", n);
    if isfile(pdf), copyfile(pdf, fullfile(dest, n)); end
end

% --- チュートリアル (0.14.0) ---
% 元の tex など (docs/tutorial。利用者がアプリで変換を試せる) と、一番上に PDF・変換した .pptx・読み上げの動画と 1 ファイルの HTML
% (できていれば。どれも Windows 側が作る = 照合に PowerPoint が要るので。git には入れない)
tut = fullfile(root, "docs", "tutorial");
target = fullfile(dest, "docs", "tutorial"); if isfolder(target), rmdir(target, "s"); end; mkdir(target);
for f = dir(tut)'
    if ~f.isdir && endsWith(f.name, [".tex", ".sty", ".m", ".csv", ".json"]) || f.name == "latexmkrc"
        copyfile(fullfile(tut, f.name), fullfile(target, f.name));
    end
end
items = [fullfile(tut, "refactoredslide-tutorial" + [".pdf", ".pptx", "-en.pdf", "-en.pptx"]), ...
         fullfile(tut, "refactoredslide-tutorial_out", "RefactoredSlide入門" + [".mp4", ".html"]), ...
         fullfile(tut, "refactoredslide-tutorial-en_out", "Introduction to RefactoredSlide" + [".mp4", ".html"])];
for f = items
    if isfile(f), [~, n, e] = fileparts(f); copyfile(f, fullfile(dest, n + e)); end
end

% --- 単体のファイル ---
for f = ["RefactoredSlideApp.m", "ReconstructedSlideApp.m", "rcsSetup.m", "README.md", "MANUAL.md", "MANUAL-en.md", "CHANGELOG.md", "LICENSE"]
    copyfile(fullfile(root, f), fullfile(dest, f));
end

d = dir(fullfile(dest, "**", "*"));
d = d(~[d.isdir]);
fprintf("%d 個のファイル (%.1f MB) を %s にコピーしました。\n", numel(d), sum([d.bytes]) / 1e6, dest);
fprintf("使い方: MATLAB でこのフォルダに移動 → rcsSetup → RefactoredSlideApp\n");
end

function fresh(src, dst)
% フォルダを作り直してコピー (消えたファイルが残らないように)
if isfolder(dst), rmdir(dst, "s"); end
copyfile(src, dst);
end
