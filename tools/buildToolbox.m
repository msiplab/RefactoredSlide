function file = buildToolbox(outDir)
% BUILDTOOLBOX  RefactoredSlide を MATLAB のツールボックス (.mltbx) にする (MATLAB を持っている人向け)
%
%   addpath tools; buildToolbox            % dist/RefactoredSlide-<版>.mltbx
%   buildToolbox(outDir)
%
%   中身は publishToMatlabDrive の写し (SlideCore も同梱)。利用者は .mltbx をダブルクリックで入れ、
%   コマンド ウィンドウで RefactoredSlideApp と打つ。パスはインストールが足す (このフォルダと SlideCore/)。
%   識別子 (下の id) は変えない: 同じ id の新しい版を入れると、MATLAB が前の版を置き換える。
%   作るのは Linux 側 (AnimatedSlide と同じ分担)。git には入れず、MATLAB Drive の slidetools/toolbox/ に置く。

arguments
    outDir string = ""
end
id = "9cb20fdf-8187-459c-b07c-1c42a899e7df";          % RefactoredSlide のツールボックスの識別子 (固定)
root = fileparts(fileparts(mfilename("fullpath")));
if strlength(outDir) == 0, outDir = fullfile(root, "dist"); end
if ~isfolder(outDir), mkdir(outDir); end
run(fullfile(root, "rcsSetup.m"));
appVer = regexprep(extractBefore(rcs.version(), " "), '[^\d\.]', '');

stage = fullfile(tempdir, "RefactoredSlide");      % フォルダの名前がインストール先の名前になる
if isfolder(stage), rmdir(stage, "s"); end
publishToMatlabDrive(stage);

o = matlab.addons.toolbox.ToolboxOptions(stage, id, ...
    ToolboxName="RefactoredSlide", ToolboxVersion=appVer, ...
    Summary="PDF か beamer の TeX を、PowerPoint で直せるスライド (.pptx) にする (MSIP Lab)", ...
    AuthorName="Shogo MURAMATSU", AuthorCompany="MSIP Lab, Niigata University", ...
    ToolboxImageFile=fullfile(stage, "resources", "logomsiplab.png"), ...
    ToolboxMatlabPath=[string(stage), fullfile(stage, "SlideCore")], ...
    OutputFile=fullfile(outDir, "RefactoredSlide-" + appVer + ".mltbx"));
o.Description = "使い方: コマンド ウィンドウで RefactoredSlideApp。初めてのときは［Python の準備］を押します (Python 3.10 以上が要ります)。" + ...
    "TeX を入力にするときは TeX Live (latexmk) が要ります。説明はインストール先のフォルダの README.md " + ...
    "(MATLAB の［アドオン］→［アドオンの管理］→ RefactoredSlide の［…］→［フォルダーを開く］)。";
matlab.addons.toolbox.packageToolbox(o);
file = o.OutputFile;
d = dir(file);
fprintf("できました: %s (%.1f MB)\n", file, d.bytes / 1e6);
end
