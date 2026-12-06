function outDir = buildApp(outDir, opts)
% BUILDAPP  RefactoredSlide を MATLAB Compiler で単独アプリにする (MATLAB を持たない人向け)
%
%   addpath tools; buildApp                  % dist/app-<win64|glnxa64>/ に作る (インストーラーも)
%   buildApp(outDir, Installer=false)        % exe だけ (試すとき。数分速い)
%
%   できるもの (outDir の中):
%     installer/  … RefactoredSlideInstaller (MATLAB Runtime をネットから入れてアプリを入れる。利用者にはこれを渡す)
%     app/        … RefactoredSlide.exe (Linux は RefactoredSlide と run_RefactoredSlide.sh)
%     samples/、README.md、MANUAL.md と docs/ (画面写真)、はじめに.txt
%   MATLAB Compiler はその OS のものしか作れないので、Windows 版は Windows で、Linux 版は Linux で作る (AnimatedSlide と同じ)。
%   できたものは MATLAB Drive の slidetools/windows/RefactoredSlide/ (Linux は linux/RefactoredSlide/) に置く。
%   中身は publishToMatlabDrive の写し (SlideCore も) を一時フォルダに作ってから固める。
%   外部のツール (Python・TeX Live・Poppler の pdfinfo) は MATLAB 版と同じく、その PC に入れたものを呼ぶ。

arguments
    outDir string = ""
    opts.Installer logical = true
end
root = fileparts(fileparts(mfilename("fullpath")));
if strlength(outDir) == 0, outDir = fullfile(root, "dist", "app-" + computer("arch")); end
if isempty(ver("compiler")) || ~license("test", "Compiler"), error("MATLAB Compiler (製品とライセンス) がありません。アドオン エクスプローラーで入れてください。"); end
run(fullfile(root, "rcsSetup.m"));
appVer = regexprep(extractBefore(rcs.version(), " "), '[^\d\.]', '');

% --- 写しを作る (SlideCore も同梱)。依存の解析が写しの方を見るよう、パスの先頭に置く ---
stage = fullfile(tempdir, "rcs-app-stage");
if isfolder(stage), rmdir(stage, "s"); end
publishToMatlabDrive(stage);
copyfile(fullfile(root, "tools", "rcsAppMain.m"), fullfile(stage, "rcsAppMain.m"));
oldPath = path; restore = onCleanup(@() path(oldPath));
addpath(stage, fullfile(stage, "SlideCore"));

% データのファイル (sty・Python・画像・英訳) は依存の解析で見つからないので渡す (単独アプリの中では rcs.appRoot / slc.coreRoot が探す)
add = ["latex", "tools", "resources", "README.md", "MANUAL.md", "MANUAL-en.md", "LICENSE", fullfile("SlideCore", ["latex", "tools", "resources", "LICENSE"])];
add = fullfile(stage, add);
add = add(isfolder(add) | isfile(add));
if isfolder(fullfile(outDir, "app")), rmdir(fullfile(outDir, "app"), "s"); end
o = compiler.build.StandaloneApplicationOptions(fullfile(stage, "rcsAppMain.m"), ...
    ExecutableName="RefactoredSlide", ExecutableVersion=appVer, ...
    ExecutableIcon=fullfile(stage, "resources", "logomsiplab.png"), ...
    OutputDir=fullfile(outDir, "app"), AdditionalFiles=add, ...
    AutoDetectDataFiles=true, TreatInputsAsNumeric=false, Verbose="off");
fprintf("MATLAB Compiler で組み立てています (数分かかります): %s\n", outDir);
if ispc
    % Windows はコンソールの窓を出さない形にし、MATLAB Runtime が立ち上がるまで起動画面を出す (AnimatedSlide と同じ)
    o.ExecutableSplashScreen = slc.splashImage(fullfile(stage, "splash.png"), App="RefactoredSlide", Version=appVer, ...
        Logo=fullfile(stage, "resources", "logomsiplab.png"));
    results = compiler.build.standaloneWindowsApplication(o);
else
    results = compiler.build.standaloneApplication(o);
end

% --- 横に置くもの (利用者が開く・写す) ---
if isfolder(fullfile(outDir, "samples")), rmdir(fullfile(outDir, "samples"), "s"); end
copyfile(fullfile(stage, "samples"), fullfile(outDir, "samples"));
if isfolder(fullfile(outDir, "docs")), rmdir(fullfile(outDir, "docs"), "s"); end
copyfile(fullfile(stage, "docs"), fullfile(outDir, "docs"));    % MANUAL.md の画面写真
for f = ["README.md", "MANUAL.md", "MANUAL-en.md", "LICENSE", "refactoredslide-manual.pdf", "refactoredslide-manual-en.pdf", ...
        "refactoredslide-tutorial" + [".pdf", ".pptx", "-en.pdf", "-en.pptx"], ...   % チュートリアル (できていれば。0.14.0)
        "RefactoredSlide入門" + [".mp4", ".html"], "Introduction to RefactoredSlide" + [".mp4", ".html"]]
    if isfile(fullfile(stage, f)), copyfile(fullfile(stage, f), fullfile(outDir, f)); end
end
writeReadme(fullfile(outDir, "はじめに.txt"), appVer);

if opts.Installer
    p = compiler.package.InstallerOptions(results, ...
        InstallerName="RefactoredSlideInstaller", ApplicationName="RefactoredSlide", Version=appVer, ...
        AuthorName="Shogo MURAMATSU", AuthorCompany="MSIP Lab, Niigata University", ...
        Summary="PDF か beamer の TeX を、PowerPoint で直せるスライド (.pptx) にする", ...
        InstallerIcon=fullfile(stage, "resources", "logomsiplab.png"), ...
        RuntimeDelivery="web", OutputDir=fullfile(outDir, "installer"));
    fprintf("インストーラーを作っています: %s\n", p.OutputDir);
    compiler.package.installer(results, Options=p);
end
fprintf("できました: %s\n", outDir);
end

function writeReadme(file, appVer)
% 共有フォルダのリンク: アドオンの settings.json の {"RefactoredSlide": {"shareLink": "…"}} (slc.addonSetting)。
% なければ MATLAB の設定 setpref("RefactoredSlide", "shareLink", "…")。どちらもなければ書かない (公開のリポジトリに入れない)
link = string(slc.addonSetting("RefactoredSlide", "shareLink", string(getpref("RefactoredSlide", "shareLink", ""))));
tools = string(slc.addonSetting("RefactoredSlide", "toolsFolder", "slidetools"));   % 配る共有フォルダの名前 (アドオンの settings.json。無ければ仮の名前)
if strlength(link) > 0, share = "共有リンク: " + link; else, share = "(共有フォルダの場所は、配った人に聞いてください)"; end
t = [
"RefactoredSlide " + appVer + " (単独アプリ / standalone application)"
""
"MATLAB を持っていない人のための形です。MATLAB を持っている人は、ツールボックス RefactoredSlide-<版>.mltbx を使ってください"
"(https://github.com/msiplab/RefactoredSlide/releases か、共有フォルダ " + tools + " の toolbox/)。"
share
""
"■ 入れ方"
"  installer/ の RefactoredSlideInstaller を実行します。MATLAB Runtime (無料) もネットから入ります。"
"  (Runtime がすでにある PC では、app/ の RefactoredSlide をそのまま実行できます)"
""
"■ 使い方"
"  refactoredslide-manual.pdf か MANUAL.md (使い方の説明) を見てください。初めてのときは［Python の準備］を押します (Python 3.10 以上が要ります。python.org から)。"
"  TeX (beamer) を入力にするときは TeX Live (latexmk) が要ります。PDF だけなら要りません。"
"  samples/ に beamer の見本があります。"
""
"--- English ---"
"For users without MATLAB. Run installer/RefactoredSlideInstaller (it downloads the free MATLAB Runtime)."
"See refactoredslide-manual-en.pdf or MANUAL-en.md for how to use it."
"On first use press [Set up Python] (Python 3.10 or later is required). TeX Live (latexmk) is needed for TeX input."
];
writelines(t, file, Encoding="UTF-8");
end
