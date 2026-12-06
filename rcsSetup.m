function root = rcsSetup(opts)
% RCSSETUP  RefactoredSlide と、共通の部品 SlideCore (+slc) をパスに加える
%
%   rcsSetup                 % 起動前に 1 回呼ぶ (RefactoredSlideApp も自動で呼ぶ)
%   root = rcsSetup(Quiet=true)
%
%   SlideCore は別のリポジトリ (https://github.com/msiplab/SlideCore)。VoicedSlide・AnimatedSlide と共通の
%   処理 (tex の組版・PDF に埋めたセリフ・画面の言語と配色) を持つ。+slc は次の順に探す: このフォルダの SlideCore
%   (配る形。同梱) → ../SlideCore (隣のフォルダ。開発用に git clone) → 環境変数 SLIDECORE_ROOT。
%   見つかった SlideCore をパスの先頭に置く (ほかのアプリの SlideCore が先にあっても自分の版を使う)。

arguments
    opts.Quiet logical = false
end
minCore = "0.19.0";
root = string(fileparts(mfilename("fullpath")));
if isdeployed, return; end                            % 単独アプリ: +rcs と +slc は組み込み済み
addpath(root);
cands = [fullfile(root, "SlideCore"); fullfile(fileparts(root), "SlideCore"); string(getenv("SLIDECORE_ROOT"))];
found = "";
for c = cands'
    if strlength(c) > 0 && isfile(fullfile(c, "+slc", "version.m"))
        found = c; break
    end
end
if found ~= ""
    addpath(found);
elseif isempty(which("slc.version"))
    error("rcs:noSlideCore", ...
        "SlideCore (+slc) が見つかりません。このフォルダの SlideCore か、隣のフォルダ ../SlideCore " + ...
        "(git clone https://github.com/msiplab/SlideCore) に置くか、環境変数 SLIDECORE_ROOT で場所を指定してください。");
end
v = string(regexp(slc.version(), '^\d+\.\d+\.\d+', "match", "once"));
if versionLess(v, minCore)
    error("rcs:oldSlideCore", "%s", "RefactoredSlide " + rcs.version() + " には SlideCore " + minCore + " 以上が要りますが、使われるのは " + v + ...
        " (" + fileparts(fileparts(which("slc.version"))) + ") です。新しい SlideCore に入れ替えてから、MATLAB を開き直してください。");
end
if ~opts.Quiet
    fprintf("RefactoredSlide %s / SlideCore %s (%s)\n", rcs.version(), slc.version(), fileparts(which("slc.version")));
end
end

function tf = versionLess(a, b)
pa = str2double(split(a, ".")); pb = str2double(split(b, "."));
tf = false;
for i = 1:min(numel(pa), numel(pb))
    if pa(i) < pb(i), tf = true; return; elseif pa(i) > pb(i), return; end
end
end
