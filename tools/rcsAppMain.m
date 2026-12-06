function rcsAppMain(varargin)
% RCSAPPMAIN  単独アプリ (tools/buildApp) の入口。RefactoredSlideApp を開き、窓が閉じるまで待つ
%
%   RefactoredSlide.exe                  % 空の状態で開く
%   RefactoredSlide.exe lecture.tex      % PDF か TeX を選んだ状態で開く

app = RefactoredSlideApp(varargin{:}); %#ok<NASGU>
if ~isdeployed, return; end
while true
    f = findall(groot, "Type", "figure");
    if isempty(f), break; end
    waitfor(f(1));
end
end
