function app = ReconstructedSlideApp(varargin)
% RECONSTRUCTEDSLIDEAPP  改名前 (0.15 まで) の起動の名前。RefactoredSlideApp を開く
%
%   app = ReconstructedSlideApp(…)   % RefactoredSlideApp(…) と同じ
%
%   ReconstructedSlide は 0.16.0 で RefactoredSlide に改名した。
app = RefactoredSlideApp(varargin{:});
end
