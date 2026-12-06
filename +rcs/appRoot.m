function r = appRoot()
% APPROOT  RefactoredSlide のフォルダ (latex・tools・resources のある所)
%
%   r = rcs.appRoot()
%
%   データのファイルはここから引く。MATLAB では +rcs の 1 つ上。単独アプリでは置き場所が違うので
%   slc.deployedRoot で探す (tools/pptx_build.py のあるフォルダ)。

persistent cache
if isempty(cache)
    cache = slc.deployedRoot(fullfile("tools", "pptx_build.py"), string(fileparts(fileparts(mfilename("fullpath")))));
end
r = cache;
end
