function tf = hasPowerPoint()
% HASPOWERPOINT  この PC に PowerPoint (Windows の COM) があるか。照合 (rcs.convert の Fit) に使う
%
%   tf = rcs.hasPowerPoint()
%
%   PowerPoint を起動せずに、登録 (HKEY_CLASSES_ROOT\PowerPoint.Application\CLSID) だけを見る。Windows 以外は false。

persistent cached
if ~isempty(cached), tf = cached; return; end
tf = false;
if ispc
    try
        tf = strlength(string(winqueryreg("HKEY_CLASSES_ROOT", 'PowerPoint.Application\CLSID', ''))) > 0;
    catch
        tf = false;
    end
end
cached = tf;
end
