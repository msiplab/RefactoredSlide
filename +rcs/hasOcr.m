function tf = hasOcr()
% HASOCR  OCR (Computer Vision Toolbox の ocr) が使えるか。文字の無いページを読む (rcs.convert の Ocr) に使う
%
%   tf = rcs.hasOcr()

persistent cached
if isempty(cached)
    cached = license("test", "Video_and_Image_Blockset") && exist("ocr", "file") == 2;
end
tf = cached;
end
