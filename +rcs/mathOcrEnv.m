function [py, ok, msg] = mathOcrEnv(opts)
% MATHOCRENV  数式 OCR (pix2tex) の Python の場所を返す。Create=true なら作る (PyTorch を含むので大きい。数 GB・数分)
%
%   [py, ok] = rcs.mathOcrEnv()                  % 作ってあるかを見るだけ
%   [py, ok, msg] = rcs.mathOcrEnv(Create=true)  % 無ければ venv を作り、pix2tex を入れ、重みを落とす (ネットにつなぐ)
%
%   PowerPoint を書く Python (rcs.pythonEnv) とは別の環境 (Windows: %LOCALAPPDATA%\reconstructedslide\python-math、
%   ほか: ~/.local/share/reconstructedslide/python-math)。環境変数 RECONSTRUCTEDSLIDE_MATHPY で、使う python を直接指定できる。
%   元の Python は PyTorch が配っている版 (3.10〜3.12)。Windows の ARM の PC では、部品のそろう x64 の Python を選ぶ
%   (PC の中で動く。式の絵は外に送らない)。部品: pix2tex (MIT)、PyTorch (BSD)。

arguments
    opts.Create (1,1) logical = false
end
msg = "";
env = string(getenv("RECONSTRUCTEDSLIDE_MATHPY"));
if strlength(env) > 0
    py = env; ok = isfile(py) && hasPix2tex(py); return
end
if ispc
    dir0 = fullfile(string(getenv("LOCALAPPDATA")), "reconstructedslide", "python-math");
    py = fullfile(dir0, "Scripts", "python.exe");
else
    dir0 = fullfile(string(getenv("HOME")), ".local", "share", "reconstructedslide", "python-math");
    py = fullfile(dir0, "bin", "python");
end
ok = isfile(py) && hasPix2tex(py);
if ok || ~opts.Create, return; end

base = findBase();
if base == ""
    msg = rcs.tr("数式 OCR に使える Python (3.10〜3.12) が見つかりません。python.org から入れてから、もう一度押してください。");
    return
end
if ~isfolder(fileparts(dir0)), mkdir(fileparts(dir0)); end
[st, out] = system(sprintf('%s -m venv "%s"', base, dir0));
if st ~= 0 || ~isfile(py)
    msg = sprintf(rcs.tr("Python の環境を作れませんでした:\n%s"), out); return
end
[st, out] = system(sprintf('"%s" -m pip install --upgrade pip pix2tex', py));
if st == 0
    [st, out] = system(sprintf('"%s" -I "%s" --warmup', py, fullfile(rcs.appRoot(), "tools", "math_ocr.py")));   % 重みを落とす
end
ok = st == 0 && hasPix2tex(py);
if ~ok
    msg = sprintf(rcs.tr("部品を入れられませんでした (ネットにつながっているか確かめてください):\n%s"), out);
end
end

function tf = hasPix2tex(py)
% 部品と重みがあるか。import はしない (PyTorch の読み込みに 10 秒以上かかり、画面を開くのが遅くなった)
chk = "import importlib.util as u, os, sys; s = u.find_spec('pix2tex'); " + ...
    "sys.exit(0 if s and u.find_spec('torch') and os.path.isfile(os.path.join(os.path.dirname(s.origin), 'model', 'checkpoints', 'weights.pth')) else 1)";
[st, ~] = system(sprintf('"%s" -I -c "%s"', py, chk));
tf = st == 0;
end

function base = findBase()
% venv を作る元の Python (3.10〜3.12。Windows の ARM の PC では x64 のもの)
base = "";
if ispc
    cands = ["py -3.12", "py -3.11", "py -3.10"];
else
    cands = ["python3.12", "python3.11", "python3.10", "python3"];
end
arm = ispc && startsWith(string(getenv("PROCESSOR_IDENTIFIER")), "ARM");   % x64 の MATLAB からは ARCHITECTURE が AMD64 に見える
for c = cands
    [st, out] = system(c + " -c ""import sys, platform; print(sys.version_info[:2] >= (3, 10) and sys.version_info[:2] <= (3, 12), platform.machine())""");
    if st ~= 0 || ~startsWith(strtrim(string(out)), "True"), continue; end
    if arm && ~contains(string(out), "AMD64"), continue; end   % ARM の Python には部品 (OpenCV など) がそろわない
    base = c; return
end
end
