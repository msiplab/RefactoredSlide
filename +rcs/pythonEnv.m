function [py, ok, msg] = pythonEnv(opts)
% PYTHONENV  PowerPoint を書く Python (python-pptx・pdfplumber) の場所を返す。Create=true なら作る
%
%   [py, ok] = rcs.pythonEnv()                  % 作ってあるかを見るだけ
%   [py, ok, msg] = rcs.pythonEnv(Create=true)  % 無ければ venv を作り、部品を入れる (ネットにつなぐ。数分)
%
%   置き場所は同期されないこの PC のフォルダ (Windows: %LOCALAPPDATA%\reconstructedslide\python、
%   ほか: ~/.local/share/reconstructedslide/python)。環境変数 RECONSTRUCTEDSLIDE_PYTHON で、使う python を直接指定できる。
%   入れる部品: python-pptx (MIT)、pdfplumber (MIT。pdfminer.six・pypdfium2 も一緒に入る)、pypdf (BSD-3)。

arguments
    opts.Create (1,1) logical = false
end
msg = "";
env = string(getenv("RECONSTRUCTEDSLIDE_PYTHON"));
if strlength(env) > 0
    py = env; ok = isfile(py) && hasPackages(py); return
end
if ispc
    dir0 = fullfile(string(getenv("LOCALAPPDATA")), "reconstructedslide", "python");
    py = fullfile(dir0, "Scripts", "python.exe");
else
    dir0 = fullfile(string(getenv("HOME")), ".local", "share", "reconstructedslide", "python");
    py = fullfile(dir0, "bin", "python");
end
ok = isfile(py) && hasPackages(py);
if ok || ~opts.Create, return; end

% 作る: この PC の Python 3 で venv → pip install
base = findBase();
if base == ""
    msg = rcs.tr("Python 3 が見つかりません。python.org の Python 3 (3.10 以上) を入れてから、もう一度押してください。");
    return
end
if ~isfolder(fileparts(dir0)), mkdir(fileparts(dir0)); end
[st, out] = system(sprintf('%s -m venv "%s"', base, dir0));
if st ~= 0 || ~isfile(py)
    msg = sprintf(rcs.tr("Python の環境を作れませんでした:\n%s"), out); return
end
[st, out] = system(sprintf('"%s" -m pip install --upgrade pip python-pptx pdfplumber pypdf', py));
ok = st == 0 && hasPackages(py);
if ~ok
    msg = sprintf(rcs.tr("部品を入れられませんでした (ネットにつながっているか確かめてください):\n%s"), out);
end
end

function tf = hasPackages(py)
[st, ~] = system(sprintf('"%s" -I -c "import pptx, pdfplumber, pypdfium2, pypdf"', py));
tf = st == 0;
end

function base = findBase()
% venv を作る元の Python 3
base = "";
if ispc
    cands = ["py -3", "python", "python3"];
else
    cands = ["python3", "python"];
end
for c = cands
    [st, out] = system(c + " -c ""import sys; print(sys.version_info[:2] >= (3, 10))""");
    if st == 0 && contains(out, "True"), base = c; return; end
end
end
