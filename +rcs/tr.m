function s = tr(s)
% TR  画面の文を画面の言語 (slc.uiLang) に訳す (日本語 / 英語。VoicedSlide・AnimatedSlide と同じ仕組み)
%
%   s = rcs.tr("日本語の文")   % 英語のときは resources/i18n_en.csv の英語。無ければ SlideCore の表 (slc.tr)、それも無ければ日本語のまま
%   日本語の文がそのまま鍵 (コードの文と表の ja の列が 1 字も違わないこと)。sprintf の書式は訳してから数を入れる。

persistent map
if slc.uiLang() == "ja", return; end
if isempty(map)
    map = containers.Map("KeyType", "char", "ValueType", "any");
    f = fullfile(rcs.appRoot(), "resources", "i18n_en.csv");
    if isfile(f)
        L = readlines(f, Encoding="UTF-8");        % fileread・readtable は 4 バイトの文字 (絵文字) を壊す
        t = regexp(L(2:end), '^"((?:[^"]|"")*)","((?:[^"]|"")*)"$', "tokens", "once");
        for i = 1:numel(t)
            if isempty(t{i}), continue; end
            ja = replace(string(t{i}{1}), '""', '"'); en = replace(string(t{i}{2}), '""', '"');
            if strlength(en) > 0, map(char(ja)) = en; end
        end
    end
end
if isstring(s) && ~isscalar(s), s = arrayfun(@rcs.tr, s); return; end
if isKey(map, char(s))
    e = map(char(s));
    if ischar(s), s = char(e); else, s = e; end
else
    s = slc.tr(s);                                % 共通の部品の文 (SlideCore の表)
end
end
