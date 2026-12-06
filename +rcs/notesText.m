function notes = notesText(S, extra)
% NOTESTEXT  セリフ (slc.parseNarration・slc.readPdfNarration の S と extra) を、ページごとの発表者ノートの文に
%
%   notes = rcs.notesText(S, extra)    % notes: ページ番号の文字列 → 文 の構造体にできる containers.Map
%
%   書き方は VoicedSlide・AnimatedSlide の PowerPoint の入力 (slc.readPptxNotes) で読み戻せる形:
%     @ 行 (AnimatedSlide の @char など。ja / en 以外の言語の行) → 日本語のセリフ → @en → 英語のセリフ

notes = containers.Map("KeyType", "char", "ValueType", "char");
n = height(S);
for k = 1:n
    L = strings(0, 1);
    if ~isempty(extra)
        e = extra(extra.page == k, :);
        e = sortrows(e, "order");
        L = [L; reshape(string(e.text(startsWith(e.text, "@"))), [], 1)]; %#ok<AGROW>
    end
    ja = string(S.text(k)); en = "";
    if ismember("textEn", S.Properties.VariableNames), en = string(S.textEn(k)); end
    if strlength(ja) > 0, L(end+1, 1) = ja; end %#ok<AGROW>   % 縦に足す (1×1 に L(end+1) と足すと横に伸び、次の英語の縦の連結で落ちていた。0.16.1)
    if strlength(en) > 0, L = [L; "@en"; en]; end %#ok<AGROW>
    if ~isempty(L), notes(char(string(k))) = char(join(L, newline)); end
end
end
