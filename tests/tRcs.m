classdef tRcs < matlab.unittest.TestCase
% TRCS  RefactoredSlide のテスト (runtests("tests"))
%
%   組版 (latexmk・LuaLaTeX) と Python の部品 (rcs.pythonEnv) が要るテストは、無ければ飛ばす。

    properties
        Root
        Work
    end

    methods (TestClassSetup)
        function setup(tc)
            tc.Root = string(fileparts(fileparts(mfilename("fullpath"))));
            addpath(tc.Root);
            rcsSetup(Quiet=true);
        end
    end

    methods (TestMethodSetup)
        function work(tc)
            tc.Work = string(tempname);
            mkdir(tc.Work);
            tc.addTeardown(@() rmdir(tc.Work, "s"));
        end
    end

    methods (Test)
        function docVersion(tc)
            % 版の表記が README・CHANGELOG とそろっている
            v = extractBefore(rcs.version(), " ");
            tc.verifySubstring(fileread(fullfile(tc.Root, "README.md")), char(v));
            tc.verifySubstring(fileread(fullfile(tc.Root, "CHANGELOG.md")), char(v));
        end

        function notesText(tc)
            % セリフと @ 行をノートの文に (@ 行 → 日本語 → @en → 英語)
            S = slc.emptyScript(2);
            S.text(1) = "こんにちは。[*題]を見てください。"; S.textEn(1) = "Hello.";
            extra = table([1; 1], ["asl"; "asl"], [2; 1], ["@expr happy"; "@char msip"], VariableNames=["page", "lang", "order", "text"]);
            n = rcs.notesText(S, extra);
            tc.verifyEqual(string(n("1")), join(["@char msip", "@expr happy", "こんにちは。[*題]を見てください。", "@en", "Hello."], newline));
            tc.verifyFalse(isKey(n, "2"));
            % @ 行が 1 つだけのページに英語もある (talk の 2〜5 枚目。前は L が 1×2 になって vertcat で落ちた。0.16.1)
            extra1 = table(1, "asl", 1, "@cue mark:1 say=""やあ""", VariableNames=["page", "lang", "order", "text"]);
            n1 = rcs.notesText(S, extra1);
            tc.verifyEqual(string(n1("1")), join(["@cue mark:1 say=""やあ""", "こんにちは。[*題]を見てください。", "@en", "Hello."], newline));
        end

        function translationTable(tc)
            % 画面の文 (tr で包んだもの) がすべて英語の表にある
            L = readlines(fullfile(tc.Root, "resources", "i18n_en.csv"), Encoding="UTF-8");
            t = regexp(L(2:end), '^"((?:[^"]|"")*)","((?:[^"]|"")*)"$', "tokens", "once");
            ja = strings(0, 1);
            for i = 1:numel(t), if ~isempty(t{i}), ja(end+1) = replace(string(t{i}{1}), '""', '"'); end, end %#ok<AGROW>
            files = [dir(fullfile(tc.Root, "*.m")); dir(fullfile(tc.Root, "+rcs", "*.m"))];
            for f = files'
                src = readlines(fullfile(f.folder, f.name), Encoding="UTF-8");
                src = join(src(~startsWith(strtrim(src), "%")), newline);     % 注釈の中の例は除く
                m = regexp(src, '(?:tr|rcs\.tr)\("((?:[^"]|"")*)"\)', "tokens");
                for i = 1:numel(m)
                    s = replace(string(m{i}{1}), '""', '"');
                    tc.verifyTrue(any(ja == s), sprintf("%s: 表に無い文: %s", f.name, s));
                end
            end
        end

        function texPassesAndPptx(tc)
            % 見本の beamer を 3 回組版 → 位置の印 → PowerPoint
            tc.assumeTrue(hasLatexmk(), "latexmk がありません");
            src = fullfile(tc.Root, "samples", "minimal", "minimal.tex");
            tex = fullfile(tc.Work, "minimal.tex");
            copyfile(src, tex);
            f = rcs.compilePasses(tex, fullfile(tc.Work, "work"));
            for m = ["record", "design", "deco"], tc.verifyTrue(isfile(f.(m)), m); end
            marks = slc.readText(f.marks);
            for tag = ["S ", "C itemize item|", "T 2 ", "I1 2 ", "I2 2 ", "N1 2 ", "KB 2 ", "KT 2 ", "KE 2 ", "L 1 ", "P 3 "]
                tc.verifySubstring(char(marks), char(tag), "印: " + tag);
            end
            % tex のフォルダにセリフのファイルを残さない
            tc.verifyEmpty(dir(fullfile(tc.Work, "*-rcs-*.s2v")));
            [~, ok] = rcs.pythonEnv();
            tc.assumeTrue(ok, "Python の部品がありません (rcs.pythonEnv(Create=true))");
            r = rcs.convert(tex, Out=fullfile(tc.Work, "minimal.pptx"), Fit=false, MathOcr=false);   % 照合は fitWithPowerPoint で
            tc.verifyTrue(isfile(r.out));
            tc.verifyEqual(numel(r.pages), 5);
            tc.verifyTrue(all([r.pages.texts] > 0));
            tc.verifyEqual(r.pages(3).figures, 1);         % tikz の図
            tc.verifyTrue(r.pages(2).title);
            % 箇条書きは PowerPoint の箇条書き (印の色は beamer の項目の色)、ノートにセリフ
            x = pptxPart(r.out, "ppt/slides/slide2.xml");
            tc.verifySubstring(x, '<a:buChar char="●"/>');
            tc.verifySubstring(x, "<a:buAutoNum");
            % 1 つのリストは 1 つの箱 (項目ごとの段落、入れ子は深さ、番号は続けて数える)
            tc.verifySubstring(x, 'lvl="1"');
            tc.verifySubstring(x, 'startAt="2"');
            b = extractBetween(x, "<p:txBody>", "</p:txBody>");
            tc.assertEqual(nnz(contains(b, "First item")), 1);
            tc.verifyTrue(contains(b(contains(b, "First item")), "Second item") && contains(b(contains(b, "First item")), "A sub item"));
            tc.verifyTrue(contains(b(contains(b, "Numbered one")), "Numbered two"));
            if r.notes > 0
                tc.verifySubstring(pptxPart(r.out, "ppt/notesSlides/notesSlide1.xml"), "This is the title page.");
            end
            verifyOverlay(tc, r);
            % TeX のときは文の中の数式も印 (MB・ME) で見つけて絵に (0.6.0)。別行立ての式と合わせて 2 つ以上
            tc.verifyGreaterThanOrEqual(r.pages(5).math, 2);
            x = pptxPart(r.out, "ppt/slides/slide5.xml");
            tc.verifySubstring(x, "Inline math");
            tc.verifySubstring(x, "in a sentence.");
            tc.verifyFalse(contains(x, 'baseline="-25000"'), "文の中の数式は絵 (文字の下付きにしない)");
            % TeX のときは数式の絵に IguanaTeX の印 (式の元)。SyncTeX が要る
            [st, ~] = system("synctex help");
            if st == 0 || st == 1
                tc.verifyGreaterThanOrEqual(r.pages(5).iguanatex, 2);
                x = pptxPart(r.out, "ppt/slides/slide5.xml");
                tc.verifySubstring(x, "<p:custDataLst>");
                rel = pptxPart(r.out, "ppt/slides/_rels/slide5.xml.rels");
                tg = string(regexp(rel, 'Target="\.\./tags/(tag\d+\.xml)"', "tokens"));
                tc.assertNotEmpty(tg);
                % 印の順は式を置く順で、OS によって違った (Linux では文の中の式が先)。どれかに行列の式
                g = arrayfun(@(t) pptxPart(r.out, "ppt/tags/" + t), tg);
                tc.verifyTrue(all(contains(g, 'name="LATEXADDIN"')));
                tc.verifyTrue(any(contains(g, "bmatrix")), "行列の式の IguanaTeX の印がありません");
            end
        end

        function uplatexAndTextblock(tc)
            % latexmkrc の組版の方式 (uplatex + dvipdfmx。研究室のスライドのテンプレート) のまま組版し、
            % textpos で本文の外に置いた字も文字にする (0.13.1。前は -usepretex が uplatex を latex に戻して止まり、
            % textblock の字は本文の範囲の外なので消えていた)
            tc.assumeTrue(hasLatexmk(), "latexmk がありません");
            [st, ~] = system("uplatex -version"); tc.assumeEqual(st, 0, "uplatex がありません");
            [~, ok] = rcs.pythonEnv();
            tc.assumeTrue(ok, "Python の部品がありません");
            writelines(["$latex = 'uplatex %O -interaction=nonstopmode -kanji=utf8 %S';"; ...
                "$dvipdf = 'dvipdfmx %O -o %D %S';"; "$pdf_mode = 3;"], fullfile(tc.Work, "latexmkrc"));
            tex = fullfile(tc.Work, "upslides.tex");
            writelines(["\documentclass[dvipdfmx,11pt]{beamer}"; "\usepackage{bxdpx-beamer}"; ...
                "\usepackage[absolute,overlay]{textpos}"; "\usetheme{Warsaw}"; "\begin{document}"; ...
                "\begin{frame}{和文の題}"; "\begin{itemize}\item 和文の項目\end{itemize}"; ...
                "\begin{textblock*}{50mm}(4mm,80mm)\tiny Reference ABC 2014\end{textblock*}"; ...
                "\end{frame}"; "\end{document}"], tex);
            r = rcs.convert(tex, Out=fullfile(tc.Work, "up.pptx"), Fit=false, MathOcr=false);
            tc.verifyEqual(numel(r.pages), 1);
            x = pptxPart(r.out, "ppt/slides/slide1.xml");
            tc.verifySubstring(x, "和文の題");
            tc.verifySubstring(x, "Reference ABC 2014");
        end

        function listBesideBlock(tc)
            % 段組みの右の段のブロックの境目で、左の段の番号のリストを切らない (0.14.0。前は境目の高さだけを見て、
            % ブロックと同じ高さの項目が別の箱になり、番号が 1 から数え直された。チュートリアルの「元の PDF と照合する」)。
            % columns[c] の段 (minipage の $\vcenter$) を文の中の数式と見て、段の真ん中の高さの行を消していたのも直した
            tc.assumeTrue(hasLatexmk(), "latexmk がありません");
            [~, ok] = rcs.pythonEnv();
            tc.assumeTrue(ok, "Python の部品がありません");
            tex = fullfile(tc.Work, "columns.tex");
            writelines(["\documentclass{beamer}"; "\usetheme{Warsaw}"; "\begin{document}"; "\begin{frame}{Columns}"; ...
                "\begin{columns}[c]"; "\begin{column}{0.55\textwidth}"; "\begin{enumerate}"; ...
                "\item Step one"; "\item Step two"; "\item Step three"; "\item Step four"; "\end{enumerate}"; ...
                "\end{column}"; "\begin{column}{0.38\textwidth}"; "\begin{block}{Side}Kept in place\end{block}"; ...
                "\begin{tabular}{lc}A & 1\\ Middle row & 2\\ C & 3\end{tabular}"; ...
                "\end{column}"; "\end{columns}"; "\end{frame}"; "\end{document}"], tex);
            r = rcs.convert(tex, Out=fullfile(tc.Work, "columns.pptx"), Fit=false, MathOcr=false);
            b = extractBetween(pptxPart(r.out, "ppt/slides/slide1.xml"), "<p:txBody>", "</p:txBody>");
            one = b(contains(b, "Step one"));
            tc.assertNumElements(one, 1);
            for s = ["Step two", "Step three", "Step four"]
                tc.verifySubstring(one, s, "番号のリストが 1 つの箱になっていません");
            end
            tc.verifySubstring(one, 'startAt="4"');
            x = pptxPart(r.out, "ppt/slides/slide1.xml");
            tc.verifySubstring(x, "Kept in place");                 % 右の段のブロックの字も残る
            tc.verifySubstring(x, "Middle row");                    % 表の真ん中の行も文字 (表を包む $ を数式と見ない)
            tc.verifyEqual(r.pages(1).math, 0, "段組み・表を数式と見ています");
        end

        function cleanNotes(tc)
            % CleanNotes=true: ノートのセリフからポインタの印を外して普通の文に (0.16.0)。既定 (false) は印を残す
            tc.assumeTrue(hasLatexmk(), "latexmk がありません");
            [~, ok] = rcs.pythonEnv();
            tc.assumeTrue(ok, "Python の部品がありません (rcs.pythonEnv(Create=true))");
            src = slc.readText(fullfile(tc.Root, "samples", "minimal", "minimal.tex"));
            src = replace(src, "\narration{Items become PowerPoint bullets.}", ...
                "\narration{Items become [*PowerPoint] bullets[*@here]. [*ビュレット|bullets] stay[*-].}");
            tex = fullfile(tc.Work, "marked.tex");
            fid = fopen(tex, "w", "n", "UTF-8"); fprintf(fid, "%s", src); fclose(fid);
            r = rcs.convert(tex, Out=fullfile(tc.Work, "marked.pptx"), Fit=false, MathOcr=false, Overlays=false, CleanNotes=true);
            n = pptxPart(r.out, "ppt/notesSlides/notesSlide2.xml");
            tc.verifySubstring(n, "Items become PowerPoint bullets. ビュレット stay.");
            tc.verifyFalse(contains(n, "[*"), "ポインタの印が残っています");
        end

        function pdfOnly(tc)
            % PDF だけ: 背景 + 編集できる文字
            tc.assumeTrue(hasLatexmk(), "latexmk がありません");
            [~, ok] = rcs.pythonEnv();
            tc.assumeTrue(ok, "Python の部品がありません");
            tex = fullfile(tc.Work, "minimal.tex");
            copyfile(fullfile(tc.Root, "samples", "minimal", "minimal.tex"), tex);
            pdf = slc.compileTex(tex);
            r = rcs.convert(pdf, Out=fullfile(tc.Work, "frompdf.pptx"), Fit=false, MathOcr=false);
            tc.verifyEqual(numel(r.pages), 5);
            x = pptxPart(r.out, "ppt/slides/slide2.xml");
            tc.verifySubstring(x, "Items and a block");
            % 項目の印は PowerPoint の箇条書き (0.3.0。前は印が背景の絵か文字のまま残り、文字とずれた)
            tc.verifyGreaterThanOrEqual(r.pages(2).items, 5, "印 3 つ + 番号 2 つ");
            tc.verifySubstring(x, "<a:buChar");
            tc.verifySubstring(x, 'startAt="2"');
            tc.verifyFalse(contains(x, "<a:t>1.</a:t>") || contains(x, ">1. Numbered"), "番号の字は箇条書きの番号に置き換える");
            verifyOverlay(tc, r);
            verifyMath(tc, r);
            % まとめないとき: 1 ページ 1 枚、アニメーションなし
            r1 = rcs.convert(pdf, Out=fullfile(tc.Work, "pages.pptx"), Overlays=false, Fit=false, MathOcr=false);
            tc.verifyEqual(numel(r1.pages), 6);
            tc.verifyFalse(contains(pptxPart(r1.out, "ppt/slides/slide4.xml"), "<p:timing"));
        end

        function ocrTextless(tc)
            % 文字の無いページ (スキャン) を OCR で読んで文字に (0.9.0。Computer Vision Toolbox)
            tc.assumeTrue(rcs.hasOcr(), "Computer Vision Toolbox がありません");
            tc.assumeTrue(hasLatexmk(), "latexmk がありません");
            [py, ok] = rcs.pythonEnv();
            tc.assumeTrue(ok, "Python の部品がありません");
            tex = fullfile(tc.Work, "minimal.tex");
            copyfile(fullfile(tc.Root, "samples", "minimal", "minimal.tex"), tex);
            pdf = slc.compileTex(tex);
            scan = fullfile(tc.Work, "scan.pdf");                   % 2 ページ目を絵だけの PDF に (スキャンと同じ)
            code = sprintf("import pypdfium2 as p; d = p.PdfDocument(r'%s'); d[1].render(scale=300/72).to_pil().convert('RGB').save(r'%s', resolution=300)", pdf, scan);
            [st, out] = system(sprintf('"%s" -I -c "%s"', py, code));
            tc.assertEqual(st, 0, out);
            r = rcs.convert(scan, Out=fullfile(tc.Work, "scan.pptx"), Fit=false, OcrModel="english", MathOcr=false);
            tc.verifyEqual(r.pages(1).ocr, 1);
            tc.verifyTrue(any(startsWith(r.msgs, "OCR")), "OCR の知らせ");
            x = lower(pptxPart(r.out, "ppt/slides/slide1.xml"));
            tc.verifySubstring(x, "block");                          % 題・ブロックの字が編集できる文字に
            tc.verifySubstring(x, "item");
            tc.verifyGreaterThan(r.pages(1).texts, 2);
        end

        function mathOcrTags(tc)
            % PDF だけのときの数式の絵を pix2tex で読んで IguanaTeX の印 (0.11.0。数式 OCR の Python があるとき)
            [~, mok] = rcs.mathOcrEnv();
            tc.assumeTrue(mok, "数式 OCR (pix2tex) の Python がありません (rcs.mathOcrEnv(Create=true))");
            tc.assumeTrue(hasLatexmk(), "latexmk がありません");
            tex = fullfile(tc.Work, "minimal.tex");
            copyfile(fullfile(tc.Root, "samples", "minimal", "minimal.tex"), tex);
            pdf = slc.compileTex(tex);
            r = rcs.convert(pdf, Out=fullfile(tc.Work, "math.pptx"), Fit=false, Ocr=false, MathOcr=true);
            rel = pptxPart(r.out, "ppt/slides/_rels/slide5.xml.rels");
            tg = regexp(rel, 'Target="\.\./tags/(tag\d+\.xml)"', "tokens");
            tc.assertNotEmpty(tg, "数式の絵に IguanaTeX の印");
            g = join(string(cellfun(@(t) pptxPart(r.out, "ppt/tags/" + t{1}), tg, UniformOutput=false)), newline);
            tc.verifySubstring(g, 'name="LATEXADDIN"');
            tc.verifySubstring(g, "pix2tex");
            tc.verifyTrue(contains(g, "frac") || contains(g, "matrix"), "式の中身");
        end

        function fitWithPowerPoint(tc)
            % PowerPoint で描いて元の PDF と照合し、文字の箱を直す (0.8.0。Windows の PowerPoint)
            tc.assumeTrue(rcs.hasPowerPoint(), "PowerPoint がありません (Windows だけ)");
            tc.assumeTrue(hasLatexmk(), "latexmk がありません");
            [~, ok] = rcs.pythonEnv();
            tc.assumeTrue(ok, "Python の部品がありません");
            tex = fullfile(tc.Work, "minimal.tex");
            copyfile(fullfile(tc.Root, "samples", "minimal", "minimal.tex"), tex);
            pdf = slc.compileTex(tex);
            r = rcs.convert(pdf, Out=fullfile(tc.Work, "fit.pptx"), Fit=true, MathOcr=false);
            tc.assertNotEmpty(r.fit);
            tc.verifyGreaterThan(r.fit.boxes, 20);
            tc.verifyGreaterThan(r.fit.moved, 0);
            tc.verifyEmpty(r.fit.mismatch, "行の数が元と違う箱");
            tc.verifyEmpty(r.fit.breaks, "折り返しの位置が元と違う箱");
            tc.verifyLessThanOrEqual(r.fit.residual, 1.5, "箱の中の行の基準線のずれ (bp)");
            x = pptxPart(r.out, "ppt/slides/slide2.xml");
            tc.verifySubstring(x, 'name="rcs-fit-');
            tc.verifySubstring(x, "<a:buChar");                     % 箇条書きのまま
            tc.verifySubstring(x, "Items and a block");
            for k = 1:numel(r.pages)                                 % 数式は PowerPoint の数式にしない
                x = pptxPart(r.out, sprintf("ppt/slides/slide%d.xml", k));
                tc.verifyFalse(contains(x, "oMath") || contains(x, "a14:m"), sprintf("%d 枚目に PowerPoint の数式", k));
            end
        end
    end
end

function verifyOverlay(tc, r)
% 見本の 4 枚目 (段階 2 つ = 2 ページ) が 1 枚になり、2 つ目の項目がクリックで出る (0.4.0)
tc.verifyEqual(r.pages(4).pages(:)', [4 5]);
tc.verifyEqual(r.pages(4).steps, 2);
x = pptxPart(r.out, "ppt/slides/slide4.xml");
tc.verifySubstring(x, "<p:timing");
tc.verifySubstring(x, 'presetClass="entr"');
tc.verifySubstring(x, '<p:pRg st="1" end="1"/>');               % 箱の 2 つ目の段落 (0 から数える)
tc.verifyEqual(count(x, "Shown on the next click"), 1, "同じ文字は 1 つの箱に");
tc.verifyFalse(contains(pptxPart(r.out, "ppt/slides/slide2.xml"), "<p:timing"), "段階の無いフレームはアニメーションなし");
end

function verifyMath(tc, r)
% 見本の 5 枚目 (PDF だけ): 行列・分数は絵、文の中の添字は PowerPoint の下付き・上付き (0.5.0)
tc.verifyGreaterThanOrEqual(r.pages(5).math, 1);
x = pptxPart(r.out, "ppt/slides/slide5.xml");
tc.verifySubstring(x, 'baseline="-25000"');                      % x_1
tc.verifySubstring(x, 'baseline="30000"');                       % y^2
tc.verifyFalse(contains(x, "<a:t>1</a:t><a:t>2</a:t>"), "行列の数字は文字にしない");
end

function tf = hasLatexmk()
[st, ~] = system("latexmk -v");
tf = st == 0;
end

function s = pptxPart(pptx, part)
d = string(tempname); unzip(pptx, d); c = onCleanup(@() rmdir(d, "s"));
s = slc.readText(fullfile(d, part));
end
