classdef RefactoredSlideApp < handle
% REFACTOREDSLIDEAPP  PDF / beamer の TeX を、半編集可能な PowerPoint にするアプリ
%
%   RefactoredSlideApp                     % 窓を開く
%   RefactoredSlideApp("lecture.tex")      % 入力を選んだ状態で開く
%
%   入力: PDF か beamer の .tex。出力: PowerPoint (.pptx)。
%   tex は beamer のデザインを背景に引き継ぎ、題・本文は編集できる文字、箇条書きは PowerPoint の箇条書き、
%   図は画像にする。PDF は文字を消したページを背景にし、文字を編集できる文字にする。
%   セリフ (s2vnarration.sty) があれば発表者ノートに入れる。変換の本体は rcs.convert。

    properties (SetAccess = private)
        Fig
    end
    properties (Access = private)
        InEdit
        OutEdit
        PyLabel
        PyButton
        OverlayCheck
        TableCheck
        ShapeCheck
        NotesCheck
        FitCheck
        OcrCheck
        OcrDrop
        MathCheck
        MathButton
        RunButton
        OpenButton
        Log
        Theme
        ThemeDrop
    end

    methods
        function app = RefactoredSlideApp(inFile, opts)
            arguments
                inFile string = ""
                opts.Position = [200 200 760 630]
            end
            rcsSetup(Quiet=true);
            % 画面の言語 (日本語 / 英語。VoicedSlide・AnimatedSlide と共通の設定)
            try %#ok<TRYNC>
                slc.uiLang(string(getpref("VoicedSlide", "uiLang", "ja")));
            end
            app.Fig = uifigure(Name="RefactoredSlide " + rcs.version(), Position=opts.Position, Icon=logoFile());
            mode = themeMode();
            theme(app.Fig, mode);
            app.Theme = app.currentTheme();
            th = app.Theme;
            g = uigridlayout(app.Fig, [12 1], RowHeight={44, "fit", "fit", "fit", "fit", "fit", "fit", "fit", "fit", "fit", 44, "1x"}, Padding=[14 12 14 12], RowSpacing=10);

            % 見出し: VoicedSlide・AnimatedSlide と同じ並び (ロゴ (左端)・題名・版と一言)
            h = uigridlayout(g, [1 5], ColumnWidth={30, "fit", "1x", 120, 200}, Padding=0, ColumnSpacing=8);
            uiimage(h, ImageSource=logoFile(), ScaleMethod="fit", Tooltip=tr("MSIP Lab (新潟大学)"), Tag="logo");
            uilabel(h, Text="RefactoredSlide", FontSize=18, FontWeight="bold", FontColor=th.primary, Tag="primary");
            uilabel(h, Text=rcs.version() + "  ・  " + tr("PDF・TeX を PowerPoint に"), FontSize=11, FontColor=th.muted, Tag="muted");
            % 画面の言語 (選ぶと開き直す)
            lg = uigridlayout(h, [3 1], RowHeight={"1x", 28, "1x"}, Padding=0, RowSpacing=0);
            ld = uidropdown(lg, Items=["🌐 日本語", "🌐 English"], ItemsData=["ja", "en"], Value=slc.uiLang(), ...
                Tooltip=tr("画面の言語 (選ぶと開き直します)"), ValueChangedFcn=@(src, ~) app.onUiLang(src.Value));
            ld.Layout.Row = 2;
            % 画面の明るさ (VoicedSlide・AnimatedSlide と同じ 3 つ。次に開いたときも同じ)
            dg = uigridlayout(h, [3 1], RowHeight={"1x", 28, "1x"}, Padding=0, RowSpacing=0);
            app.ThemeDrop = uidropdown(dg, Items="◐ " + tr(["OS・MATLAB に合わせる", "ライト", "ダーク"]), ...
                ItemsData=["auto", "light", "dark"], Value=mode, Tooltip=tr("画面の明るさ"), ...
                ValueChangedFcn=@(src, ~) app.onTheme(src.Value));
            app.ThemeDrop.Layout.Row = 2;

            % 入力・出力
            io = uigridlayout(g, [2 3], ColumnWidth={110, "1x", 90}, RowHeight={30, 30}, Padding=0);
            uilabel(io, Text=tr("入力 (PDF / TeX)"));
            app.InEdit = uieditfield(io, Value=inFile, ValueChangedFcn=@(~, ~) app.onInput());
            uibutton(io, Text=tr("選ぶ…"), ButtonPushedFcn=@(~, ~) app.onChooseInput());
            uilabel(io, Text=tr("出力 (.pptx)"));
            app.OutEdit = uieditfield(io);
            uibutton(io, Text=tr("選ぶ…"), ButtonPushedFcn=@(~, ~) app.onChooseOutput());

            % Python の準備
            pyg = uigridlayout(g, [1 2], ColumnWidth={"1x", 150}, Padding=0);
            app.PyLabel = uilabel(pyg, Text="", WordWrap="on");
            app.PyButton = uibutton(pyg, Text=tr("Python の準備"), ButtonPushedFcn=@(~, ~) app.onSetupPython());

            uilabel(g, Tag="muted", Text=tr("TeX は beamer のデザインを背景に引き継ぎ、題・本文は編集できる文字、箇条書きは PowerPoint の箇条書き、図は画像にします。セリフ (s2vnarration.sty) は発表者ノートに入れます。"), ...
                WordWrap="on", FontColor=th.muted);
            app.OverlayCheck = uicheckbox(g, Value=true, ...
                Text=tr("ページ番号が同じページ (beamer の \pause などの段階) を 1 枚にまとめ、クリックのアニメーションにする"), ...
                Tooltip=tr("オフにすると、PDF の 1 ページを PowerPoint の 1 枚にします"));
            % 表と枠 (tex のとき)。オフにすると、表は列ごとの文字の箱、枠は飾りの絵のまま (元の見た目に近い)
            tg = uigridlayout(g, [1 2], ColumnWidth={"1x", "1x"}, Padding=0, ColumnSpacing=8);
            app.TableCheck = uicheckbox(tg, Value=true, Text=tr("表 (tabular) を PowerPoint の表にする"), ...
                Tooltip=tr("罫線は元の絵のまま。オフにすると列ごとの文字の箱 (TeX のとき)"));
            app.ShapeCheck = uicheckbox(tg, Value=true, Text=tr("文字を囲む枠 (ブロックの箱・色の帯) を図形にする"), ...
                Tooltip=tr("角の丸みも写します。影は絵のまま。オフにすると枠は絵 (TeX のとき)"));
            app.NotesCheck = uicheckbox(g, Value=false, ...
                Text=tr("ノートのセリフからポインタの印 ([*語]) と @ の行を外し、普通の文にする (配る資料にするとき)"), ...
                Tooltip=tr("オフのままなら、VoicedSlide・AnimatedSlide でノートから読み戻せます"));
            hasPpt = rcs.hasPowerPoint();
            app.FitCheck = uicheckbox(g, Value=hasPpt, Enable=matlab.lang.OnOffSwitchState(hasPpt), ...
                Text=tr("PowerPoint で描いて元の PDF と照合し、文字の位置・字の間隔・行間・折り返しを直す (Windows の PowerPoint。数分かかる)"), ...
                Tooltip=tr("数式の絵・図・背景は元の位置のまま。数式は PowerPoint の数式にしません"));
            if ~hasPpt, app.FitCheck.Tooltip = tr("この PC に PowerPoint がないので使えません"); end
            hasOcr = rcs.hasOcr();
            og = uigridlayout(g, [1 2], ColumnWidth={"1x", 170}, Padding=0, ColumnSpacing=8);
            app.OcrCheck = uicheckbox(og, Value=hasOcr, Enable=matlab.lang.OnOffSwitchState(hasOcr), ...
                Text=tr("PDF の文字の無いページ (スキャン・字を図形にした PDF) は OCR で読んで文字にする"), ...
                Tooltip=tr("Computer Vision Toolbox の OCR。読み違いは PowerPoint で直してください。確かさの低い語は絵のまま"));
            app.OcrDrop = uidropdown(og, Items=tr(["日本語 (英数字も)", "英語"]), ItemsData=["japanese", "english"], ...
                Enable=matlab.lang.OnOffSwitchState(hasOcr), Tooltip=tr("OCR で読む言葉"));
            if ~hasOcr, app.OcrCheck.Tooltip = tr("Computer Vision Toolbox が無いので使えません"); end
            mg = uigridlayout(g, [1 2], ColumnWidth={"1x", 170}, Padding=0, ColumnSpacing=8);
            app.MathCheck = uicheckbox(mg, Value=false, UserData=false, ...
                Text=tr("元の TeX の分からない数式の絵を pix2tex で読み、IguanaTeX の印を付ける (PC の中だけ)"), ...
                Tooltip=tr("PDF だけのときの数式、TeX の元を見つけられなかった数式。読み違いは IguanaTeX で直してください"));
            app.MathButton = uibutton(mg, Text=tr("数式 OCR の準備"), ButtonPushedFcn=@(~, ~) app.onSetupMath(), ...
                Tooltip=tr("pix2tex と PyTorch をこの PC に入れます (ネットにつなぎます。数 GB・数分)"));

            b = uigridlayout(g, [1 7], ColumnWidth={180, 140, "1x", 85, 80, 120, 60}, Padding=0);
            app.RunButton = uibutton(b, Text="▶ " + tr("PowerPoint に書き出す"), FontWeight="bold", ...
                BackgroundColor=th.fill, FontColor=th.onPrimary, Tag="primaryFill", ButtonPushedFcn=@(~, ~) app.onConvert());
            app.OpenButton = uibutton(b, Text=tr("PowerPoint で開く"), Enable="off", ButtonPushedFcn=@(~, ~) app.onOpen());
            fb = uibutton(b, Text=tr("使える機能"), Tooltip=tr("この PC で使える機能と、使えないときに要るものの一覧"), ...
                ButtonPushedFcn=@(~, ~) app.onFeatures());
            fb.Layout.Column = 6;
            ab = uibutton(b, Text=tr("アドオン…"), ButtonPushedFcn=@(~, ~) app.onAddons(), ...
                Tooltip=tr("アドオン (TeX のテーマ・設定の値などをまとめたフォルダ) を足す・外す。VoicedSlide・AnimatedSlide と共通です"));
            ab.Layout.Column = 4;
            sb = uibutton(b, Text=tr("署名…"), ButtonPushedFcn=@(~, ~) slc.signWindow(App="RefactoredSlide", Theme=themeMode()), Tooltip=tr("書き出したファイルに署名を付ける設定と、署名の鍵 (作る・選ぶ・指紋・確かめる)。3 つのアプリで共通です"));
            sb.Layout.Column = 5;
            qb = uibutton(b, Text=tr("終了"), Tooltip=tr("窓を閉じます"), ButtonPushedFcn=@(~, ~) app.delete());
            qb.Layout.Column = 7;

            app.Log = uitextarea(g, Editable="off", Value="");
            slc.guardButtons(app.Fig);
            if strlength(inFile) > 0, app.onInput(); end
            app.applyTheme();
        end

        function delete(app)
            if ~isempty(app.Fig) && isvalid(app.Fig), delete(app.Fig); end
        end
    end

    methods (Access = private)
        function th = currentTheme(app)
            % "auto" のときは MATLAB が決めた明るさ (uifigure の Theme) に合わせる
            mode = "light";
            try %#ok<TRYNC>
                if app.Fig.Theme.BaseColorStyle == "dark", mode = "dark"; end
            end
            th = slc.uiTheme(mode);
        end

        function onTheme(app, v)
            setpref("RefactoredSlide", "theme", char(v));
            theme(app.Fig, v);
            app.applyTheme();
        end

        function onUiLang(app, v)
            % この PC の設定 (VoicedSlide・AnimatedSlide と共通) に書いて、選んだ言語で開き直す (入力の選択はそのまま)
            setpref("VoicedSlide", "uiLang", char(v));
            RefactoredSlideApp(string(app.InEdit.Value), Position=app.Fig.Position);
            delete(app);
        end

        function applyTheme(app)
            th = app.currentTheme();
            app.Theme = th;
            for h = findall(app.Fig, Tag="primary")', h.FontColor = th.primary; end
            for h = findall(app.Fig, Tag="muted")', h.FontColor = th.muted; end
            for h = findall(app.Fig, Tag="primaryFill")', h.BackgroundColor = th.fill; h.FontColor = th.onPrimary; end
            % ロゴは文字が暗いので、ダークのときだけ薄い下地を敷く (ライトはテーマに任せる)
            for h = findall(app.Fig, Tag="logo")'
                if isempty(th.logoBg), h.BackgroundColor = "none"; else, h.BackgroundColor = th.logoBg; end
            end
            app.refreshPython();
            app.refreshMath();
        end

        function refreshMath(app)
            [~, ok] = rcs.mathOcrEnv();
            app.MathCheck.Enable = matlab.lang.OnOffSwitchState(ok);
            if ok
                app.MathButton.Enable = "off";
                if ~app.MathCheck.UserData, app.MathCheck.Value = true; app.MathCheck.UserData = true; end   % はじめは使う
            else
                app.MathCheck.Value = false; app.MathButton.Enable = "on";
            end
        end

        function onSetupMath(app)
            app.say(tr("数式 OCR (pix2tex・PyTorch) を入れています (数 GB・数分かかります)…"));
            [~, ok, msg] = rcs.mathOcrEnv(Create=true);
            if ok, app.say(tr("数式 OCR を入れました。")); else, app.say(msg); end
            app.refreshMath();
        end

        function onAddons(app)
            % アドオンの窓 (SlideCore の slc.addonWindow。登録は VoicedSlide・AnimatedSlide と共通)。
            % アドオンの latex/ は TeX の組版の検索先に入る (組版のたびに探すので、読み直しは要らない)
            slc.addonWindow(App="RefactoredSlide", Theme=themeMode(), OnChange=@() app.say(tr("アドオンが変わりました。次の TeX の組版から使います。")));
        end

        function onFeatures(app)
            % この PC で使える機能の一覧 (rcs.features) を別の窓に。配色は VoicedSlide のヘルプの表と同じ
            % (使える行 = 寒色・使えない行 = 暖色の薄い塗り、状態の列は太字)。［OCR を実際に試す］で単独アプリでも動くかを確かめる
            f = uifigure(Name=tr("使える機能") + " - RefactoredSlide", Position=[app.Fig.Position(1:2) + [40 40], 1120, 520], Icon=logoFile());
            theme(f, themeMode());
            g = uigridlayout(f, [4 1], RowHeight={64, "fit", "1x", 30});
            head = uigridlayout(g, [1 2], ColumnWidth={"1x", 64}, Padding=[12 4 8 4], Tag="helpHead");
            uilabel(head, FontSize=18, FontWeight="bold", Tag="helpTitle", Text="RefactoredSlide " + rcs.version() + newline + tr("この PC で使える機能"));
            uiimage(head, ImageSource=logoFile(), ScaleMethod="fit", Tag="logo");
            key = uigridlayout(g, [1 3], ColumnWidth={110, 110, "1x"}, Padding=0);
            uilabel(key, Text=tr(" ✓ 使える"), Tag="helpOk", HorizontalAlignment="center");
            uilabel(key, Text=tr(" ✗ 使えない"), Tag="helpNg", HorizontalAlignment="center");
            count = uilabel(key, Text="", Tag="muted");
            t = uitable(g, RowName={}, Tag="helpTable", ColumnName=tr(["機能", "状態", "要るもの・入れ方", "見つけたもの"]), ...
                ColumnWidth={250, 56, "auto", 240});
            row = uigridlayout(g, [1 3], ColumnWidth={170, "1x", 100}, Padding=0);
            uibutton(row, Text=tr("OCR を実際に試す"), Tag="primaryButton", ...
                Tooltip=tr("小さな絵で OCR と字の場所の検出を試します (初めは数十秒)"), ButtonPushedFcn=@(~, ~) fill(true));
            uilabel(row, Text="");
            uibutton(row, Text=tr("閉じる"), ButtonPushedFcn=@(~, ~) delete(f));
            f.ThemeChangedFcn = @(~, ~) style();
            fill(false);
            slc.guardButtons(f);

            function fill(tryOcr)
                T = rcs.features(Try=tryOcr);
                if ~isvalid(f), return; end
                mark = repmat("✗", height(T), 1); mark(T.Ok) = "✓";
                t.Data = table(T.Feature, mark, T.Needs, T.Detail);
                t.UserData = T.Ok;
                count.Text = sprintf(tr("使える %d / %d 項目"), nnz(T.Ok), height(T));
                style();
            end

            function style()
                % 帯と見出しは基調色、表の行は使える (寒色) / 使えない (暖色) の薄い塗り (VoicedSlide の styleHelp と同じ)
                th = slc.uiTheme(f.Theme.BaseColorStyle);
                set(findall(f, Tag="helpHead"), BackgroundColor=th.primaryPale);
                set(findall(f, Tag="helpTitle"), FontColor=th.primary);
                set(findall(f, Tag="helpOk"), BackgroundColor=th.okFill, FontColor=th.okText);
                set(findall(f, Tag="helpNg"), BackgroundColor=th.ngFill, FontColor=th.ngText);
                set(findall(f, Tag="muted"), FontColor=th.muted);
                set(findall(f, Tag="primaryButton"), BackgroundColor=th.primaryPale, FontColor=th.primary);
                for h = findall(f, Tag="logo")'
                    if isempty(th.logoBg), h.BackgroundColor = "none"; else, h.BackgroundColor = th.logoBg; end
                end
                removeStyle(t);
                ok = logical(t.UserData);
                if isempty(ok), return; end
                if any(ok), addStyle(t, uistyle(BackgroundColor=th.okFill), "row", find(ok)); end
                if any(~ok), addStyle(t, uistyle(BackgroundColor=th.ngFill), "row", find(~ok)); end
                if any(ok), addStyle(t, uistyle(FontColor=th.okText, FontWeight="bold"), "cell", [find(ok), repmat(2, nnz(ok), 1)]); end
                if any(~ok), addStyle(t, uistyle(FontColor=th.ngText, FontWeight="bold"), "cell", [find(~ok), repmat(2, nnz(~ok), 1)]); end
            end
        end

        function onChooseInput(app)
            [f, p] = uigetfile({'*.tex;*.pdf', tr("TeX・PDF (*.tex, *.pdf)")}, tr("入力を選ぶ"));
            figure(app.Fig);
            if isequal(f, 0), return; end
            app.InEdit.Value = string(fullfile(p, f));
            app.onInput();
        end

        function onInput(app)
            in = string(app.InEdit.Value);
            if strlength(in) == 0, return; end
            [p, n] = fileparts(in);
            app.OutEdit.Value = string(fullfile(p, n + ".pptx"));
            app.OpenButton.Enable = matlab.lang.OnOffSwitchState(isfile(app.OutEdit.Value));
        end

        function onChooseOutput(app)
            [f, p] = uiputfile({'*.pptx', "PowerPoint (*.pptx)"}, tr("保存先を選ぶ"), app.OutEdit.Value);
            figure(app.Fig);
            if isequal(f, 0), return; end
            app.OutEdit.Value = string(fullfile(p, f));
        end

        function refreshPython(app)
            [py, ok] = rcs.pythonEnv();
            if ok
                app.PyLabel.Text = tr("Python の部品: 準備できています") + " (" + py + ")";
                app.PyLabel.FontColor = app.Theme.okText;
                app.PyButton.Enable = "off";
            else
                app.PyLabel.Text = tr("Python の部品 (python-pptx・pdfplumber) がまだありません。［Python の準備］で入れます (ネットにつなぎます。数分)。");
                app.PyLabel.FontColor = app.Theme.ngText;
                app.PyButton.Enable = "on";
            end
        end

        function onSetupPython(app)
            app.say(tr("Python の部品を入れています (数分かかります)…"));
            [~, ok, msg] = rcs.pythonEnv(Create=true);
            if ok, app.say(tr("Python の部品を入れました。")); else, app.say(msg); end
            app.refreshPython();
        end

        function onConvert(app)
            in = string(app.InEdit.Value); out = string(app.OutEdit.Value);
            if strlength(in) == 0 || ~isfile(in)
                uialert(app.Fig, tr("入力の PDF か TeX を選んでください。"), "RefactoredSlide"); return
            end
            t = tic;
            % 進み具合の帯 (［中止］は区切り (ページ・照合の回) で止める。組版の 3 回は終わるまで待つ)
            d = uiprogressdlg(app.Fig, Title=tr("PowerPoint に書き出しています"), Message=tr("準備しています…"), ...
                Cancelable="on", CancelText=tr("中止"), Value=0);
            c = onCleanup(@() delete(d));
            try
                r = rcs.convert(in, Out=out, Overlays=app.OverlayCheck.Value, Tables=app.TableCheck.Value, Shapes=app.ShapeCheck.Value, CleanNotes=app.NotesCheck.Value, Fit=app.FitCheck.Value, ...
                    Ocr=app.OcrCheck.Value, OcrModel=app.OcrDrop.Value, MathOcr=app.MathCheck.Value, Progress=@(m) app.say(m), ...
                    Bar=@(f, m) showBar(d, f, m, t), Cancel=@() isvalid(d) && d.CancelRequested);
                for m = r.msgs(:)', app.say(m); end
                app.say(sprintf(tr("%d 枚、ノート %d 枚 (%.0f 秒)"), numel(r.pages), r.notes, toc(t)));
                [~, smsgs] = slc.signOutputs(string(out), App="RefactoredSlide " + extractBefore(rcs.version() + " ", " "), Parent=app.Fig);   % 設定で入れてあるときだけ
                for m = smsgs(:)', app.say(m); end
                app.OpenButton.Enable = "on";
            catch e
                if e.identifier == "rcs:cancelled"
                    app.say(tr("中止しました。") + " " + tr("照合の途中で止めたときは、.pptx はその前の回のままです。"));
                    app.OpenButton.Enable = matlab.lang.OnOffSwitchState(isfile(out));
                    return
                end
                app.say(tr("できませんでした: ") + e.message);
                delete(d);
                uialert(app.Fig, e.message, "RefactoredSlide");
            end
        end

        function onOpen(app)
            out = string(app.OutEdit.Value);
            if ~isfile(out), return; end
            if ispc
                winopen(out);
            elseif ismac
                system(sprintf('open "%s" &', out));
            else
                system(sprintf('xdg-open "%s" &', out));
            end
        end

        function say(app, m)
            if isempty(app.Log) || ~isvalid(app.Log), return; end
            app.Log.Value = [string(app.Log.Value); string(datetime("now", Format="HH:mm:ss")) + "  " + string(m)];
            scroll(app.Log, "bottom");
            drawnow limitrate
        end
    end
end

function s = tr(s)
s = rcs.tr(s);
end

function showBar(d, f, m, t)
% 進み具合の帯を進める (経った時間も添える)。中止を頼まれた後は「中止しています」
if ~isvalid(d), return; end
d.Indeterminate = matlab.lang.OnOffSwitchState(isnan(f));     % 割合の分からない間 (組版) は流れる帯
if ~isnan(f), d.Value = f; end
if d.CancelRequested
    d.Message = tr("中止しています (区切りまで待ちます)…");
else
    d.Message = m + newline + sprintf(tr("%.0f 秒"), toc(t));
end
drawnow limitrate
end

function m = themeMode()
% 前に選んだ画面の明るさ (無ければ OS・MATLAB に合わせる)
m = "auto";
try %#ok<TRYNC>
    v = string(getpref("RefactoredSlide", "theme", getpref("ReconstructedSlide", "theme", "auto")));   % 改名前 (0.15 まで) の設定も読む
    if ismember(v, ["auto", "light", "dark"]), m = v; end
end
end

function f = logoFile()
f = fullfile(rcs.appRoot(), "resources", "logomsiplab.png");
end
