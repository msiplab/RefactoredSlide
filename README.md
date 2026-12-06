# RefactoredSlide

PDF か beamer の TeX を、**PowerPoint で直せるスライド (.pptx)** にする MATLAB アプリです。

- 版: 1.0.0 (2026-12-06)
- 旧名: ReconstructedSlide (0.15.6 まで。0.16.0 で改名。`rcs.convert` などの名前と `ReconstructedSlideApp` での起動はそのまま使えます)
- 入力: PDF か beamer の `.tex`
- 出力: PowerPoint (`.pptx`)。スライドの大きさは元の紙と同じ

使い方の説明は [MANUAL.md](MANUAL.md) (ユーザーマニュアル) にあります。英語版は [MANUAL-en.md](MANUAL-en.md) (User Manual) です。
初めての方は、チュートリアル「RefactoredSlide 入門」(日英) から。元の TeX は [docs/tutorial/](docs/tutorial/) にあります (PDF・変換した .pptx・読み上げの動画はリポジトリに入れていません。ツールボックスなど配る形に入っているか、TeX から `makeTutorial` で作れます)。

## できること

| 入力 | 背景 | 文字 | 図 | 箇条書き |
|---|---|---|---|---|
| beamer の `.tex` | テーマのデザインそのもの (帯・題の箱・表紙の箱・ロゴ・下の帯) | 題・本文を編集できる文字に (字体・大きさ・色・太字・行の間隔を写す) | tikz の図・画像を、動かせる画像に | PowerPoint の箇条書き。1 つのリストは 1 つの箱 (項目ごとの段落、入れ子は下の段、番号は続けて数える。印の色は beamer の項目の色) |
| PDF | 文字を消したページの絵 (図形・画像はそのまま) | 行・段落にまとめた編集できる文字 | 背景の中 | PowerPoint の箇条書き。行の頭の印 (• ▶ - などの字、beamer の玉などの図形、1. (1) などの番号、玉の中の番号) を見つけて置き換える (図形の印は背景から消す。印の色はそのまま) |

- **段階 (オーバーレイ) はアニメーションに**: 続くページでページ番号が同じもの (beamer の `\pause`・`\item<2->`・`[<+->]`・`\only`・`\uncover` などの段階) は、PowerPoint の 1 枚にまとめます。段階のページを比べて変化を見分け、PowerPoint のアニメーションにします: 後の段階で出る文字 (箇条書きは項目ごと)・図 → クリックの「表示」、途中で消えるもの (`\only`) → 「非表示」、段階で上下に動く文字 → 「軌跡」、薄く見せておく字 (`\setbeamercovered{transparent}`) → 「透明」で薄く出しておき、その段階で濃く。PowerPoint の編集の画面には、最後の段階 (できあがり) の形が見えます。画面の［ページ番号が同じページ … 1 枚にまとめ、クリックのアニメーションにする］(既定はオン) を外すと、今までどおり 1 ページ 1 枚です。
- **数式**: TeX から変換したときは、組版のときに数式の始めと終わりに印を書かせるので、文の中の数式も含めて**数式の範囲を正確に**見つけ、すべて元のとおりの絵にします (数式の前後の文字は、元の位置に置く別の箱になります)。PDF だけのときは、行列・分数・大きな括弧など縦に組んだ数式を字体と並びから見つけて絵にし、文の中の数式は文字のまま (添字は PowerPoint の上付き・下付き) にします。TeX から変換したときは、数式の絵に **IguanaTeX** (PowerPoint のアドイン) の印 (式の TeX) を付けるので、IguanaTeX で選んで［Edit LaTeX display］すれば式を直して組み直せます。式の元は SyncTeX と字の照らし合わせで探し、自分の命令 (`\newcommand`) は tex のフォルダの `.sty` から読み込みます (beamer に頼る `.sty` にしか無い命令を使う式と、元の分からない式は絵だけ)。組版は LuaLaTeX です。
- **元の PDF と照合して配置を直す** (Windows の PowerPoint があるとき。既定はオン): 書き出した .pptx を PowerPoint に描かせ、元の PDF の字の位置と比べて、文字の箱ごとに直します: 箱の位置 (最初の行の左と基準線)、字の間隔 (段落ごと。PowerPoint の字体の幅の違い)、行間と段落の前の空き、折り返し (位置か行の数が元と違う段落は、元の行の終わりで改行します)。5 回描いて直し (字の位置は MATLAB で 1 画素より細かく測ります。OCR で読んだページは字の大きさも合わせます)、最後に残ったずれをログに知らせます。数式の絵・図・背景は元の位置のまま動かしません。数式は PowerPoint の数式にはしません (絵のまま。PDF だけのときの文の中の数式は文字のまま)。AnimatedSlide のチュートリアル (28 枚) で 1 分ほど増えます。
- **数式を見分ける**: PDF だけのときも、字体 (数式の字体か) と字 (ギリシャ文字・数式の記号・斜体の 1 字の変数は数式らしく、和文・3 字以上の英単語は本文らしい) から行の数式らしさを決め、ほぼ数式だけの行 (別行立ての式) と、小さな字が上下に重なる行 (`\tfrac12` などの小さな分数) は元のとおりの絵にします (beamer の既定のように数式も本文の字体で組んだ PDF でも)。本文に混じる式は文字のままです。
- **数式の絵を LaTeX に (pix2tex)**: 元の TeX の分からない数式の絵 (PDF だけのときの数式、TeX の元を見つけられなかった数式) を pix2tex (LaTeX-OCR) で読み、IguanaTeX の印を付けます。式の前に「pix2tex で読んだ式」の注釈が入るので、IguanaTeX で確かめて直してください (読み違いがあります)。この PC の中だけで動きます (式の絵を外に送りません)。初めてのときは画面の［数式 OCR の準備］で入れます (PyTorch を含むので数 GB・数分)。
- **色の付いた枠で分ける**: ページの中の色の付いた枠 (beamer のブロック・色の箱・図) の範囲を Image Processing Toolbox で見つけ、枠をまたいで字を 1 行にしたり、行を段落・リストにつないだりしません (ブロックの中の行と、横の図の説明が同じ高さにあると 1 行につながっていました)。
- **文字の無い PDF は OCR で読む** (Computer Vision Toolbox があるとき。既定はオン): スキャンした資料や、字を図形にして書き出した PDF (Keynote・Illustrator の「アウトライン化」など) のように、ページから文字を取り出せないときは、そのページを OCR で読んで編集できる文字にし、読んだ字を背景の絵から消します (まわりの色で埋める)。読む言葉は 日本語 (英数字も) / 英語。Computer Vision Toolbox Model for Text Detection (アドオン) があれば、先に字の場所を見つけてから場所ごとに読むので、色の帯の上の白抜きの字なども読めます。字体は分からないので既定の字体、字の大きさは字の場所の高さから決めます (多少ずれます)。確かさの低い語と行の頭の印は絵のまま残します (印は PowerPoint の箇条書きに)。読み違いはあるので、PowerPoint で直してください。数式は読み取りません。
- PDF の中に残っている見えない字 (`\pause` などで隠れた字) は、文字にしません。
- **表** (`tabular`) は、TeX から変換したときは **PowerPoint の表**にします (多くの行で同じ位置から始まる字を列の頭とし、マスの字は元の位置に。罫線は元の絵のまま、表は線も塗りも無し)。列の頭が 2 つ見つからない表 (数式の絵ばかりの表など) は、今までどおり列ごとの文字の箱を元の位置に置きます。画面の［表 (tabular) を PowerPoint の表にする］(既定はオン。`Tables=false`) を外すと、列ごとの文字の箱です。
- **文字を囲む枠** (ブロックの題と本文の箱・`\colorbox` の帯・枠の線) は、TeX から変換したときは **PowerPoint の図形**にします (飾りだけの組版の絵から同じ色の四角い塊を見つけ、色と角の丸みを写す。ブロックの題は上だけ、本文は下だけ丸い四角)。影は絵のまま残ります。画面の［文字を囲む枠 … を図形にする］(既定はオン。`Shapes=false`) を外すと、枠は絵のままです。
- ブロック (`block`・`exampleblock`・`alertblock`) の箱は、文字の下の透明な絵にして見た目を保ちます。
- TeX が折り返した行はつなぎ (PowerPoint で直すと折り返し直す)、`\\` などで早く終わった行と、等幅の行 (台本の例・コード) は改行を残します。
- セリフを `s2vnarration.sty` (VoicedSlide・AnimatedSlide と共通) で書いてあれば、**発表者ノート**に入れます。ノートは VoicedSlide・AnimatedSlide の PowerPoint の入力で読み戻せる書き方です (`@` 行 → 日本語 → `@en` → 英語)。配る資料にするときは、画面の［ノートのセリフからポインタの印 … を外し、普通の文にする］(`CleanNotes=true`、既定はオフ) で、ポインタの印 (`[*語]` → 語) と `@` の行を外せます。
- 利用者の tex は書き換えません。`latexmk` の `-usepretex` で `reconstructedslide.sty` を前から読み込ませて、同じ tex を 3 回組版します (ふつう・デザインだけ・飾りだけ)。tex のフォルダに `latexmkrc` があればその設定で、無ければ LuaLaTeX で組版します。

## 入れ方

| だれが | 入れ方 |
|---|---|
| MATLAB を持っている人 (かんたん) | [Releases](https://github.com/msiplab/RefactoredSlide/releases) の `RefactoredSlide-<版>.mltbx` (ツールボックス) をダブルクリックで入れ、`RefactoredSlideApp`。SlideCore は同梱 |
| MATLAB を持っている人 (開発する・最新の main を使う) | このリポジトリと [SlideCore](https://github.com/msiplab/SlideCore) を同じフォルダに並べて置き、`rcsSetup` → `RefactoredSlideApp` (下のコマンド) |
| MATLAB を持っていない人 | 単独アプリは公開していません。MATLAB Compiler を持つ人が `tools/buildApp` で作って渡せます。作り方と、受け取った人の入れ方は [MANUAL.md の 3.2 節](MANUAL.md#32-matlab-を持っていない人) |
| 配る人から受け取った人 | 配る人の共有フォルダにあるツールボックス・フォルダの形・単独アプリを使います |

```bash
git clone https://github.com/msiplab/SlideCore.git
git clone https://github.com/msiplab/RefactoredSlide.git
```

```matlab
cd RefactoredSlide
rcsSetup             % RefactoredSlide と SlideCore をパスに足す (MATLAB を開くたびに 1 回)
RefactoredSlideApp   % 窓を開く
```

どの形でも、Python 3.10 以上 (初めてのときに［Python の準備］) と、TeX を入力にするときは TeX Live (`latexmk`) が要ります。詳しくは [MANUAL.md の 3 章](MANUAL.md#3-入れ方と準備) にあります。

## 使い方

`RefactoredSlideApp` で窓を開きます (ツールボックスで入れたときはそのまま。GitHub から取ったときは、上のとおりそのフォルダで。`RefactoredSlideApp` は `rcsSetup` を自動で呼びます)。

1. 初めてのときは［Python の準備］を押します (python-pptx・pdfplumber・pypdf をこの PC に入れます。ネットにつなぎます。1 分ほど)。
2. ［選ぶ…］で PDF か `.tex` を選びます。出力は同じ名前の `.pptx` になります。
3. ［▶ PowerPoint に書き出す］を押します。進み具合の帯が出ます (［中止］で区切りまで進んで止めます)。AnimatedSlide のチュートリアル (28 枚) の tex で 3〜4 分 (照合を含む)、照合しない PDF なら 30 秒ほどです。
4. ［PowerPoint で開く］で確かめます。［終了］で窓を閉じます。

［PowerPoint で描いて元の PDF と照合し、…直す］(PowerPoint のある Windows では既定でオン) を外すと、照合せずに書き出します (速い)。

画面の右上で言語 (🌐 日本語 / English。選ぶと開き直します。VoicedSlide・AnimatedSlide と共通の設定) と明るさ (OS・MATLAB に合わせる / ライト / ダーク) を選べます。選んだものは次に開いたときも使います。

［使える機能］で、この PC で使える機能 (PowerPoint を書く・TeX から変換・照合・OCR・枠で分ける・数式 OCR など) と、使えないときに要るもの・入れ方の一覧を見られます。［OCR を実際に試す］は小さな絵で OCR と字の場所の検出を試します (単独アプリで動くかを確かめるとき)。

画面を使わずに:

```matlab
r = rcs.convert("lecture.tex");               % lecture.pptx を tex の横に
r = rcs.convert("slides.pdf", Out="x.pptx");
r = rcs.convert("lecture.tex", Overlays=false);  % 段階をまとめず、1 ページ 1 枚
r = rcs.convert("lecture.tex", Fit=false);       % PowerPoint で照合しない (PowerPoint のある Windows の既定は Fit=true)
r = rcs.convert("scan.pdf", OcrModel="english"); % 文字の無いページを英語の OCR で (Ocr=false で読まない)
T = rcs.features()                             % この PC で使える機能の一覧 (Try=true で OCR を実際に試す)
```

## 要るもの

- MATLAB (R2026b で確認)
- 共通の部品 **[SlideCore](https://github.com/msiplab/SlideCore)** (`+slc`。ツールボックスなど配る形には同梱。GitHub から取ったときは隣のフォルダ `../SlideCore`、または環境変数 `SLIDECORE_ROOT`)。0.19.0 以上
- TeX を入力にするとき: TeX Live (`latexmk`) と beamer。LuaLaTeX・pdfLaTeX・XeLaTeX のどれでも変換できます (tex のフォルダの `latexmkrc` の設定に従い、無ければ LuaLaTeX)。ただしセリフを `s2vnarration.sty` で書いた tex は LuaLaTeX で組版します (`s2vnarration.sty` が LuaLaTeX を要るため)
- Python 3.10 以上 (［Python の準備］が専用の環境を作ります。Windows: `%LOCALAPPDATA%\reconstructedslide\python`、ほか: `~/.local/share/reconstructedslide/python`)
- Poppler の `pdfinfo` (枠の見分けと OCR には `pdftoppm`・`pdftotext`、PDF からセリフを取り出すには `pdfdetach` も。どれも TeX Live に入っています)
- 数式 OCR を使うとき: Python 3.10〜3.12 (［数式 OCR の準備］が別の環境を作り、pix2tex と PyTorch を入れます。Windows: `%LOCALAPPDATA%\reconstructedslide\python-math`。Windows の ARM の PC では x64 の Python を使います)
- 枠の見分け: Image Processing Toolbox (無ければ枠で分けません)。OCR: Computer Vision Toolbox

## 限界

- 字体は対応表で PowerPoint の字体に置き換えます (BIZ UDGothic・Arial・Courier New など)。字の幅が違うので、照合しないときは行の折り返しが少しずれることがあります。照合しても、行の中の 1 字ずつの位置 (字の形と幅) は元と同じにはなりません。
- 照合で改行を入れた段落は、PowerPoint で文を直しても折り返し直しません (元の改行の位置のまま)。照合は PowerPoint のある Windows だけです (Linux・macOS では照合せずに書き出します)。同じ高さに並ぶ行 (表の列など) のある箱は、位置だけ直します。
- PDF だけのときは、文の中の数式は文字のままです (添字は上付き・下付き。小さな分数 `\tfrac12` も上付き・下付きの字になります)。表も見分けません。TeX のロゴなどの特別な組み方も、ふつうの文字になります。
- TeX から変換したとき、文の中の数式のある行は、数式の前後で別の箱になります (PowerPoint で文を直しても、続けて流れません)。行をまたぐ数式は文字のままです。
- IguanaTeX の印は、式の元を確かに見つけられたものだけに付けます。何行かにまたがる数式の一部だけが元の式と合うとき (絵に式の外の行も入るとき) は、IguanaTeX で組み直すとその行が消えます。
- beamer の項目の玉の立体感は、PowerPoint の「●」になります (色は同じ)。
- 段階のまとめ: 文字の動きは上下のずれだけを見分けます (箱ごと)。中身が入れ替わる字 (`\only<1>{A}\only<2>{B}`) は別の箱にして「表示」「非表示」で入れ替えます。PDF だけのときは、段階で変わる図形は、変わった所の絵を重ねて出します (TeX のときは図ごとに出す・消す)。
- OCR: 文字の無いページだけを読みます (文字のあるページの中の、図の画像の字は読みません)。図だけのページ (写真やグラフの画像) も文字の無いページなので、図の中のラベルが読めれば文字になります。単独アプリでの OCR はまだ確かめていません。
- MATLAB の `.fig` から PowerPoint のグラフを作る機能は、これから作ります。

## 公式の配布元

- 公式の配布元は、このリポジトリ（<https://github.com/msiplab/RefactoredSlide>）と、その [Releases](https://github.com/msiplab/RefactoredSlide/releases) だけです。ほかの場所で配られているものの中身は、作者は保証しません。
- Releases のツールボックス（`.mltbx`）には、SHA-256 の値をリリースの説明に載せています。受け取ったファイルは、次のコマンドの結果と比べて確かめられます。
  - Windows: `certutil -hashfile RefactoredSlide-<版>.mltbx SHA256`
  - Linux: `sha256sum RefactoredSlide-<版>.mltbx`　macOS: `shasum -a 256 RefactoredSlide-<版>.mltbx`
- リリースのタグには、作者の署名を付けています（`git tag -v v<版>`）。
- ライセンスが許すのは、ソフトウェアの利用・改変・再配布です。作者や研究室（MSIP Lab, Niigata University）の名前を、改変したものの宣伝や保証に使う許可は含みません。改変して配るときは、改変したものであることが分かるようにしてください。
- 作者や研究室を名乗る偽の配布物や、書き換えられた配布物を見つけたら、[Issues](https://github.com/msiplab/RefactoredSlide/issues) で知らせてください。

## ライセンス

コードは MIT ([LICENSE](LICENSE))。研究室のロゴ (`resources/logomsiplab.png`) は MIT の対象外です。
使う Python の部品: python-pptx (MIT)、pdfplumber (MIT。pdfminer.six (MIT)・pypdfium2 (Apache-2.0 / BSD-3) を含む)、pypdf (BSD-3)。どれも同梱せず、［Python の準備］で入れます。数式 OCR: pix2tex (MIT)・PyTorch (BSD-3) ほか。［数式 OCR の準備］で入れます。
