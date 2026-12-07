# RefactoredSlide

PDF か beamer の TeX を、**PowerPoint で直せるスライド (.pptx)** にする MATLAB アプリです。

- 版: 1.0.0 (2026-12-06)
- 入力: PDF か beamer の `.tex`
- 出力: PowerPoint (`.pptx`)。スライドの大きさは元の紙と同じ
- 旧名: ReconstructedSlide (0.15.6 まで)。`rcs.convert` などの名前と `ReconstructedSlideApp` での起動は、そのまま使えます

## 説明の場所

| 読むもの | 場所 |
|---|---|
| ユーザーマニュアル | [MANUAL.md](MANUAL.md) (日本語)、[MANUAL-en.md](MANUAL-en.md) (English) |
| チュートリアル「RefactoredSlide 入門」(日英) | 元の TeX は [docs/tutorial/](docs/tutorial/)。PDF と変換した .pptx は [Releases](https://github.com/msiplab/RefactoredSlide/releases) とツールボックスの中 |

## できること

| 入力 | 背景 | 文字 | 図 | 箇条書き |
|---|---|---|---|---|
| beamer の `.tex` | テーマのデザインそのもの (帯・題の箱・ロゴなど) | 題・本文を編集できる文字に (字体・大きさ・色を写す) | tikz の図・画像を、動かせる画像に | PowerPoint の箇条書き |
| PDF | 文字を消したページの絵 | 行・段落にまとめた編集できる文字 | 背景の中 | 行の頭の印を見つけて PowerPoint の箇条書きに |

ほかに、次のことをします。くわしくは、マニュアルのそれぞれの章にあります。

- **段階をアニメーションに**: beamer の `\pause` などで同じページ番号が続くページを 1 枚にまとめ、クリックの「表示」「非表示」などのアニメーションにします ([8 章](MANUAL.md#8-段階-オーバーレイ-とアニメーション))。
- **数式は絵に**: 数式は元のとおりの絵にし、IguanaTeX (PowerPoint のアドイン) で直せる印を付けます。PowerPoint の数式にはしません ([9 章](MANUAL.md#9-数式))。
- **数式の絵を LaTeX に**: 元の TeX の分からない数式は、pix2tex で読んで印を付けます。この PC の中だけで動きます ([9.2 節](MANUAL.md#92-iguanatex-で直す))。
- **元の PDF と照合**: PowerPoint で描いた結果を元の PDF と比べ、文字の位置・字の間隔・行間・折り返しを直します。Windows の PowerPoint があるときだけです ([10 章](MANUAL.md#10-元の-pdf-との照合))。
- **表と枠**: TeX から変換したときは、表 (`tabular`) を PowerPoint の表に、文字を囲む枠を PowerPoint の図形にします ([6 章](MANUAL.md#6-tex-beamer-から変換する))。
- **OCR**: 文字を取り出せない PDF (スキャン、字を図形にした PDF) を読んで文字にします ([11 章](MANUAL.md#11-文字の無い-pdf-の-ocr))。
- **発表者ノート**: `s2vnarration.sty` で書いたセリフを発表者ノートに入れます。VoicedSlide・AnimatedSlide で読み戻せます ([12 章](MANUAL.md#12-発表者ノート-セリフ))。
- **署名**: 書き出した .pptx に署名のファイル (.slcsig) を付けられます ([5 章](MANUAL.md#署名を付けるなりすましへの備え))。

利用者の tex は書き換えません。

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

どの形でも、次のものが要ります。詳しくは [MANUAL.md の 3 章](MANUAL.md#3-入れ方と準備) にあります。

- Python 3.10 以上 (初めてのときに［Python の準備］で入れます)
- TeX を入力にするときは TeX Live (`latexmk`)

## 使い方

`RefactoredSlideApp` で窓を開きます。

1. 初めてのときは［Python の準備］を押します (ネットにつなぎます。1 分ほど)。
2. ［選ぶ…］で PDF か `.tex` を選びます。出力は同じ名前の `.pptx` になります。
3. ［▶ PowerPoint に書き出す］を押します。進み具合の帯が出ます。
4. ［PowerPoint で開く］で確かめます。［終了］で窓を閉じます。

かかる時間は、28 枚の tex で 3〜4 分 (照合を含む)、照合しない PDF なら 30 秒ほどです。

画面のほかの操作は次のとおりです。

| 操作 | 場所 |
|---|---|
| 照合せずに速く書き出す | ［PowerPoint で描いて元の PDF と照合し、…直す］の印を外す |
| 言語 (日本語 / English) と明るさ | 画面の右上。VoicedSlide・AnimatedSlide と共通の設定 |
| この PC で使える機能を見る | ［使える機能］ |
| 途中で止める | ［中止］(区切りまで進んで止まります) |

画面の説明は [MANUAL.md の 4 章](MANUAL.md#4-画面の見方) にあります。

画面を使わずに変換するときは、次のように書きます。引数の一覧は [MANUAL.md の 14 章](MANUAL.md#14-画面を使わずに変換する) にあります。

```matlab
r = rcs.convert("lecture.tex");               % lecture.pptx を tex の横に
r = rcs.convert("slides.pdf", Out="x.pptx");
r = rcs.convert("lecture.tex", Overlays=false);  % 段階をまとめず、1 ページ 1 枚
r = rcs.convert("lecture.tex", Fit=false);       % PowerPoint で照合しない (PowerPoint のある Windows の既定は Fit=true)
r = rcs.convert("scan.pdf", OcrModel="english"); % 文字の無いページを英語の OCR で (Ocr=false で読まない)
T = rcs.features()                             % この PC で使える機能の一覧 (Try=true で OCR を実際に試す)
```

## 要るもの

| もの | 何に使うか | 無いとき |
|---|---|---|
| MATLAB (R2026b で確認) | アプリ本体 | — |
| [SlideCore](https://github.com/msiplab/SlideCore) 0.19.0 以上 | 共通の部品 (`+slc`) | 起動できない。ツールボックスには同梱 |
| Python 3.10 以上 | PowerPoint を書く | 変換できない。［Python の準備］で入れる |
| TeX Live (`latexmk`) と beamer | TeX から変換する | PDF からだけ変換できる |
| Poppler (`pdfinfo` など) | PDF を読む・絵にする | TeX Live に入っている |
| PowerPoint (Windows) | 元の PDF との照合 | 照合せずに書き出す |
| Computer Vision Toolbox | 文字の無いページの OCR | そのページは絵のまま |
| Image Processing Toolbox | 色の付いた枠で文を分ける | 枠で分けない |
| Python 3.10〜3.12 (数式 OCR 用) | 数式の絵を pix2tex で読む | 元の TeX の分からない数式は絵だけ |

補足は次のとおりです。全部の一覧は [MANUAL.md の 2 章](MANUAL.md#2-必要なもの) にあります。

- GitHub から取ったときの SlideCore は、隣のフォルダ `../SlideCore` か、環境変数 `SLIDECORE_ROOT` の場所から探します。
- TeX は LuaLaTeX・pdfLaTeX・XeLaTeX のどれでも変換できます。セリフを `s2vnarration.sty` で書いた tex は、LuaLaTeX で組版します。
- Python の環境は、アプリが専用の場所に作ります (Windows: `%LOCALAPPDATA%\reconstructedslide\python`、ほか: `~/.local/share/reconstructedslide/python`)。

## 限界

おもな限界は次のとおりです。全部の一覧は [MANUAL.md の 15 章](MANUAL.md#15-限界) にあります。

- 字体は PowerPoint の字体に置き換えるので、行の中の 1 字ずつの位置は元と同じにはなりません。
- 照合は PowerPoint のある Windows だけです。Linux・macOS では照合せずに書き出します。
- 照合で改行を入れた段落は、PowerPoint で文を直しても折り返し直しません。
- PDF だけのときは、文の中の数式は文字のままです。表も見分けません。
- TeX から変換したとき、文の中の数式のある行は、数式の前後で別の箱になります。
- OCR は文字の無いページだけを読みます。読み違いがあります。単独アプリでの OCR はまだ確かめていません。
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

コードは MIT ([LICENSE](LICENSE)) です。研究室のロゴ (`resources/logomsiplab.png`) は MIT の対象外です。

使う Python の部品は次のとおりです。どれも同梱せず、アプリのボタンで入れます。

| 部品 | ライセンス | 入れるボタン |
|---|---|---|
| python-pptx | MIT | ［Python の準備］ |
| pdfplumber (pdfminer.six・pypdfium2 を含む) | MIT (pdfminer.six は MIT、pypdfium2 は Apache-2.0 / BSD-3) | ［Python の準備］ |
| pypdf | BSD-3 | ［Python の準備］ |
| pix2tex・PyTorch ほか | MIT・BSD-3 | ［数式 OCR の準備］ |
