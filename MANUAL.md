# RefactoredSlide ユーザーマニュアル

対応するアプリのバージョン：1.0.0（2026-12-06）。旧名 ReconstructedSlide（0.15.6 まで）

RefactoredSlide は、PDF のスライドや beamer の TeX を、**PowerPoint で直せるスライド (.pptx)** にする MATLAB のアプリです。背景・図・数式は元の見た目のまま絵にし、題・本文・箇条書きは PowerPoint で編集できる文字にします。

この文書は、アプリの使い方を順に説明します。同じ内容の PDF 版が `refactoredslide-manual.pdf`（ツールボックスなど配る形では一番上のフォルダ。GitHub から取ったときは、`docs/manual/refactoredslide-manual.tex` を `latexmk` で組版して作ります）です。英語版は `MANUAL-en.md`・`refactoredslide-manual-en.pdf` です。短い紹介は `README.md`、変更の履歴は `CHANGELOG.md` です。姉妹のアプリ VoicedSlide（ナレーション付きの動画を作る）・AnimatedSlide（キャラクターと一緒に発表する）と、共通の部品 SlideCore を使います。開発には MATLAB Agentic Toolkit と Claude Code を利用しました。

**初めての方へ — チュートリアル**: 使い方を 22 枚のスライドにまとめた「RefactoredSlide 入門」があります。研究室のスライドのテンプレートと同じ見た目で TeX で書き、その TeX をこのアプリで変換した PowerPoint のファイルも並べて配っています（ツールボックスなど配る形の一番上の `refactoredslide-tutorial.pdf`・`.pptx`、読み上げの動画 `RefactoredSlide入門.mp4`。英語版は `-en`・`Introduction to RefactoredSlide.mp4`。配る人が作ったときだけ入っています）。元の TeX は `docs/tutorial/` にあり、アプリで選んで変換を試せます（GitHub のリポジトリにあるのは、この TeX だけです）。

## 目次

1. [できること](#1-できること)
2. [必要なもの](#2-必要なもの)
3. [入れ方と準備](#3-入れ方と準備)
4. [画面の見方](#4-画面の見方)
5. [基本の流れ](#5-基本の流れ)
6. [TeX (beamer) から変換する](#6-tex-beamer-から変換する)
7. [PDF から変換する](#7-pdf-から変換する)
8. [段階 (オーバーレイ) とアニメーション](#8-段階-オーバーレイ-とアニメーション)
9. [数式](#9-数式)
10. [元の PDF との照合](#10-元の-pdf-との照合)
11. [文字の無い PDF の OCR](#11-文字の無い-pdf-の-ocr)
12. [発表者ノート (セリフ)](#12-発表者ノート-セリフ)
13. [使える機能の一覧](#13-使える機能の一覧)
14. [画面を使わずに変換する](#14-画面を使わずに変換する)
15. [限界](#15-限界)
16. [困ったときは](#16-困ったときは)
17. [プライバシーとライセンス](#17-プライバシーとライセンス)

---

## 1. できること

| 入力 | 背景 | 文字 | 図 | 箇条書き |
|---|---|---|---|---|
| beamer の `.tex` | テーマのデザインそのもの（帯・題の箱・表紙の箱・ロゴ・下の帯） | 題・本文を編集できる文字に（字体・大きさ・色・太字・行の間隔を写す） | tikz の図・画像を、動かせる画像に | PowerPoint の箇条書き（印の色は beamer の項目の色） |
| PDF | 文字を消したページの絵（図形・画像はそのまま） | 行・段落にまとめた編集できる文字 | 背景の中 | 行の頭の印（• ▶ - 1. (1) や beamer の玉）を見つけて PowerPoint の箇条書きに |

ほかに、次のことをします。

- **段階をアニメーションに**: beamer の `\pause` などで同じページ番号が続くページを 1 枚にまとめ、クリックの「表示」「非表示」などのアニメーションにします（[8 章](#8-段階-オーバーレイ-とアニメーション)）。
- **数式は絵に**: 数式は元のとおりの絵にし、IguanaTeX（PowerPoint のアドイン）で直せる印を付けます。PowerPoint の数式にはしません（[9 章](#9-数式)）。
- **元の PDF と照合**: PowerPoint で描いた結果を元の PDF と比べ、文字の位置・字の間隔・行間・折り返しを直します（Windows の PowerPoint があるとき。[10 章](#10-元の-pdf-との照合)）。
- **OCR**: 文字を取り出せない PDF（スキャン、字を図形にした PDF）を読んで文字にします（[11 章](#11-文字の無い-pdf-の-ocr)）。
- **発表者ノート**: `s2vnarration.sty` で書いたセリフを発表者ノートに入れます（[12 章](#12-発表者ノート-セリフ)）。

スライドの大きさは元の紙と同じです。利用者の tex は書き換えません。

## 2. 必要なもの

| もの | 何に使うか | 無いとき |
|---|---|---|
| MATLAB（R2026b で確認） | アプリ本体 | 単独アプリは公開していません（3.2 節） |
| 共通の部品 SlideCore（0.19.0 以上） | tex の組版・セリフ・画面の言語と配色 | 起動できない。ツールボックスには同梱（3.1 節） |
| Python 3.10 以上 | PowerPoint を書く（python-pptx・pdfplumber・pypdf） | 変換できない。［Python の準備］で入れる |
| Poppler（`pdfinfo`・`pdftoppm`・`pdftotext`・`pdfdetach`） | PDF を読む・絵にする | TeX Live に入っているので、TeX Live があれば足りる |
| TeX Live（`latexmk`・LuaLaTeX）と beamer | TeX から変換する | PDF からだけ変換できる |
| PowerPoint（Windows） | 元の PDF との照合 | 照合せずに書き出す |
| Computer Vision Toolbox | 文字の無いページの OCR | そのページは絵のまま |
| Computer Vision Toolbox Model for Text Detection（アドオン） | OCR の前に字の場所を見つける | ページ全体を読む（色の帯の上の白抜きの字などが読みにくい） |
| Image Processing Toolbox | 色の付いた枠で文を分ける | 枠で分けない |
| Python 3.10〜3.12（数式 OCR 用） | 数式の絵を pix2tex で読む | 元の TeX の分からない数式は絵だけ |

この PC で何が使えるかは、画面の［使える機能］で確かめられます（[13 章](#13-使える機能の一覧)）。

## 3. 入れ方と準備

### 3.1 MATLAB を持っている人

入れ方は 2 つあります。

**A. ツールボックス（かんたん）**

1. <https://github.com/msiplab/RefactoredSlide/releases> から `RefactoredSlide-<版>.mltbx` を落とします。
2. ダブルクリックして入れます。共通の部品 SlideCore も同梱なので、ほかに入れるものはありません。
3. MATLAB のコマンド ウィンドウで `RefactoredSlideApp` と打ちます。

新しい版にするときは、新しい `.mltbx` をダブルクリックします（前の版と置き換わります）。外すときは、MATLAB の［アドオン］→［アドオンの管理］です。

**B. GitHub から取ってくる（開発する人・最新の main を使う人）**

アプリと SlideCore を、同じフォルダの中に並べて置きます。

```bash
git clone https://github.com/msiplab/SlideCore.git
git clone https://github.com/msiplab/RefactoredSlide.git
```

git を使わないときは、GitHub の［Code］→［Download ZIP］で 2 つとも落として展開し、フォルダの名前を `SlideCore`・`RefactoredSlide` に直します（終わりの `-main` を取ります）。

MATLAB で次のように打ちます。

```matlab
cd RefactoredSlide
rcsSetup              % RefactoredSlide と SlideCore をパスに足す (MATLAB を開くたびに 1 回)
RefactoredSlideApp    % 窓を開く
```

`RefactoredSlideApp` も `rcsSetup` を自動で呼ぶので、このフォルダで `RefactoredSlideApp` と打つだけでも始められます。`rcsSetup` は SlideCore を次の順に探します: このフォルダの中の `SlideCore`（配る形に同梱のもの）→ 隣のフォルダ `../SlideCore` → 環境変数 `SLIDECORE_ROOT` の場所。SlideCore は 0.19.0 以上が要ります（古いときはエラーで知らせます）。新しくするときは、2 つのフォルダでそれぞれ `git pull` します。

### 3.2 MATLAB を持っていない人

単独アプリ（無料の MATLAB Runtime で動く形）は公開していません。MATLAB Compiler を持っている人が自分で作り、同じ研究室や学科などの MATLAB を持っていない人に渡して使います。配る人が共有フォルダに置いているときは、3.3 節も見てください。

**単独アプリを自分で作る**

要るものは次の 3 つです。

- MATLAB と MATLAB Compiler（無いと `buildApp` はエラーで止まります）。OCR などを単独アプリでも使うなら、その Toolbox（[2 章](#2-必要なもの)）も入れておきます。
- このリポジトリと SlideCore を並べて置いたもの（3.1 節の B）。
- 作りたい OS の PC。MATLAB Compiler は、動かしている OS の分しか作れません（Windows 版は Windows で、Linux 版は Linux で作ります）。

```matlab
cd RefactoredSlide
addpath tools
buildApp                         % dist/app-win64/ (Linux は dist/app-glnxa64/) に作る。数分かかる
buildApp("", Installer=false)    % 同じ場所に実行ファイルだけ作る (試すとき。速い)
```

| できるもの | 中身 |
|---|---|
| `installer/` | インストーラー `RefactoredSlideInstaller`。受け取った人はこれで入れます（無料の MATLAB Runtime をネットから落とす形） |
| `app/` | 実行ファイル `RefactoredSlide.exe`（Linux は `RefactoredSlide` と `run_RefactoredSlide.sh`） |
| 横に置くファイル | `はじめに.txt`、`samples/`（beamer の見本）、`README.md`・`MANUAL.md`・`MANUAL-en.md`、`docs/`（マニュアルの画面写真とチュートリアルの TeX）、`LICENSE` |

- アプリの中には、SlideCore と、このアプリと SlideCore の `LICENSE` が入っています。
- マニュアルとチュートリアルの PDF は git に入れていないので、先に組版してあるときだけ横に入ります（`docs/manual` と `docs/tutorial` で `latexmk`）。チュートリアルの `.pptx` と動画も、作ってあるときだけ入ります。
- `はじめに.txt` に書く共有フォルダの名前とリンクは、アドオンの `settings.json`（`toolsFolder`・`shareLink`。SlideCore の `ADDONS.md`）から取ります。アドオンが無ければ、仮の名前 `slidetools` と「場所は配った人に聞いてください」になります。
- 渡すときは、作るのに使った MATLAB のライセンスの条件に従ってください（教育用などのライセンスには、使い道や渡せる相手に決まりがあるものがあります）。アプリそのものには、このアプリのライセンス（MIT。[17 章](#17-プライバシーとライセンス)）が当てはまります。Python や TeX Live などの外部のツールは同梱していません。

**単独アプリを使う（受け取った人）**

1. 出力のフォルダ（`app-win64` など）をまるごと受け取ります。
2. `installer/` の `RefactoredSlideInstaller` を実行します。ネットにつながっている必要があります。無料の MATLAB Runtime（数 GB）を落とすので、初めて入れるときは時間がかかります。Windows では、コード署名の無いアプリの警告が出ることがあります。［詳細情報］→［実行］で進めます。「この不明な発行元からのアプリがデバイスに変更を加えることを許可しますか?」（ユーザー アカウント制御）が出たら、［はい］を押します。
3. Windows では、スタート メニューの RefactoredSlide から始めます。MATLAB Runtime が立ち上がるまで、起動には少し時間がかかります（Windows では起動画面が出ます）。

- 作ったときと同じリリースの MATLAB Runtime がすでにある PC では、`app/` の実行ファイルをそのまま実行できます。Linux は `./run_RefactoredSlide.sh <MATLAB Runtime のフォルダ>` です。
- `RefactoredSlide.exe lecture.tex` のように PDF か TeX のファイルを付けると、それを選んだ状態で開きます。
- 外部のツールは、MATLAB 版と同じくその PC に入れます。Python 3.10 以上（初めてのときに［Python の準備］）、TeX から変換するなら TeX Live、照合するなら PowerPoint（Windows）です。
- できないこと: MATLAB のコマンドからの変換（[14 章](#14-画面を使わずに変換する)）は MATLAB 版だけです。Text Detection のアドオンは、入っていても動かないことがあります（[13 章](#13-使える機能の一覧) の［OCR を実際に試す］で確かめます）。
- 新しい版にするときは、新しい版のインストーラーを実行します。

### 3.3 配る人が共有フォルダを用意している場合

配る人（研究室など）が、MATLAB Drive の共有フォルダに次の形を置いていることがあります。公開の共有フォルダはありません。場所は配った人に聞いてください。

| 形 | 向いている人 | 入れ方 |
|---|---|---|
| 共有フォルダ `refactoredslide`（MATLAB Drive） | MATLAB を持っている人 | 自分の MATLAB Drive にコピーし、そのフォルダで `rcsSetup` → `RefactoredSlideApp` |
| ツールボックス `RefactoredSlide-<版>.mltbx` | MATLAB を持っている人 | ダブルクリックで入れ、`RefactoredSlideApp`（A と同じ） |
| 単独アプリ（Windows / Linux） | MATLAB を持っていない人 | `installer/` の RefactoredSlideInstaller（無料の MATLAB Runtime もネットから入る） |

ツールボックスと単独アプリは、配る人が用意する MATLAB Drive の共有フォルダ（この文書では仮に **`slidetools`** と書きます。閲覧のみ）に、フォルダの形は共有フォルダ **`refactoredslide`**（閲覧のみ）にあります。共有フォルダは次の更新で上書きされるので、自分の Drive にコピーして使ってください。どの形にも SlideCore が同梱されています。

### 3.4 Python の準備（初めてのとき）

画面の［Python の準備］を押すと、PowerPoint を書くための Python の環境を作り、python-pptx・pdfplumber・pypdf を入れます（ネットにつなぎます。1 分ほど）。Python 3.10 以上が要ります（python.org から入れてください）。

環境の場所: Windows は `%LOCALAPPDATA%\reconstructedslide\python`、ほかは `~/.local/share/reconstructedslide/python`。環境変数 `RECONSTRUCTEDSLIDE_PYTHON` で、使う python を直接指定することもできます。

### 3.5 数式 OCR の準備（使うときだけ）

［数式 OCR の準備］を押すと、別の環境に pix2tex と PyTorch を入れ、読み取りのモデル（重み）を落とします（数 GB・数分）。Python 3.10〜3.12 が要ります。Windows の ARM の PC（Snapdragon など）では、部品のそろう x64 の Python を選びます。

環境の場所: Windows は `%LOCALAPPDATA%\reconstructedslide\python-math`、ほかは `~/.local/share/reconstructedslide/python-math`。環境変数 `RECONSTRUCTEDSLIDE_MATHPY` で、使う python を直接指定することもできます。

## 4. 画面の見方

![RefactoredSlide の画面](docs/manual/figures/app.png)

| 部品 | 説明 |
|---|---|
| 右上の 🌐 日本語 / English | 画面の言語。選ぶと開き直します。VoicedSlide・AnimatedSlide と共通の設定です |
| 右上の ◐ | 画面の明るさ（OS・MATLAB に合わせる / ライト / ダーク）。次に開いたときも同じ |
| 入力 (PDF / TeX) | 変換する PDF か `.tex`。［選ぶ…］で選びます |
| 出力 (.pptx) | 書き出す先。入力を選ぶと同じフォルダ・同じ名前の `.pptx` になります |
| Python の部品 | 準備できているか。まだなら［Python の準備］ |
| ページ番号が同じページを 1 枚にまとめ… | 段階をアニメーションにする（既定はオン。[8 章](#8-段階-オーバーレイ-とアニメーション)） |
| 表 (tabular) を PowerPoint の表にする | 表を PowerPoint の表にする（既定はオン。TeX のとき） |
| 文字を囲む枠 … を図形にする | ブロックの箱・色の帯を PowerPoint の図形にする（既定はオン。TeX のとき） |
| ノートのセリフからポインタの印 … を外す | ノートのセリフのポインタの印（`[*語]` → 語）と `@` の行を外し、普通の文にする（配る資料にするとき。既定はオフ = VoicedSlide・AnimatedSlide で読み戻せる形） |
| PowerPoint で描いて元の PDF と照合し… | 照合する（PowerPoint のある Windows では既定でオン。[10 章](#10-元の-pdf-との照合)） |
| 文字の無いページは OCR で読んで… | OCR する（Computer Vision Toolbox があれば既定でオン）。右で読む言葉（日本語 (英数字も) / 英語）を選びます |
| 元の TeX の分からない数式の絵を pix2tex で読み… | 数式 OCR（準備ができていれば既定でオン）。まだなら［数式 OCR の準備］ |
| ▶ PowerPoint に書き出す | 変換を始めます |
| PowerPoint で開く | 書き出した `.pptx` を開きます |
| アドオン… | アドオン（TeX のテーマなどをまとめたフォルダ）を足す・外す（[6 章](#6-tex-beamer-から変換する)） |
| 署名… | 書き出した .pptx に署名を付ける設定と、署名の鍵（[5 章](#5-基本の流れ)の「署名を付ける」） |
| 使える機能 | この PC で使える機能の一覧（[13 章](#13-使える機能の一覧)） |
| 終了 | 窓を閉じます |
| 下の欄 | 進み具合と知らせ（ログ） |

使えない機能のチェックは灰色になり、マウスを重ねると理由が出ます。

## 5. 基本の流れ

1. 初めてのときは［Python の準備］を押します。
2. ［選ぶ…］で PDF か `.tex` を選びます。
3. 必要ならチェックを変えます（ふつうは既定のままで構いません）。
4. ［▶ PowerPoint に書き出す］を押します。進み具合の帯が出ます（下の表）。AnimatedSlide のチュートリアル（28 枚）の tex で 3〜4 分（照合を含む）、照合しない PDF なら 30 秒ほどです。
   | 帯の文 | 進み方 |
   |---|---|
   | tex を組版しています（3 回を並べて） | 割合は出さず、流れる帯（3 回とも同じころに終わるため） |
   | 文字の無いページを探しています・OCR で読んでいます | ページごと |
   | 色の付いた枠を探しています | ページごと |
   | スライドを作っています（n / m ページ） | ページごと |
   | 数式の絵を pix2tex で読んでいます | まとめて 1 回 |
   | 元の PDF と照合しています（n / 5 回目） | 回ごと |

   帯の［中止］を押すと、次の区切り（ページ・照合の回）で止めます。組版の 3 回は終わるまで待ちます。照合の途中で止めたときは、`.pptx` はその前の回のまま残ります（それより前に止めたときは書き出しません）。照合のために自分で起動した PowerPoint は閉じます。
5. 下の欄の知らせを確かめます（照合で残ったずれ、OCR・数式 OCR の数など）。
6. ［PowerPoint で開く］で確かめ、PowerPoint で直します。

### 署名を付ける（なりすましへの備え）

書き出したファイルに作者の署名を付けておくと、受け取った人が「その鍵の持ち主が書き出したもので、書き換えられていない」ことを確かめられます。設定と鍵は、VoicedSlide・AnimatedSlide・RefactoredSlide で共通です。

1. 画面の下の［署名…］を押します。
2. ［新しい鍵の名前］に自分の名前を入れ、［鍵を作る…］を押します（初めの 1 回だけ）。［合言葉で包む］を入れておくと、秘密の鍵のファイルを合言葉で暗号化します。
3. 窓に出る**鍵の指紋**（`XXXX-XXXX-…` の 8 組）を、自分のサイトなど公式の場所に載せます。
4. ［書き出したファイルに署名を付ける］に印を付けます。これで、書き出した `.pptx` の横に、署名のファイル（`<ファイル名>.slcsig`）ができます。2 つをいっしょに配ります。
5. ［公開鍵と確かめるページを書き出す…］で、確かめるページ（`slc-sign.html`）を取り出して、いっしょに配るか、自分のサイトに置きます。

受け取った人は、`slc-sign.html` をブラウザで開き、ファイルと `.slcsig` を落とします。ファイルはその PC の中で読むだけで、どこにも送りません。ページは、書き換えの有無と、署名した鍵の指紋を表示します。その指紋が、作者が公式の場所に載せている指紋と同じなら、本人が書き出したものです。

- 秘密の鍵（`…_sign_private.json`）は人に渡しません。置き場所は、Windows では `%LOCALAPPDATA%\slc\keys`、Linux・macOS では `~/.local/share/slc/keys` です。控えを安全な場所に取っておきます。
- 署名に入る名前は、署名した人が書いたものです。本人の証明になるのは、名前ではなく鍵の指紋です。
- 署名の無い偽物が出回ること自体は止められません。「自分の資料には署名があり、無いものは自分のものではない」と公式の場所に書いておきます。
- 前に書き出したファイルにも、窓の［ファイルに署名…］で付けられます。

## 6. TeX (beamer) から変換する

TeX を選ぶと、同じ tex を 3 回組版します（ふつう・デザインだけ・飾りだけ）。`latexmk` の `-usepretex` で `reconstructedslide.sty` を前から読み込ませるので、利用者の tex は書き換えません。tex のフォルダに `latexmkrc` があればその設定で、無ければ LuaLaTeX で組版します。

- **背景**: テーマのデザインだけを組版した絵（帯・題の箱・ロゴ・下の帯）。
- **文字**: 題・本文を編集できる文字に。字体は対応表で PowerPoint の字体（BIZ UDGothic・Arial・Courier New など）に置き換えます。TeX が折り返した行はつなぎ（PowerPoint で直すと折り返し直す）、`\\` などで早く終わった行と、等幅の行（コード）は改行を残します。
- **箇条書き**: 1 つのリストは 1 つの箱（項目ごとの段落、入れ子は下の段、番号は続けて数える）。
- **図**: tikz の図・画像を、動かせる画像に。
- **ブロック**（`block`・`exampleblock`・`alertblock`）: 箱は文字の下の透明な絵にして見た目を保ちます。
- **表**（`tabular`）: PowerPoint の表にします（多くの行で同じ位置から始まる字を列の頭に。マスの字は元の位置、罫線は元の絵のまま）。列の頭が 2 つ見つからない表は、列ごとの文字の箱を元の位置に置きます。［表 (tabular) を PowerPoint の表にする］を外しても列ごとの文字の箱です。
- **文字を囲む枠**（ブロックの題と本文の箱・`\colorbox` の帯・枠の線）: PowerPoint の図形にします（色と角の丸みを写す。影は絵のまま）。［文字を囲む枠 … を図形にする］を外すと絵のままです。
- **数式**: [9 章](#9-数式)。

**アドオン**: 研究室の beamer のテーマや `.sty` をアドオン（`slideaddon.json` のあるフォルダ）にまとめておくと、組版のときの検索先に入ります。tex のフォルダに写す必要はありません。［アドオン…］で足したり外したりでき、登録は VoicedSlide・AnimatedSlide と共通です。作り方は SlideCore の `ADDONS.md` にあります。

## 7. PDF から変換する

PDF だけのとき（PowerPoint・Keynote・Word などで作った PDF、TeX の元の無い PDF）は、文字を消したページの絵を背景にし、PDF の文字を行・段落にまとめて編集できる文字にします。

- **箇条書き**: 行の頭の印（• ▶ - などの字、beamer の玉などの図形、1. (1) などの番号）を見つけて PowerPoint の箇条書きにします。図形の印は背景から消します（印の色はそのまま）。
- **色の付いた枠**: ページの中の色の付いた枠（ブロック・色の箱・図）の範囲を見つけ、枠をまたいで字を 1 行にしたり、行を段落・リストにつないだりしません（Image Processing Toolbox）。
- **見えない字**: PDF の中に残っている見えない字（`\pause` などで隠れた字）は文字にしません。
- **名前の無い字**: pifont の `\ding` の丸数字（①②…）と印（✓ ★ など）は、その字にします。ほかの名前の分からない字は、文字にせず絵のまま残します。
- **「(a)」「(1)」で始まる行**: 見出しの字のある行として、前の行につながず新しい段落にします。
- **文字の無いページ**: [11 章](#11-文字の無い-pdf-の-ocr)。

## 8. 段階 (オーバーレイ) とアニメーション

続くページでページ番号が同じもの（beamer の `\pause`・`\item<2->`・`[<+->]`・`\only`・`\uncover` など）は、PowerPoint の 1 枚にまとめます。段階のページを比べて変化を見分け、アニメーションにします。

| 変化 | アニメーション |
|---|---|
| 後の段階で出る文字（箇条書きは項目ごと）・図 | クリックの「表示」 |
| 途中で消えるもの（`\only`） | 「非表示」 |
| 段階で上下に動く文字 | 「軌跡」 |
| 薄く見せておく字（`\setbeamercovered{transparent}`） | 「透明」で薄く出しておき、その段階で濃く |

PowerPoint の編集の画面には、最後の段階（できあがり）の形が見えます。チェックを外すと 1 ページ 1 枚にします。

## 9. 数式

数式は**元のとおりの絵**にします。PowerPoint の数式にはしません。

### 9.1 数式を見つける

- **TeX から**: 組版のときに数式の始めと終わりに印を書かせるので、文の中の数式も含めて範囲を正確に見つけ、すべて絵にします（数式の前後の文字は、元の位置に置く別の箱になります）。
- **PDF から**: 字体（数式の字体か）と字（ギリシャ文字・数式の記号・斜体の 1 字の変数は数式らしく、和文・3 字以上の英単語は本文らしい）から、行の数式らしさを決めます。行列・分数・大きな括弧など縦に組んだ数式、ほぼ数式だけの行（別行立ての式）、小さな字が上下に重なる行（`\tfrac12` などの小さな分数）は絵にします。本文に混じる短い式は文字のままです（添字は上付き・下付き）。

### 9.2 IguanaTeX で直す

数式の絵には **IguanaTeX**（PowerPoint のアドイン）の印（式の TeX）を付けます。PowerPoint で絵を選び、IguanaTeX の［Edit LaTeX display］を押すと、式を直して組み直せます。

- **TeX から**: 式の元を SyncTeX と字の照らし合わせで探します。自分の命令（`\newcommand`）は tex のフォルダの `.sty` から読み込みます。
- **元の TeX の分からない式**（PDF だけのとき、元を見つけられなかったとき）: 数式 OCR（pix2tex）で読みます。式の前に「pix2tex で読んだ式」という注釈が入ります。読み違いがあるので（`a[n]` を `a[m]` と読むなど、行列を分数と読むなど）、IguanaTeX で確かめて直してください。

## 10. 元の PDF との照合

PowerPoint のある Windows では、書き出した `.pptx` を PowerPoint に描かせ、元の PDF の字の位置と比べて、文字の箱ごとに直します。

- 箱の位置（最初の行の左と基準線）
- 字の間隔（段落ごと。PowerPoint の字体の幅の違いを埋める）
- 行間と段落の前の空き（行間は倍数で。PowerPoint は固定の行間を 1 pt 刻みに丸めるため）
- 折り返し（位置か行の数が元と違う段落は、元の行の終わりで改行を入れる）
- OCR で読んだページは字の大きさも

5 回描いて直し、最後に残ったずれ（行の数が元と違う箱、折り返しが違う箱のあるスライド）を下の欄に知らせます。数式の絵・図・背景は元の位置のまま動かしません。AnimatedSlide のチュートリアル（28 枚）で 1 分ほど増えます。

照合のあいだ、RefactoredSlide は PowerPoint を使います（5 回とも同じ PowerPoint）。すでに開いている PowerPoint は閉じません（自分で起動したときだけ終わらせます）。

## 11. 文字の無い PDF の OCR

スキャンした資料や、字を図形にして書き出した PDF（Keynote・Illustrator の「アウトライン化」など）のように、ページから文字を取り出せないときは、そのページを OCR で読んで編集できる文字にし、読んだ字を背景の絵から消します（まわりの色で埋めます）。

- 読む言葉: 日本語（英数字も）/ 英語（画面の右のドロップダウン）。
- Text Detection のアドオンがあれば、先に字の場所を見つけてから場所ごとに読みます（色の帯の上の白抜きの字なども読めます）。
- 字体は分からないので既定の字体、字の大きさは字の場所の高さから決めます（照合すれば合わせます）。
- 確かさの低い語と行の頭の印は絵のまま残します。読み違いは PowerPoint で直してください。数式は読み取りません。

## 12. 発表者ノート (セリフ)

セリフを `s2vnarration.sty`（VoicedSlide・AnimatedSlide と共通）で書いた tex か、その PDF なら、セリフを**発表者ノート**に入れます。ノートは VoicedSlide・AnimatedSlide の PowerPoint の入力で読み戻せる書き方です（`@` 行 → 日本語 → `@en` → 英語）。PDF からセリフを取り出すには Poppler の `pdfdetach` を使います（無ければ PDF の横の `.s2v` を読みます）。

## 13. 使える機能の一覧

![使える機能の一覧](docs/manual/figures/features.png)

［使える機能］を押すと、この PC で使える機能と、使えないときに要るもの・入れ方の一覧が出ます。使える行は寒色（✓）、使えない行は暖色（✗）の薄い塗りです。「見つけたもの」は、見つけたプログラムの場所や版です。

［OCR を実際に試す］は、小さな絵で OCR と字の場所の検出を実際に試します（初めは数十秒）。単独アプリでは、Text Detection のアドオンが入っていても動かないことがあるので、これで確かめてください。

MATLAB のコマンドでも同じ表が得られます（[14 章](#14-画面を使わずに変換する)）。

## 14. 画面を使わずに変換する

```matlab
rcsSetup                                          % パスを設定 (アプリも自動で呼ぶ)
r = rcs.convert("lecture.tex");                   % lecture.pptx を tex の横に
r = rcs.convert("slides.pdf", Out="x.pptx");      % 書き出す先を指定
r = rcs.convert("lecture.tex", Overlays=false);   % 段階をまとめず、1 ページ 1 枚
r = rcs.convert("lecture.tex", Fit=false);        % PowerPoint で照合しない
r = rcs.convert("scan.pdf", OcrModel="english");  % 文字の無いページを英語で読む (Ocr=false で読まない)
r = rcs.convert("slides.pdf", MathOcr=false);     % 数式 OCR をしない
r = rcs.convert("lecture.tex", Progress=@disp);   % 進み具合を表示
r = rcs.convert("lecture.tex", Bar=@(f, m) fprintf("%3.0f%% %s\n", 100 * f, m));   % 全体の割合と今していること
T = rcs.features()                                % この PC で使える機能の一覧
T = rcs.features(Try=true)                        % OCR を実際に試す
```

| 引数 | 既定 | 意味 |
|---|---|---|
| `Out` | 入力と同じ名前の `.pptx` | 書き出す先 |
| `Overlays` | `true` | 段階を 1 枚にまとめてアニメーションに |
| `Fit` | PowerPoint があれば `true` | 元の PDF と照合する |
| `Ocr` | Computer Vision Toolbox があれば `true` | 文字の無いページを OCR で読む |
| `OcrModel` | `"japanese"` | OCR の言葉（`"japanese"` / `"english"`） |
| `MathOcr` | 準備ができていれば `true` | 元の TeX の分からない数式を pix2tex で読む |
| `Tables` | `true` | 表（`tabular`）を PowerPoint の表にする（TeX のとき。`false` なら列ごとの文字の箱） |
| `Shapes` | `true` | 文字を囲む枠を PowerPoint の図形にする（TeX のとき。`false` なら絵のまま） |
| `CleanNotes` | `false` | ノートのセリフからポインタの印と `@` の行を外し、普通の文にする |
| `Dpi` / `FigDpi` | 200 / 300 | 背景の絵 / 図・数式の絵の細かさ |
| `Progress` | なし | 知らせの文を受け取る関数 `fn(文)`（画面の下の欄） |
| `Bar` | なし | 進み具合を受け取る関数 `fn(割合, 文)`。割合は 0〜1（組版の間は NaN） |
| `Cancel` | なし | 中止するかを返す関数 `fn()`。true なら次の区切りで `rcs:cancelled` のエラー |
| `Keep` | `false` | 作業用のフォルダを残す（確かめるとき） |

返り値 `r` は `out`（書いた `.pptx`）、`pages`（スライドごとの文字・図・段階の数）、`msgs`（知らせ）、`notes`（ノートの枚数）、`fit`（照合の結果）を持ちます。

`rcs.features` の表は `Feature`（機能）・`Ok`（使えるか）・`Needs`（要るもの・入れ方）・`Detail`（見つけたもの）の 4 列です。

## 15. 限界

- 字体は PowerPoint の字体に置き換えるので、照合しないときは行の折り返しが少しずれることがあります。照合しても、行の中の 1 字ずつの位置（字の形と幅）は元と同じにはなりません。
- 照合で改行を入れた段落は、PowerPoint で文を直しても折り返し直しません。照合は PowerPoint のある Windows だけです。
- PDF だけのときは、本文に混じる数式は文字のままです。表も見分けません。
- TeX から変換したとき、文の中の数式のある行は、数式の前後で別の箱になります（PowerPoint で文を直しても続けて流れません）。行をまたぐ数式は文字のままです。
- IguanaTeX の印は、式の元を確かに見つけられたものだけに付けます（数式 OCR を使えば、元の分からない式にも付きますが、読み違いがあります）。
- beamer の項目の玉の立体感は、PowerPoint の「●」になります（色は同じ）。
- 段階の文字の動きは上下のずれだけを見分けます。PDF だけのときは、段階で変わる図形は、変わった所の絵を重ねて出します。
- OCR は文字の無いページだけを読みます（文字のあるページの、図の画像の中の字は読みません）。
- MATLAB の `.fig` から PowerPoint のグラフを作る機能は、これから作ります。

## 16. 困ったときは

| こんなとき | 確かめること |
|---|---|
| ［▶ PowerPoint に書き出す］で「Python の部品がまだありません」 | ［Python の準備］を押す。Python 3.10 以上が無ければ python.org から入れる |
| TeX を選ぶと組版で止まる | `latexmk` があるか（［使える機能］の「TeX (beamer) から変換」）。下の欄の組版のログを見る。セリフ（`s2vnarration.sty`）を書いた tex は LuaLaTeX が要る |
| 照合のチェックが灰色 | PowerPoint の無い PC（Windows 以外を含む）。照合せずに書き出します |
| 照合の後に「行の数が元と違う箱が残った」 | 知らせのスライドを PowerPoint で見て、折り返しを手で直す |
| OCR のチェックが灰色 | Computer Vision Toolbox が無い。アドオン エクスプローラーで入れる |
| OCR の字が読めていない・字の場所がずれる | ［使える機能］の［OCR を実際に試す］で、字の場所の検出が動くか確かめる。読む言葉が資料と合っているか |
| 数式のチェックが灰色 | ［数式 OCR の準備］を押す（Python 3.10〜3.12 が要る） |
| 数式の絵の式が違う | IguanaTeX の［Edit LaTeX display］で直す（pix2tex の読み違い） |
| ブロックの文と横の図の説明がつながる | Image Processing Toolbox があるか（［使える機能］の「色の付いた枠で分ける」） |
| 画面が英語（日本語）になった | 右上の 🌐 で選び直す（VoicedSlide・AnimatedSlide と共通の設定） |
| PowerPoint で「\」が「¥」に見える | 日本語の Windows の PowerPoint の表示です（字体を変えても同じ）。ファイルの中は「\」のままで、写せば「\」になります |

## 17. プライバシーとライセンス

- 変換はすべてこの PC の中で行います。数式 OCR（pix2tex）も PC の中で動き、式の絵を外に送りません。ネットにつなぐのは［Python の準備］［数式 OCR の準備］で部品を入れるときだけです。
- コードは MIT（`LICENSE`）。研究室のロゴ（`resources/logomsiplab.png`）は MIT の対象外です。
- 使う Python の部品: python-pptx（MIT）、pdfplumber（MIT。pdfminer.six（MIT）・pypdfium2（Apache-2.0 / BSD-3）を含む）、pypdf（BSD-3）、数式 OCR は pix2tex（MIT）・PyTorch（BSD-3）ほか。どれも同梱せず、準備のボタンで入れます。
