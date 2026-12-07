# kasumigaseki-mandala

政府資料など内容の詰まった文書を渡すと、それを簡潔に1枚のスライドにまとめた、いわゆる**霞が関曼荼羅**を作成する Claude Code のスキル。

Claude が使う手順書は [SKILL.md](SKILL.md)。

## 特徴

- **資料を渡すだけで作れる**：PDF・Word・PowerPoint・Excel・Web ページ・Markdown のまとめやメモを、ファイル・フォルダ・URL で渡す。テーマだけを伝えれば、資料探しから始める
- **2 つの型から選べる**

  | 型 | 見た目 | 向いている用途 |
  |---|---|---|
  | `picture`（既定） | 中心の概念を中央に、テーマ（ハブ）を周囲に置き、項目を箇条書きの吹き出しで配置した絵。上に要旨、下に今後の予定など | 政策・施策の全体像を 1 枚の絵で示す |
  | `columns` | 全体の流れ・時系列の帯の下に、節ごとの色付きの箱を新聞の段組みで並べた一覧 | 動向を漏れなく一覧にする（読む資料） |

- **元資料の図・写真を載せる**（picture）：資料にある写真や図解を切り出して、関係するテーマの近くに置く
- **内容は資料どおり**：資料に書かれていることだけを載せ、各項目に出典を付ける。数字は資料と照合してから描画する。出典などの URL は、資料名をリンクにして載せる
- **PowerPoint と PDF で受け取れる**：PowerPoint は図形とテキストで組んであるので、開いてそのまま使える
- **修正は言葉で頼める**：「この項目を足して」「段組みでも作って」などと依頼すると、作り直す
- **見た目を選べる**：picture の吹き出しは、白地に色の枠か、枠なしの淡い楕円。上の帯（掛け算・積み上げ・好循環など）と下の帯（今後の予定・工程表・予算など）は 10 種類ずつの型から、資料に合うものを選ぶ（見本：[上の帯](images/bands.formula.png)・[下の帯](images/bands.band.png)）

## 完成例

日本国憲法の条文（[e-Gov 法令検索](https://laws.e-gov.go.jp/law/321CONSTITUTION)）から作成したもの。YAML は [examples/](examples/)、描画結果の画像は [images/](images/) にある。条文には図が無いので、picture の例には、条文をもとに作図した三権分立の図を 1 枚、追加の図（吹き出しを置いたあとの隙間に入れる図）として入れた（原稿は [examples/kenpo.sanken.pik](examples/kenpo.sanken.pik)。pikslide で描画する）。図のある資料から作ると、資料から切り出した図がハブの近くに入る。YAML の `materials` に条文の URL を書いてあるので、`verify.py` で数字を照合するときは、材料をそのまま取得する。完成例を直すときの決まりと画像の作り直し方は [examples/make_images.md](examples/make_images.md)（Claude への指示書）。

**picture（枠の吹き出し）**：[YAML](examples/kenpo.picture.yaml)

上の帯は柱と土台（`pillars`）、下の帯は統治の仕組みの組織図（`structure`）。小学校で習う 4 項目（象徴天皇・戦争の放棄・基本的人権・国民の三大義務）を強調した（`em: true` で太い枠と下線。見出しは `**…**` で囲んで赤の太字）。

[![picture の完成例（枠の吹き出し）](images/kenpo.picture.png)](images/kenpo.picture.png)

**picture（楕円の吹き出し）**：[YAML](examples/kenpo.oval.picture.yaml)

[![picture の完成例（楕円の吹き出し）](images/kenpo.oval.picture.png)](images/kenpo.oval.picture.png)

**picture（書体・強調・配置を変えた例）**：[YAML](examples/kenpo.pop.picture.yaml)

枠の吹き出しの例と同じ内容・強調で、書体を HGP創英角ﾎﾟｯﾌﾟ体にし（`font`）、権利の 2 つのハブを上と下に置き（`arrange`）、3 項目を外側に寄せた（`pos: outer`）。HGP創英角ﾎﾟｯﾌﾟ体は Microsoft Office に付属する書体で、手元で描画するには、[必要なもの](#必要なもの)のとおり字幅表を作る。

[![picture の完成例（書体・強調・配置を変えた例）](images/kenpo.pop.picture.png)](images/kenpo.pop.picture.png)

**columns**：[YAML](examples/kenpo.columns.yaml)

時系列の帯は、補則が定める公布から施行までの流れ。picture と同じ 4 項目を強調した（columns の `em: true` は太字と見出しの下線。見出しは赤の太字）。

[![columns の完成例](images/kenpo.columns.png)](images/kenpo.columns.png)

## 必要なもの

- Claude Code
- bash と Python 3.9 以上（python-pptx・Pillow・PyYAML。インストールの手順で用意する）

次の道具は、あれば使う。無いものは、作成の途中でそう報告し、別の手段で補う。

| 道具 | 使う場面 |
|---|---|
| poppler（pdftotext・pdftoppm・pdfinfo） | PDF の資料を読む、図を切り出す、仕上がりを画像で確かめる |
| pandoc | Word・HTML の資料を読む |
| markitdown | PowerPoint・Excel の資料を読む |
| curl | URL の資料を取得する |
| PowerPoint（Windows）と、WSL の `powershell.exe`・`wslpath` | PDF を出力する、文字の折り返しを PowerPoint で確かめる。WSL から Windows の PowerPoint を操作するので、WSL で動かし、`powershell.exe` を呼べる（WSL の既定の設定で PATH にある）ことが必要。`wslpath` は WSL に付属している |
| LibreOffice | PowerPoint が無いときに PDF を出力する |
| fontconfig（`fc-match`・`fc-list`） | 図の候補のページ一覧に番号を振る書体（BIZ UDPゴシック）を探す。字幅表を作るときにも使う |

PowerPoint は BIZ UDPゴシックで作る。Windows 10 以降は標準で入っている。無い環境では代替フォントで表示され、折り返し位置が変わる。

ほかの書体を使うときは、YAML に `font: メイリオ` のように書体名（PowerPoint の書体名）を書き、その書体の字幅表を自分の環境で作る。字幅表は、折り返しの行数を見積もるのに使う。書体のライセンスによっては字幅表を再配布できないので、リポジトリには BIZ UDPゴシック（SIL Open Font License 1.1）の表だけを同梱している。

```sh
scripts/run make_widths.py --face メイリオ                                   # Linux 側に書体があるとき（fc-list で探す）
scripts/run make_widths.py --face メイリオ --file meiryo.ttc --file meiryob.ttc   # 書体のファイルを指定するとき
```

`~/.cache/kasumigaseki-mandala/widths/<書体名>.json` に出力し、描画のときはここを最初に探す。Windows の書体（メイリオ・游ゴシックなど）は Linux 側に無いので、書体のファイルを Linux 側に複写して `--file` で指定する。

## インストール

1. Claude Code のスキルの置き場所に clone する

   ```sh
   git clone https://github.com/mkyutani/kasumigaseki-mandala.git ~/.claude/skills/kasumigaseki-mandala
   ```

2. Python のパッケージを用意する

   ```sh
   cd ~/.claude/skills/kasumigaseki-mandala
   scripts/run --setup
   ```

   `${XDG_CACHE_HOME:-~/.cache}/kasumigaseki-mandala/venv` に venv を作り、[scripts/requirements.txt](scripts/requirements.txt) のパッケージを PyPI からインストールする。必要なパッケージが入った Python（有効な venv、カレントから親をたどって見つかる `.venv`、PATH の `python3`）がすでにあれば、この手順は不要

## 使い方

Claude Code で、スラッシュコマンドか自然な言葉で依頼する。

```
/kasumigaseki-mandala <name> <資料> [<資料> ...] [--layout picture|columns]
```

| 引数 | 内容 |
|---|---|
| `<name>` | 出力名（拡張子なし）かパス。名前だけなら作業ディレクトリ直下の `work/` に、パスならそのディレクトリに出力する |
| `<資料>` | ファイル（.pdf .docx .pptx .xlsx .md .txt .html）・フォルダ・URL・会話の中で読んだもの。テーマだけを示すと、Claude が資料を検索して提示し、了承を得てから使う |
| `--layout` | `picture`（既定）か `columns` |

```
/kasumigaseki-mandala keikaku 資料/会議資料1.pdf 資料/会議資料2.pdf
/kasumigaseki-mandala doukou 資料/ --layout columns
```

自然な言葉でもよい。

- 「この資料を霞が関曼荼羅にして」「ポンチ絵 1 枚にまとめて」→ picture
- 「段組みで曼荼羅に」「一覧で」→ columns
- 「楕円で」「枠なしで」→ picture の吹き出しを楕円にする
- 「メイリオで」など書体を指定 → その書体で描画する（既定は BIZ UDPゴシック。初回はその書体の字幅表を作る。[必要なもの](#必要なもの)を参照）

作成が終わると、PowerPoint・PDF の場所と、使った資料・挿入した図・残った懸念点を報告する。

## 出力

`<base>` は `<出力先>/<name>.<型>`（例 `work/keikaku.picture`）。

| ファイル | 内容 |
|---|---|
| `<base>.pptx` | 霞が関曼荼羅（PowerPoint） |
| `<base>.pdf` | 同じものの PDF |
| `<base>.yaml` | 内容を記した正本。修正はここに反映して作り直す（PowerPoint を直接直すと、作り直したときに失われる） |
| `<base>.figures/` | 切り出した図（picture） |
| `<base>.build/` | 作成の途中のもの（資料の写し・確認用の画像など） |

YAML を直すときは、文字を Markdown の書き方で装飾できる（詳しくは [SKILL.md](SKILL.md) の「文字の書き方」）。

- `**…**`：強調（赤の太字）。資料の要になる数字に使う（強調を指示した項目では、見出し全体を囲む）
- `[内容](URL)`：リンク。内容だけを表示し、PowerPoint・PDF でリンクになる（文字の色はそのままで、下線が付く）。URL は、そのまま書かずにこの形にする

## 処理の流れ

![処理の流れ: 材料を materials.py がテキストにし、Claude が書き方の例を見て YAML（正本）を書く。picture では figures.py が図を切り出す。verify.py が数字と分量を照合し、render_mandala.py が PPTX を描画し、to_pdf.py が PDF と確認用の PNG を作り、Claude が PNG を確認する。✗ や確認の指摘は YAML に反映して描画し直す](images/flow.png)

Claude が書くのは YAML（正本）だけで、座標・折り返し・はみ出しの判定はスクリプトが行う。

1. **材料の収集**：`materials.py` が材料を `<base>.build/sources/` に複写し、テキストにする（PDF は pdftotext、Word・HTML は pandoc、PowerPoint・Excel は markitdown。URL は curl でダウンロードしてから）
2. **YAML を書く**：Claude が材料のテキストを読み、[examples/](examples/) の書き方の例（`picture.yaml`・`columns.yaml`・`bands.yaml`）に沿って、項目を漏れなく `<base>.yaml` に書く。picture では項目をハブに再編し、上の帯と下の帯の型を選ぶ
3. **図の切り出し**（picture）：`figures.py list` が図を抽出できる材料を挙げ、`figures.py fetch` が YAML の `figures[]` に書いたページを画像にする。Claude がその画像を見て `page`・`crop` を YAML に書き、`figures.py crop` が `<base>.figures/<id>.png` に切り出す
4. **照合**：`verify.py` が、YAML の数字が材料のテキストにあるか（✗）と、字数・個数が分量の目安に収まるか（?）を確認する。材料の漢数字（法令の「第百三条」「三分の二」など）は、算用数字に直したものとも照合する
5. **描画**：`render_mandala.py` が YAML から PPTX を作る。箱の高さは、書体の字幅表で行数を見積もり、PowerPoint が使えれば実際に折り返した行数を計測して決め直す。はみ出しは ✗ で出力する
6. **確認**：`to_pdf.py` が PDF と確認用の PNG を作り、Claude が PNG を見て、文字のはみ出し・箱の重なり・図の切り出しの具合・列の切れ目などを確認する

✗ や確認の指摘は YAML に反映し、4 から描画し直す。図の原稿は [images/flow.pik](images/flow.pik)（[pikslide](https://github.com/mkyutani/pikslide) で描画する）。

## ディレクトリ構成

```
SKILL.md         Claude が使う手順書
README.md        この文書
LICENSE          ライセンス（MIT）
scripts/         スクリプト（scripts/run 経由で実行する）
assets/          BIZ UDPゴシックの字幅表（bizudp_widths.json。ほかの書体の表は ~/.cache に作る）
examples/        YAML の書き方の例（picture.yaml・columns.yaml）、上下の帯の型の見本（bands.yaml）、完成例の YAML と三権分立の図・その原稿
images/          完成例と上下の帯の型の見本の画像、README の図とその原稿
```

## スクリプト

| スクリプト | 役割 |
|---|---|
| `run` | 必要なパッケージが入った Python を選んでスクリプトを実行する。`--setup` でスキル用の venv を作る |
| `materials.py` | 材料の収集とテキスト化 |
| `figures.py` | 図の候補の列挙（`list`）、ページの画像化（`fetch`）、切り出し（`crop`） |
| `verify.py` | 数字の照合と分量の確認 |
| `render_mandala.py` | YAML から PPTX を描画する（columns の配置もここで行う） |
| `picture.py` | picture の配置（要旨・中心・ハブ・吹き出し・図・線） |
| `bands.py` | 上の帯と下の帯（それぞれ 10 種類） |
| `parts.py` | picture.py・bands.py が共有する描画の部品 |
| `powerpoint.py` | WSL から PowerPoint を COM で操作する（`measure_lines.ps1` で行数の計測、`export_pdf.ps1` で PDF の出力） |
| `to_pdf.py` | PPTX を PDF と確認用の PNG にする（PowerPoint、無ければ LibreOffice） |
| `make_widths.py` | 書体の字幅表を TTF・OTF・TTC から作る（`~/.cache/kasumigaseki-mandala/widths/` に出力する。同梱の `assets/bizudp_widths.json` を作り直すときは `-o` で指定する） |

## ライセンス

[MIT License](LICENSE)。Copyright (c) 2026 Miki Yutani

- 完成例（`examples/kenpo.*`・`images/kenpo.*`）は、日本国憲法の条文をもとに作成したもの。憲法その他の法令は、著作権法第13条第1号により著作権の対象にならない。条文は [e-Gov 法令検索](https://laws.e-gov.go.jp/law/321CONSTITUTION)から取得し、同サイトの利用規約に従って、出典と、条文をもとに作成したこと（編集・加工したこと）を各画像の下端に記載している
- 完成例の三権分立の図（`examples/kenpo.sanken.*`）は、条文をもとに作者が作図したもの
- 字幅表（`assets/bizudp_widths.json`）は、BIZ UDPゴシック（SIL Open Font License 1.1）の字幅から作成した
