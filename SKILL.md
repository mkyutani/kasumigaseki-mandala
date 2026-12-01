---
name: kasumigaseki-mandala
description: |
  政府資料など（PDF・Word・PowerPoint・Excel・Web ページ・Markdown のまとめやスライドの原稿・メモ）から、霞が関曼荼羅（官公庁流の、A4 横 1 枚に 6pt で情報を詰め込んだ PowerPoint）を作成する。
  型は 2 つ。picture（絵の曼荼羅: 要旨・中心の概念・周りのハブ・箇条書きの吹き出し・元資料から切り出した図）と
  columns（一覧: 全体の流れ・時系列の帯・節ごとの色付きの箱を新聞の段組みで流し込む）。--layout で選ぶ（既定 picture）。「段組みで」と依頼されたら columns。
  トリガー: "/kasumigaseki-mandala", "霞が関曼荼羅にして", "段組みで曼荼羅に", "曼荼羅を作って", "政策動向を 1 枚にまとめて", "ポンチ絵 1 枚に"
compatibility: 必須は bash と Python 3.9 以上（python-pptx・Pillow・PyYAML。無ければ scripts/run --setup で用意する）。あれば使うもの：poppler・pandoc・markitdown・curl・PowerPoint（WSL から。powershell.exe と wslpath が必要）・LibreOffice・fontconfig（fc-match・fc-list）。無いものは、そう報告して別の手段で補う。
metadata:
  version: "1.7"
---

# kasumigaseki-mandala スキル

材料から、**霞が関曼荼羅**（官公庁でよく見られる、1 枚に情報を詰め込んだ多色の PowerPoint）を作成する。

- **密度が本質**。項目を削除しない、文字を縮小しない（本文 6pt。指示がない限り）。用紙は A4 横。収まらなければ言い回しを簡潔にする
- 記載するのは材料にある内容だけ（実在の府省庁・会議・施策を材料どおりに。架空にしない）。日付・主体・数字・固有名詞は省略しない。言い換え・短縮はしてよい
- スクリプトの出力が次の作業を示していれば（`→` の行や括弧書き）、それに従う

```
/kasumigaseki-mandala <name> <材料> [<材料> ...] [--layout picture|columns]
```

- `<name>`：出力名（拡張子なし）かパス。置き場所 `<work>` は、パスならそのディレクトリ、名前だけなら作業ディレクトリ直下の `work/`
- `<材料>`：ファイル（.pdf .docx .pptx .xlsx .md .txt .html）・フォルダ・URL・会話の中で読んだもの（別のスキルの出力など）。テーマだけが示されたら、Claude が材料を検索して提示し、了承を得てから使う
- `--layout`：省略したら `picture`。依頼の文言で判断できればそれに従う（「段組みで」「一覧で」→ `columns`、「絵で」→ `picture`）
- picture の吹き出しは、既定が白地に色の枠（`callout: frame`）。「楕円で」「枠なしで」と依頼されたら `callout: oval`（枠なし・淡い色の楕円）
- 書体は、既定が BIZ UDPゴシック。「メイリオで」など書体を指定されたら、YAML に `font:`（PowerPoint の書体名。`メイリオ`・`游ゴシック` など）を書く（その書体の字幅表が要る。作り方は「5 描画」）
- ほかのスキルは参照しない。併用するときは、その場の指示に従って材料を取得する

| 型 | 見た目 | 用途 |
|---|---|---|
| `picture`（既定） | 中心の概念を中央に、テーマ（ハブ）を周囲に配置し、項目を箇条書きの吹き出しで分散配置し、元資料から切り出した図を挿入する。上に要旨（上の帯と一文）、下に下の帯 | 政策・施策の全体像を 1 枚の絵で示す |
| `columns` | 節ごとの色付きの箱に、全項目を日付と出典付きで流し込む | 動向の一覧・網羅（読む資料） |

## ファイルとスクリプト

`<base>` ＝ `<work>/<name>.<型>`（例 `work/keikaku.picture`）。スクリプトは YAML の名前から残りの名前を決める。

- `<base>.yaml`：正本。`<skill_dir>/examples/picture.yaml`・`columns.yaml` を複写して書く（注記に分量の目安）。完成例は picture が `examples/seicho_senryaku.picture.yaml`（楕円の吹き出しの版は `seicho_senryaku.oval.picture.yaml`、書体・強調・配置を変えた版は `seicho_senryaku.pop.picture.yaml`）、columns が `seicho_senryaku.columns.yaml`（描画結果はそれぞれ `<skill_dir>/images/` の同名の PNG）
- `<base>.pptx`・`<base>.pdf`：成果物。PPTX は YAML から生成するので直接修正しない
- `<base>.figures/`：切り出した図（picture）
- `<base>.build/`：途中のもの。材料の写し（`sources/`）を含むので、社外秘の資料を使ったときは `<work>` ごと他者に渡さない（渡すのは PPTX・PDF）

スクリプトは `run` 経由で実行する（Python は `run` が選ぶ。`python3` で直接実行したり、Python の場所を探したりしない）。`<skill_dir>` はロード時に通知される "Base directory for this skill: ..."。

```bash
R=<skill_dir>/scripts/run    # 以下 $R <スクリプト>.py <引数>
```

`run` が停止して `run --setup` を案内したら、そのメッセージをユーザーに提示し、了承を得てから `$R --setup` を実行する（スキル用の venv を作成する。PyPI と通信する）。

## 項目の書き方（両方の型で共通）

- 項目（`hubs[].items[]`・`sections[].items[]`）は `date`・`text`（見出し）・`points`（下位の箇条書き。体言止め、1 つ 1 行）・`src`（描画する短い出典）・`from`（材料の id。照合先）
- `**…**` は強調（赤・太字）。資料の要になる数字に、1 項目 1 か所まで
- `em: true` は項目の強調（文字をすべて太字にして見出しの行に下線を引き、picture では枠を太く、楕円を濃くする）。強調するよう指示された項目に付ける
- `pos: outer`・`pos: inner` は項目の位置の目安。picture では、outer はなるべく外枠の側、inner はなるべく札の近くに置く（空きが無ければ別の位置）。columns では、節の中を inner → 印なし → outer の順に並べる（同じなら YAML の順）。位置を指示された項目に付ける（「〜はなるべく外側に」なら、条件に合う項目を Claude が判断して `outer` を付ける）
- `**` から始まる値・`:` を含む値・`{…}` や `[…]` の中で `,` を含む値（`1兆2,000億円` など）は `"…"` で囲む

## 手順

### 1 材料の収集

`<base>.yaml` に `title` と `materials` を書き、`$R materials.py <base>.yaml` を実行する。出力された `<base>.build/sources/<id>.txt` を読む（長いものは必要な箇所だけ）。図やレイアウトを確認したい PDF は Read で `pages` を指定して確認する。

- 会話の中で読んだもの・整理したもの（別のスキルの出力など）は、まとめではなく元のファイルを `materials` に書く（照合を元の記録に適用するため）。元のファイルが無ければ（会話に貼られただけなら）、その文章を `<base>.build/` の下にファイルとして書いて参照する
- 材料が不足している・古いと判断したら、使う前にユーザーに報告する

### 2 項目の抽出

材料から、時系列の出来事・決定・数字・方針を**漏れなく**項目化し、各項目に `src`・`from` を付けて、テーマごとの `sections` に分類する（1 つの会議・文書で論点が複数あれば `points` に列挙する）。columns はこのまま使い、全体の結論を `lead` に 2〜4 文で書く。picture は 3P でハブに再編する。

分量の目安（A4）は、picture が 35〜45 項目・本文 2,700〜3,000 字、columns が 50〜60 項目・3,500〜4,000 字。各所の字数は YAML の例の注記にある。

Markdown の材料（まとめ・スライドの原稿・メモ）は、見出しの区切りで整理する。

- 節にする見出しの階層は材料ごとに決める（まとめなら節、スライドの原稿なら 1 枚、メモなら章）。その下の箇条書きや下の階層を、項目・`points` にする
- 見出しの番号は削除する（描画時に採番する）。`〔出典: …〕` があれば短縮して `src` にする
- columns では、全体を述べる節（全体の流れ・まとめ・概要）を `lead` に、掲載しなかった点を述べる節を `notes` にする
- 表紙・目次・中扉・裏表紙は項目にしない。frontmatter はタイトル・期間の参考にする

### 3P picture の骨組みと図

- **骨組み**：`center`（主題を一語で。`sub` に司令塔・根拠）・`tagline`（資料全体の要旨を一文で）・`hubs`（節を再編して 6〜8 個。2 の項目は**全部**どれかのハブへ）
- **ハブの位置（`arrange`）**：ハブは既定で左上から時計回りに YAML の順に置く。位置を指示されたら（「〇〇を右上に」）、`arrange` に方角（`n` `ne` `e` `se` `s` `sw` `w` `nw`）とハブの `name` を書く（例 `arrange: {ne: 〇〇の活用, w: 〇〇の基盤}`）。書いたハブだけその位置に置き、残りは空いた位置に時計回りで置く。色は左上から時計回りの順に回す
- **ハブのサブタイトル（`hubs[].sub`）**：そのハブの要点を一文で（40 字まで）。材料にある言い回しと数字で書き、項目の見出しの繰り返しにしない。札に添えて描画する（角のハブは中心と札を結ぶ線の上の空きに入り、中心の近くの隙間を埋める）
- **上の帯（`formula`）と下の帯（`band`）**：`<skill_dir>/examples/bands.yaml` の型（上下それぞれ 10 種類）から、材料の言葉で 1 つずつ選ぶ（「柱」→ `product`・`pillars`、「総額」→ `sum`、「好循環」→ `cycle`、「工程表」→ `roadmap`、「概算要求」→ `budget` など。対応は同ファイルの冒頭）。材料に無い骨格は作らない。決め手が無ければ `product`＋`schedule`
- **図の候補**：`$R figures.py list <base>.yaml` が、図を抽出できるもの（材料の PDF・Markdown が参照している画像・PDF にすれば抽出できる PowerPoint）を出力する。絵（イラスト・写真・図解）がありそうなものを、図を置くハブの数だけ `figures[]` に書き、ハブの `figure` から id で参照する。表と文字だけの資料は選ばない。余裕があれば外周の角のハブに 2 枚まで
- **取り込みと切り出し**：`$R figures.py fetch <base>.yaml` が出力した画像を Read で確認して `page`・`crop` を書き（`page` を書いたら fetch をやり直す）、`$R figures.py crop <base>.yaml` で切り出す
- `caption` には、元資料の写真に付記された名前を書く（「量子コンピュータ（〇〇社）」程度）
- **追加の図**：描画で余白が多いと出たら、材料から切り出した図を、ハブの `figure` から参照せずに `figures[]` に足す（`hub:` でハブを指定）。吹き出しを置いたあとの隙間に入る。材料に無い図（外部の画像など）は使わない

### 3C columns の仕上げ

- `timeline`：`lead` と各節の日付から、月（または期）ごとに 1〜2 件、5〜7 区切り。今後の予定には `future: true`
- `notes`：数字の食い違いなど、掲載しなかった理由（材料にあれば）

### 4 照合

`$R verify.py <base>.yaml` が、数字が材料にあるか（`✗`）と、分量が目安に収まるか（`?`）を確認する。

### 5 描画

`$R render_mandala.py <base>.yaml <base>.pptx` で描画する。`✗` が出たら、出力の指示に従って YAML を修正し、再描画する。

- YAML の `font:` の書体の字幅表（折り返しの見積もりに使う）が無ければ、描画が停止して `make_widths.py` を案内する。`$R make_widths.py --face <書体名>` で作成する（`~/.cache/kasumigaseki-mandala/widths/` に出力する。字幅表は書体のライセンスによっては再配布できないので、リポジトリには置かない）
- Linux 側にその書体が無いと `make_widths.py` が停止する。Windows の書体（メイリオ・游ゴシックなど）はそうなるので、書体のファイル（TTF・OTF・TTC）を Linux 側に用意するようユーザーに依頼し、`--file <パス>` を付けて実行する（Regular と Bold が別のファイルなら `--file` を 2 回）

### 6 確認

`$R to_pdf.py <base>.pptx --png` で PDF と確認用の PNG を作成し、PNG を Read で確認する。確認するのは、文字のはみ出し・箱の重なり、図の切り出しの具合、線と文字の交差、どのハブのものか紛らわしい吹き出し（picture）、1 項目だけが次の列に移動した節（columns）。

- 1 項目だけが次の列に移動した節は、節の順序を変更して再描画する（列の切れ目は節の順序で決まる。隣接する 2 節を交換すると解消することが多い）
- 見出しの行で出典だけが改行されていたら、`text` を 2〜3 字短縮する

### 7 報告

PPTX（と PDF）のパスを示し、簡潔に報告する：使用した材料、型、簡潔にした項目・照合で修正した数字（あれば）、挿入した図、残った懸念点。`--layout` の指定が無かったときは `columns` も必要かを確認する。PPTX は YAML の `font`（既定 BIZ UDPゴシック）で描画している（BIZ UDPゴシック・メイリオ・游ゴシックは Windows 10 以降に標準搭載。受け取った人の PC にその書体が無ければ代替フォントで表示され、折り返し位置が変わる）。

## 既存の YAML があるとき

- **修正**：YAML に反映して 4 から再描画する（PPTX を直接修正すると、再描画で失われる）。材料が増えたら `materials` に追加して 1 から（既存の項目は維持し、新しい項目を追加する）
- **作成を始めた時点で `<base>.yaml` がある**：新規に作成せず、修正として扱う。作り直すなら別の `<name>` をユーザーに確認する
- **もう一方の型を作る**：別の YAML（`<work>/<name>.<もう一方の型>.yaml`）を新規に作成する。既存の YAML の `layout` を変更して上書きしない。材料は新しい `<base>` で `materials.py` を実行して再収集する
  - picture → columns：`hubs` を `sections` に転記し（`name` → `heading`。項目はそのまま）、`lead`・`timeline`・`notes` を追加する。picture で簡潔にした言い回しは、columns の目安の範囲で材料に基づいて復元してよい
  - columns → picture：3P の骨組みが必要
