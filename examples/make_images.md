# 完成例の画像を作り直す

Claude への指示書。`examples/kenpo.*.yaml` の 4 本を描画し直し、`images/kenpo.*.png` を置き換える。描画が変わる変更をしたとき・完成例の YAML を修正したときに使う（「examples/make_images.md に従って完成例の画像を作り直して」と依頼する）。

- 作業はすべてリポジトリの外（`/tmp` の下）で行い、リポジトリには最後に画像だけを取り込む。`work/` など手元に残っているものは使わない
- 材料は日本国憲法の条文で、YAML の `materials` に e-Gov 法令検索の URL を書いてある。描画は材料を読まないので、ダウンロードは要らない（`verify.py` で数字を照合するときは、`materials.py` が URL から取得する）
- picture の 3 本には、条文をもとに作図した三権分立の図を 1 枚入れている（画像は `examples/kenpo.sanken.png`、原稿は `examples/kenpo.sanken.pik`）。取り込み（`make_images.py`）は、`examples/` で作図した図でなければ停止する

## 完成例の決まり

完成例の YAML を直すときは、次を崩さない。画像を作り直す前にも、YAML がこのとおりになっていることを確かめる。

- 4 本の内容をそろえる。依頼された変更は、特に指示が無い限り 4 本すべてに入れる
  - `kenpo.oval.picture.yaml` と `kenpo.picture.yaml` の違いは、`callout` の 1 行だけ
  - `kenpo.pop.picture.yaml` は、内容と強調が `kenpo.picture.yaml` と同じで、`font`・`arrange`・`pos` を加えたもの
  - `kenpo.columns.yaml` は同じ条文から作り、同じ項目を強調する
- 強調するのは、小学校で習う 4 項目（象徴天皇・戦争の放棄・基本的人権・国民の三大義務）。4 本すべてで `em: true` を付け、見出し（`text`）全体を `**…**` で囲む
- 書くのは条文にあることだけ。「三大義務」のような通称は `label` に使い、`src` に条を付ける
- 図は、三権分立の図（`kenpo.sanken.png`）1 枚だけ。picture の 3 本に同じ書き方で入れる。外部の図は入れない
  - 図を直すときは原稿の `kenpo.sanken.pik` を直し、`examples/` で `pikslide kenpo.sanken.pik <出力>.pptx --png kenpo.sanken.png` を実行して描画し直す（矢印と条文の対応は原稿の冒頭）
  - 図は引用として小さく入るので、図の中の文字が画像で読めなくてもよい
- `verify.py` の数字の照合を通す（picture の本文の総字数の `?` は、描画で収まっていればそのままでよい）
- columns では、1 項目だけが前の列に残る節を作らない（できたら、項目の分量か節の順序で直す）
- 下端の出典（`footer`）は変えない。e-Gov 法令検索の利用規約が求める、出典と編集・加工したことの記載を兼ねている

## 用意するもの

- **PowerPoint**（WSL から。行数の計測と PDF の書き出しに使う）：無ければ作り直さずに報告する（LibreOffice では折り返しが PowerPoint と異なり、公開する画像にならない）
- **HGP創英角ﾎﾟｯﾌﾟ体の字幅表**（`kenpo.pop.picture`）：無ければ描画が停止して `make_widths.py` を案内するので、それに従う
- **pikslide**（三権分立の図を描画し直すときだけ）

## 手順

```bash
REPO=<リポジトリのパス>
R=$REPO/scripts/run
M=$REPO/examples/make_images.py
T=$(mktemp -d /tmp/kasumigaseki-examples.XXXXXX)
cp "$REPO"/examples/kenpo.* "$T/"      # YAML と三権分立の図
cd "$T"
```

4 本（`picture`・`oval.picture`・`pop.picture`・`columns`）のそれぞれで、`B=kenpo.<型>` として実行する。picture の 3 本では、先に `$R figures.py crop $B.yaml` で図を `$B.figures/` に用意する。

1. `$R render_mandala.py $B.yaml $B.pptx`。`✗` が出たら止めて報告する（完成例は収まる状態で保存してある。YAML の修正が要るなら、それは別の作業として相談する）。「PowerPoint で計測できなかった段落」が出たら（PowerPoint の呼び出しが RPC のエラーで失敗したとき）、もう一度実行する
2. `$R to_pdf.py $B.pptx`。「（PowerPoint）」と出ることを確かめる。LibreOffice になったら、もう一度実行する
3. `$R $M $B.yaml` で、`images/kenpo.<型>.png` に取り込む

## 確認と後始末

- 取り込んだ 4 枚を Read で確認する：文字のはみ出し・箱の重なり、強調した 4 項目（太い枠または濃い楕円・赤の見出し）、picture の 3 枚の三権分立の図、下端の出典
- 前の画像（`git show HEAD:images/<名前>.png`）と見比べ、違いが今回の変更で説明できるものだけであることを確かめる。説明できない違いがあれば、取り込んだ画像を `git restore images/` で戻して報告する
- 終わったら `$T` を削除する
- 報告：作り直した画像、前の画像との違い、残った懸念点
