# 完成例の画像を作り直す

Claude への指示書。`examples/seicho_senryaku.*.yaml` の 4 本を描画し直し、`images/seicho_senryaku.*.png` を置き換える。描画が変わる変更をしたとき・完成例の YAML を修正したときに使う（「examples/make_images.md に従って完成例の画像を作り直して」と依頼する）。

- 作業はすべてリポジトリの外（`/tmp` の下）で行い、リポジトリには最後に画像だけを取り込む。`work/` など手元に残っているものは使わない
- picture の図は、元資料の写真の権利に配慮して、同じ大きさの枠に置き換えてから描画する（`make_images.py blank`）。切り出した図は Read で確認しない（すぐに枠で上書きする）
- 取り込み（`make_images.py import`）は、図が 1 つでも枠でなければ停止する

## 用意するもの

- **元資料の PDF 7 本**：手順の中で、下表の URL からダウンロードする。取得できなければ、ユーザーにブラウザで保存してもらい、置き場所を確認する

  | ファイル | URL |
  |---|---|
  | `shiryou1.pdf`・`shiryou3.pdf`・`shiryou4.pdf`・`shiryou5.pdf`・`shiryou7.pdf` | `https://www.cas.go.jp/jp/seisaku/nipponseichosenryaku/kaigi/dai7/shiryouN.pdf`（[議事次第](https://www.cas.go.jp/jp/seisaku/nipponseichosenryaku/kaigi/dai7/gijishidai.html)から） |
  | `20260721_honbun.pdf`・`20260624_honbun.pdf` | `https://www.cas.go.jp/jp/seisaku/chiikimirai/pdf/<ファイル名>`（[地域未来戦略](https://www.cas.go.jp/jp/seisaku/chiikimirai/)から） |

- **PowerPoint**（WSL から。行数の計測と PDF の書き出しに使う）：無ければ作り直さずに報告する（LibreOffice では折り返しが PowerPoint と異なり、公開する画像にならない）
- **HGP創英角ﾎﾟｯﾌﾟ体の字幅表**（`seicho_senryaku.pop.picture`）：無ければ描画が停止して `make_widths.py` を案内するので、それに従う

## 手順

```bash
REPO=<リポジトリのパス>
R=$REPO/scripts/run
M=$REPO/examples/make_images.py
T=$(mktemp -d /tmp/kasumigaseki-examples.XXXXXX)
mkdir -p "$T/work/資料"
for f in shiryou1 shiryou3 shiryou4 shiryou5 shiryou7; do
  curl -fsSL -o "$T/work/資料/$f.pdf" "https://www.cas.go.jp/jp/seisaku/nipponseichosenryaku/kaigi/dai7/$f.pdf"
done
for f in 20260721_honbun 20260624_honbun; do
  curl -fsSL -o "$T/work/資料/$f.pdf" "https://www.cas.go.jp/jp/seisaku/chiikimirai/pdf/$f.pdf"
done
# 取得できなかったら、ユーザーがブラウザで保存したものを複写する: cp <置き場所>/*.pdf "$T/work/資料/"
cp "$REPO"/examples/seicho_senryaku.*.yaml "$T/work/"
cd "$T"    # 完成例の材料のパス（work/資料/…）は作業ディレクトリからの相対
```

4 本（`picture`・`oval.picture`・`pop.picture`・`columns`）のそれぞれで、`Y=work/seicho_senryaku.<型>.yaml`、`B=work/seicho_senryaku.<型>` として実行する。

1. picture の 3 本だけ：`$R figures.py crop $Y` で図を切り出し、`$R $M blank $Y` で同じ大きさの枠に置き換える
2. `$R render_mandala.py $Y $B.pptx`。`✗` が出たら止めて報告する（完成例は収まる状態で保存してある。YAML の修正が要るなら、それは別の作業として相談する）
3. `$R to_pdf.py $B.pptx`。「（PowerPoint）」と出ることを確かめる
4. `$R $M import $Y` で、`images/seicho_senryaku.<型>.png` に取り込む

## 確認と後始末

- 取り込んだ 4 枚を Read で確認する：文字のはみ出し・箱の重なり、図がすべて枠になっていること、下端の出典
- 前の画像（`git show HEAD:images/<名前>.png`）と見比べ、違いが今回の変更で説明できるものだけであることを確かめる。説明できない違いがあれば、取り込んだ画像を `git restore images/` で戻して報告する
- 終わったら `$T` を削除する（元資料の写しが残るため）
- 報告：作り直した画像、前の画像との違い、残った懸念点
