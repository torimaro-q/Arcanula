# Arcanula Playground

Preview a spell on a simulated sheet, edit its GLSL and download the `.frag` for Excel. The page requires WebGL 2 and an internet connection. It reads the library directly from the `main` branch of `torimaro-q/Arcanula`.

## 魔法を試す

1. **Spellbook** で関数を選び、**Cast** で再生する。スライダーで任意の時点を確認できる。**Solo** ではシートを外し、クリックした位置から魔法を発動できる。
2. **Sheet** では空のセルを押すと結果が移動する。SUM と AVERAGE は数値の入ったセルで集計対象を選べる。IF は A1 を押すと SUM と AVERAGE が入れ替わる。数式はサンプルで、Excel の再計算や屈折表示には対応しない。
3. **Shader editor** で GLSL 1.20 を編集する。例えば SUM の `vec3(0.018, 0.23, 0.94)` を `vec3(0.94, 0.23, 0.018)` に変えて Ctrl + Enter を押すと、光の色が変わる。
4. 再読み込みすると編集内容は消える。**Export .frag** で Excel 用のソースを保存し、[ローカルコピーでの確認手順](../README.md#自分のエフェクトを試す)に沿って試す。WebGL 2 向けの変換はプレビュー時だけ行う。演算精度の違いにより、特に乱数を使う演出は Excel と見え方が異なる場合がある。

**Share** で現在の場面のリンクをコピーできる。編集内容は URL に含まれるため、非公開のコードは共有しない。信頼できる作者の変更だけを読み込む。元のシェーダーが更新されると、以前の差分を適用できないことがある。

## GitHub Pages での公開

初回は [GitHub Pages の公開元](https://docs.github.com/ja/pages/getting-started-with-github-pages/configuring-a-publishing-source-for-your-github-pages-site)を **Settings → Pages → Deploy from a branch** で `main` の `/docs` に設定して保存する。公開先のトップページは [index.html](index.html)。Playground 専用のビルドや公開ワークフローは不要。

## 関数の追加

[通常の追加手順](../ShaderLibrary/powerquery/README.md#publishing-worksheet-effects)でライブラリを `main` に反映する。ページを再読み込みすると、[関数対応表](../ShaderLibrary/effect-mappings.json)の登録順に一覧が並ぶ。GitHub のキャッシュで反映に時間がかかる場合がある。

ページは起動時に関数対応表、[マニフェスト](../ShaderLibrary/manifest.json)、[再生設定](../ShaderLibrary/render-settings.json)、[デモの入力例](../tools/demos/examples.json)を取得する。入力例のない関数は A1 を参照し、結果に `…` を表示する。選んだ場面で必要になった `.frag` だけを取得し、同じページ内で再利用する。関数ごとのページ編集やサムネイル作成は不要。
