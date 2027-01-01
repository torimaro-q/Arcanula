---
name: arcanula-effects
description: Arcanula の Excel 関数にシート上の演出を割り当てる。既存エフェクトの再利用、新しい GLSL シェーダーの作成、ローカルの ShaderLibrary の検証やプレビューを頼まれたときに使う。
---

# Arcanula の関数エフェクト

作業対象の Arcanula クローンで `ShaderLibrary/manifest.json` と `ShaderLibrary/effect-mappings.json` を探す。以下はリポジトリのルートを基準にする。Excel が計算できる関数に演出を割り当てる。新しい計算関数の実装や、Excel の値を読み出す新規 Uniform の追加は別の作業になる。

## 変更範囲を決める

- 既存の演出を使うときは `ShaderLibrary/effect-mappings.json` に `{"FunctionName":"MEDIAN","ShaderID":"effect.converge"}` のような行を追加する。`Range.Formula` の英語名を使い、前後の空白と大小文字を無視して一意にする。既に登録済みなら対象行を更新する。
- 新しい演出を作るときは `ShaderLibrary/shaders/effects/` に .frag を置き、`manifest.json` の `shaders` に一意の ID で追加してから関数に割り当てる。既存 ID を共有する関数の一部だけを変えたいときは、専用の ID とファイルを分ける。GLSL と JSON は UTF-8 で保存し、ソースパスはライブラリからの相対パスを使う。
- 試作は原則として GLSL と JSON の変更だけで完結させる。生成済みギャラリーを更新するのは、関数を正式に追加するとき、または更新を明示的に依頼されたときに限る。
- 開発者が明示的に依頼した場合を除き、ブック、VBA、Power Query は変更しない。

## デモと Playground の連携

- 関数を正式に追加するときは、既存の演出を再利用する場合も、README のデモと Playground が共有する [examples.json](../../tools/demos/examples.json) に例を登録する。キーは `FunctionName` を大文字にしたものを使う。
- 引数は `args`（数式全体なら `formula`）、入力値は `input`（A1 のみ）または `cells`、計算結果は `result` に指定する。参照元の演出が分かるようにセル参照を優先し、入力は A1:E7 のうち結果セル D5 を除く範囲に置く。

```json
{
  "MEDIAN": {"args": "A1:A3", "cells": {"A1": 10, "A2": 20, "A3": 15}, "result": 15}
}
```

## シート描画の契約

同梱の `effect.converge` と同じく、共通の頂点シェーダーを使う場合は `resourceProfile` と `fragment` を指定する。独自の .vert を使う場合は `fragment` の代わりに `stages` で vertex と fragment を各 1 件指定する。

```json
{
  "id": "effect.spiral",
  "name": "Spiral sparks",
  "description": "Golden sparks spiral into the result / らせんを描きながら結果セルに集まる金色の火花",
  "category": "effect",
  "type": "program",
  "resourceProfile": "worksheetWithSources",
  "fragment": "shaders/effects/spiral.frag"
}
```

- この例では `effect-mappings.json` に `{"FunctionName":"MEDIAN","ShaderID":"effect.spiral"}` を追加する。`description` は README のデモ用。
- `ShaderLibrary/shaders/effects/` の `ripple.frag` や `converge.frag` を手本にする。GLSL 1.20 を基本にし、`ShaderLibrary/resource-profiles.json` の Uniform 名をそろえる。結果セルだけなら `worksheet`、参照元から描くなら `worksheetWithSources` を選ぶ。
- `uOrigin` と `uSources` は左下原点のピクセル座標。`uProgress` は 0～1。参照点を使う場合は `uniform int uSourceCount;` と `uniform vec2 uSources[32];` を組にし、参照点が 0 件でも結果セルだけで演出が成立するようにする。参照点数は表示可能なセル数で、関数の計算結果とは独立している。
- `uSheetMode` を実際の出力で使い、リンク時の最適化で消えないようにする。0 はフォーム内、1 は乗算済みアルファの発光、2 は `uSheet` から読み出した背景を含む不透明な出力。シート描画時の Uniform の設定は [SheetOverlay](../../src/Graphics/SheetOverlay.cls) を参照。
- 現行の常駐描画は Raster Program を使う。Compute Shader はライブラリに登録・閲覧できる。実行順、バッファ、同期を必要とする Compute 処理は現行の関数マッピングでは実行できない。

## 検証と試し方

1. ルートで PowerShell から `./Tests/Test-EffectMappings.ps1` を実行する。静的検査に合格しても GLSL のコンパイルとリンクは別途確認する。
2. `python3 -B tools/demos/generate.py` でデモを生成する。依存ライブラリは[デモ生成ワークフロー](../../.github/workflows/function-demos.yml)を参照。入力例がなくても生成は成功するため、WebP に意図した数式と結果が表示されることを確認する。
   - 試作やプレビューのみの場合は、編集後の `ShaderLibrary/`、`tools/demos/`、`README.md` を一時フォルダーにコピーし、そこで実行する。必要な入力例も一時コピーに追加する。
   - 正式な関数追加時はリポジトリのルートで実行し、該当する WebP と `README.md` のデモ一覧の差分を変更に含める。`python3 -B tools/demos/generate.py --check` で再生成による差分が残っていないことを確認する。ローカルで描画できない場合は [README の開発手順](../../README.md#開発)に沿って CI のパッチを使う。
3. ユーザーに、使用した関数・ID、試す数式、期待する演出、検証結果を伝える。模擬シートでの再生と Windows 版 Excel での動作確認を区別して報告する。取得先の切り替えは [README の手順](../../README.md#自分のエフェクトを試す)に従う。
4. ストアで **Browse...** から編集したクローン直下または `ShaderLibrary` を選び、**Update library** → **Start rendering**。表示中のセルに登録関数から始まる式を入力する。最初の取得先を変える場合は確認をキャンセルして先にフォルダーを選ぶ。既に設定済みなら、ファイルを保存するたびにストアで再度更新すればよい。
