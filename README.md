<h1 align="center">
  <a href="https://torimaro-q.github.io/Arcanula/" target="_blank" title="Arcanula Playground">
    <picture>
      <source media="(prefers-color-scheme: dark)" srcset="docs/brand/arcanula-header.png">
      <img src="docs/brand/arcanula-header-light.png" alt="Arcanula — Where Formulas Become Spells" width="100%">
    </picture>
  </a>
</h1>

<p align="center">
  <a href="https://torimaro-q.github.io/Arcanula/" target="_blank"><strong>Arcanula Playground</strong></a> ·
  <a href="#english">English</a> · <a href="#日本語">日本語</a>
</p>

**In Excel, every function is a truth. Every formula is a mantra that brings it to light.**<br>
Inscribe `=SUM(A1:A3)` in a cell. Press **Enter** to seal the spell. Three rays of blue light converge on a single answer.

**関数は、Excel を律する真理。数式は、その真理を顕す真言。**<br>
セルに `=SUM(A1:A3)` と記し、**Enter** で印を結ぶ。三筋の青い光が、ひとつの答えに帰す。

<!-- demos:start -->

| **SUM** · [`effect.converge`](ShaderLibrary/shaders/effects/converge.frag) | **IF** · [`effect.lightning`](ShaderLibrary/shaders/effects/lightning.frag) |
| --- | --- |
| ![SUM — Blue light flows from the referenced cells to the result / 参照セルから集まる青い光](docs/sum-convergence.webp) | ![IF — Yellow lightning strikes from the cell that controls the branch / 条件セルから走る黄色い電撃](docs/if-branches.webp) |

<details>
<summary>More demos (30) / ほかの関数デモを見る（30件）</summary>

| **AVERAGE** · [`effect.mean`](ShaderLibrary/shaders/effects/mean.frag) | **MAX** · [`effect.ripple`](ShaderLibrary/shaders/effects/ripple.frag) |
| --- | --- |
| ![AVERAGE — Green waves travel from the referenced cells to the result / 参照セルから届く緑の波](docs/demos/average.webp) | ![MAX — Ripples spread from the result cell / 結果セルから広がる波紋](docs/demos/max.webp) |

| **MIN** · [`effect.frost`](ShaderLibrary/shaders/effects/frost.frag) | **ABS** · [`effect.mirror`](ShaderLibrary/shaders/effects/mirror.frag) |
| --- | --- |
| ![MIN — Ice crystals converge from the referenced cells / 参照セルから集まる氷の結晶](docs/demos/min.webp) | ![ABS — Violet flashes meet from opposite sides / 左右から重なる紫の閃光](docs/demos/abs.webp) |

| **ROUND** · [`effect.orbit`](ShaderLibrary/shaders/effects/orbit.frag) | **SQRT** · [`effect.radical`](ShaderLibrary/shaders/effects/radical.frag) |
| --- | --- |
| ![ROUND — Amber light sweeps around a dial / 目盛りを巡る琥珀色の光](docs/demos/round.webp) | ![SQRT — Jade squares spin and unfold / 回転しながら開く翡翠色の正方形](docs/demos/sqrt.webp) |

| **COUNT** · [`effect.tally`](ShaderLibrary/shaders/effects/tally.frag) | **COUNTA** · [`effect.constellation`](ShaderLibrary/shaders/effects/constellation.frag) |
| --- | --- |
| ![COUNT — Amber sparks fly to the result one by one / 結果セルへ順に飛び込む琥珀色の火花](docs/demos/count.webp) | ![COUNTA — Pink stars light up the references and form a constellation / 参照セルに灯る桃色の星を結んだ星座](docs/demos/counta.webp) |

| **COUNTIF** · [`effect.reticle`](ShaderLibrary/shaders/effects/reticle.frag) | **COUNTIFS** · [`effect.lattice`](ShaderLibrary/shaders/effects/lattice.frag) |
| --- | --- |
| ![COUNTIF — Turquoise rings close around the references and focus on the result / 参照セルと結果セルに焦点を合わせる青緑の照準](docs/demos/countif.webp) | ![COUNTIFS — Violet lines cross to form a diamond lattice / 紫の光が交差して生まれるひし形の格子](docs/demos/countifs.webp) |

| **SUMIF** · [`effect.funnel`](ShaderLibrary/shaders/effects/funnel.frag) | **SUMIFS** · [`effect.braid`](ShaderLibrary/shaders/effects/braid.frag) |
| --- | --- |
| ![SUMIF — Embers stream from the references through a ring of fire / 参照セルから炎の輪をくぐって集まる火の粉](docs/demos/sumif.webp) | ![SUMIFS — Two luminous strands intertwine at the result / 結果セルで絡み合う二筋の光](docs/demos/sumifs.webp) |

| **VLOOKUP** · [`effect.scan`](ShaderLibrary/shaders/effects/scan.frag) | **XLOOKUP** · [`effect.compass`](ShaderLibrary/shaders/effects/compass.frag) |
| --- | --- |
| ![VLOOKUP — Blue brackets scan down the referenced cells / 参照セルを上から下になぞる青い光の枠](docs/demos/vlookup.webp) | ![XLOOKUP — Four points of a compass align around the result / 結果セルを囲んで向きをそろえる羅針盤の針](docs/demos/xlookup.webp) |

| **IFERROR** · [`effect.shield`](ShaderLibrary/shaders/effects/shield.frag) | **LEN** · [`effect.ruler`](ShaderLibrary/shaders/effects/ruler.frag) |
| --- | --- |
| ![IFERROR — A green shield unfolds over the result / 結果セルを守る緑の盾](docs/demos/iferror.webp) | ![LEN — A luminous ruler extends in both directions / 左右に伸びる光のものさし](docs/demos/len.webp) |

| **PRODUCT** · [`effect.crossfire`](ShaderLibrary/shaders/effects/crossfire.frag) | **POWER** · [`effect.nova`](ShaderLibrary/shaders/effects/nova.frag) |
| --- | --- |
| ![PRODUCT — Spinning multiplication signs fly from the inputs and merge at the result / 参照セルから回転する掛け算の記号が飛び、結果セルで重なる](docs/demos/product.webp) | ![POWER — A glowing core erupts into a crown of golden rays / 光を蓄えた核から金色の光線が放射状に伸びる](docs/demos/power.webp) |

| **MOD** · [`effect.remainder`](ShaderLibrary/shaders/effects/remainder.frag) | **ROUNDUP** · [`effect.ascent`](ShaderLibrary/shaders/effects/ascent.frag) |
| --- | --- |
| ![MOD — One bead leaves a spinning ring and comes to rest at the center / 回転する数珠から光の粒が一つ外れ、中央に残る](docs/demos/mod.webp) | ![ROUNDUP — Three emerald chevrons rise in formation / 翡翠色の山形の光が三段に連なって上昇する](docs/demos/roundup.webp) |

| **ROUNDDOWN** · [`effect.descent`](ShaderLibrary/shaders/effects/descent.frag) | **INDEX** · [`effect.coordinates`](ShaderLibrary/shaders/effects/coordinates.frag) |
| --- | --- |
| ![ROUNDDOWN — A falling indigo crystal lands in a pair of ripples / 藍色の結晶が落ち、着地とともに二重の波紋が広がる](docs/demos/rounddown.webp) | ![INDEX — Blue row and column guides intersect at the result / 参照セルの四隅が光り、行と列を示す青い線が結果セルで交差する](docs/demos/index.webp) |

| **MATCH** · [`effect.echo`](ShaderLibrary/shaders/effects/echo.frag) | **AND** · [`effect.intersection`](ShaderLibrary/shaders/effects/intersection.frag) |
| --- | --- |
| ![MATCH — Violet pulses sweep the references as a magnifying glass takes shape / 参照セルに紫の波紋が順番に広がり、結果セルに虫眼鏡が浮かぶ](docs/demos/match.webp) | ![AND — The overlap of two green rings lights up / 緑の輪が左右から近づき、重なる部分が輝く](docs/demos/and.webp) |

| **OR** · [`effect.fork`](ShaderLibrary/shaders/effects/fork.frag) | **NOT** · [`effect.eclipse`](ShaderLibrary/shaders/effects/eclipse.frag) |
| --- | --- |
| ![OR — Amber pulses meet at a fork of light / 参照セルから届く琥珀色の光が Y 字の分岐点で合流する](docs/demos/or.webp) | ![NOT — A passing shadow flips a golden crescent from one side to the other / 影が円盤を横切り、金色の三日月が左右反転する](docs/demos/not.webp) |

| **LEFT** · [`effect.westwind`](ShaderLibrary/shaders/effects/westwind.frag) | **RIGHT** · [`effect.eastwind`](ShaderLibrary/shaders/effects/eastwind.frag) |
| --- | --- |
| ![LEFT — A turquoise feather sweeps to the left / 青緑色の光の羽が左へ飛ぶ](docs/demos/left.webp) | ![RIGHT — A fiery arrow streaks right with a trail of sparks / 火花を引く朱色の矢が右へ飛ぶ](docs/demos/right.webp) |

| **MID** · [`effect.slice`](ShaderLibrary/shaders/effects/slice.frag) | **TEXTJOIN** · [`effect.chain`](ShaderLibrary/shaders/effects/chain.frag) |
| --- | --- |
| ![MID — Two pink blades isolate the center of a diamond ribbon / 桃色の刃が左右から寄り、ひし形を連ねた帯の中央を切り出す](docs/demos/mid.webp) | ![TEXTJOIN — Golden chains extend from the references and link at the result / 参照セルから金の鎖が伸び、結果セルで二つの輪がつながる](docs/demos/textjoin.webp) |

</details>

<!-- demos:end -->

These previews use the bundled shaders on a simulated worksheet, with text drawn by Cairo. When `IF` switches branches, blue light gives way to green waves. The spell name stays **ISUAGE**.

同梱のシェーダーを模擬シートに重ねたプレビューです。文字は Cairo で描いています。`IF` の分岐が切り替わると、青い光が緑の波に変わります。魔法名は **ISUAGE** のままです。

## English

Arcanula uses VBA and OpenGL to show how Excel formulas connect cells. As you edit or recalculate a formula, effects trace references and highlight the active `IF` branch on the worksheet. Power Query loads GLSL shaders, function mappings and playback settings into the workbook's Data Model.

Preview effects in [Arcanula Playground](https://torimaro-q.github.io/Arcanula/), edit the GLSL and download a `.frag` file. The page uses WebGL 2 and loads the current shader library from GitHub. Links created with **Share** include your edits.

### Safety and disclaimer

> [!WARNING]
> **Save your work and close other workbooks before running Arcanula.** Use a test workbook without important data.
>
> Arcanula's [VBA rendering code](src/Graphics/OpenGL/OpenGL4.cls) calls OpenGL functions through [`DispCallFunc`](https://learn.microsoft.com/en-us/windows/win32/api/oleauto/nf-oleauto-dispcallfunc) inside the Excel process. An invalid function pointer or a graphics driver issue could cause Excel to freeze or crash. You could lose unsaved changes in any workbook open in the same Excel instance.

Use only macros and shader libraries from sources you trust. If a library update fails, the Data Model may be partially updated. Retry the update and wait for it to succeed before saving the workbook.

Arcanula is provided as is, without warranty. See the [MIT License](LICENSE) for the full disclaimer of warranty and limitation of liability.

### Quick start

You'll need desktop Excel for Windows with VBA, Power Query and the Data Model, plus PowerShell and a graphics driver that supports the OpenGL 4.3 compatibility profile.

#### 1. Build the workbook

In **File → Options → Trust Center → Trust Center Settings → Macro Settings**, enable **Trust access to the VBA project object model** for the build. Open PowerShell in the repository root and run these commands.

```powershell
.\build.ps1 -WhatIf
.\build.ps1 -Verbose
```

The first command lists the VBA components without starting Excel. The second creates `Arcanula.xlsm`. Restore the original Trust Center setting after the build, even if it fails.

- If the workbook already exists, add `-OutputPath .\ArcanulaDev.xlsm` to the second command to create a new workbook under a different name.
- Keep [ShaderLibrary/](ShaderLibrary/) beside the workbook for the first load. If you build in another folder, copy the whole directory there.
- If the build fails, check the build log at `$env:TEMP\Arcanula-build.log`.

#### 2. Start rendering

1. Open the workbook, press **Alt + F8** and run `OpenArcanula` to open the store. Arcanula waits for you to start loading or rendering.
2. On first use, check the library location and choose **OK**. Arcanula sets up the queries and Power Query loads the library. If you choose **Cancel**, you can load it later with **Update library**.
3. When the list of functions and shaders appears, choose **Start rendering**. Save the workbook to reuse the loaded data next time.

#### 3. Switch branches with IF

Keep A1 through D5 in view. Enter these values and leave A2 and A3 blank.

| Row | A | B | C |
| --- | --- | --- | --- |
| 1 | 1 | 10 | 6 |
| 2 | | 20 | 15 |
| 3 | | 15 | 9 |

Enter this formula in D5.

```excel
=IF(A1>0,SUM(B1:B3),AVERAGE(C1:C3))
```

- With **A1 set to 1**, D5 shows **45**. Yellow lightning from A1 meets blue light from B1:B3 at D5.
- Change **A1 to -1** and D5 shows **10**. The lightning remains, and green waves from C1:C3 replace the blue light. Press **F9** if calculation is set to manual.

To stop, press **Alt + F8** and run `StopArcanula`. To resume, run `OpenArcanula` and choose **Start rendering**.

### Spell names

Arcanula [builds each name](Concept.md#魔法名の生成規則) from the functions in the order they appear in the full formula. The example above always reads `IF → SUM → AVERAGE`, so either branch casts **ISUAGE**.

| Formula | Spell |
| --- | --- |
| `=ABS(ROUND(-12.76,1))` | **ABOUND** |
| `=ABS(SQRT(81))` | **ABERT** |
| `=SUM(SUM(SUM(A1:A3)))` | **SUUUM** |

In the store, set **Spell names** to `Composite` for formulas with multiple function calls (the default), `All` to include single functions, or `Off` to hide names. While rendering, run `OpenDebugForm` to change the setting for the next spell.

### Functions and effects

Arcanula watches visible cells in this workbook whose formulas start with a registered function. It reacts when you enter a formula, a result changes, or an `IF` switches branches. By default, up to five effects play at once.

To give another function an existing effect, [edit the mapping](ShaderLibrary/powerquery/README.md#publishing-worksheet-effects) in [effect-mappings.json](ShaderLibrary/effect-mappings.json). Choose **Update library** and then **Start rendering**. The change takes effect without rebuilding the workbook.

| To change | Edit |
| --- | --- |
| Shader sources, resource profiles and preview descriptions | [manifest.json](ShaderLibrary/manifest.json) |
| Shared vertex shaders and resources | [resource-profiles.json](ShaderLibrary/resource-profiles.json) |
| Simultaneous effects, playback timing, spell name fades and margins around source cells | [render-settings.json](ShaderLibrary/render-settings.json) |
| Demo inputs, branches, spell names and display order | [examples.json](tools/demos/examples.json) |

### Try your own effects

1. Clone this repository. In `OpenArcanula`, choose **Browse...** and select the clone or its `ShaderLibrary` folder. If the first-run prompt points elsewhere, choose **Cancel** first.
2. Ask Codex in that clone to use the [Arcanula effects skill](skills/arcanula-effects/SKILL.md). For example, “Give MEDIAN a trail of golden sparks that spirals into the result cell.”
3. Choose **Update library** → **Start rendering**. Put numbers in A1:A3 and enter `=MEDIAN(A1:A3)` in D5. Repeat the update after editing the files.

With the shared vertex shader, a new effect needs one `.frag` file and entries in `manifest.json` and `effect-mappings.json`. To switch back, select **GitHub** (or **Published URL**) under **Library source** and update again. Save the workbook to keep the selected source.

### Development

- Run `OpenDebugForm` to [preview individual shaders and inspect queries](ShaderLibrary/powerquery/README.md#manual-setup).
- [Worksheet effects](src/Plugins/Effect/) and [spell names](src/Plugins/SpellName/) are separate plugins. Use [`PluginManager.SetEnabled`](Concept.md#共通契約とライフサイクル) to toggle `EffectPlugin` while monitoring continues. See the [source tree](Concept.md#ソースの配置) for shared components.
- [The Python demo generator](tools/demos/) reads the same function mappings as Excel. [Check function demos](.github/workflows/function-demos.yml) verifies the gallery and WebP files on relevant pull requests to `main`.

Run these [checks](Tests/) without Excel to verify VBA names, event bindings, query references, shader files and function mappings.

```powershell
.\Tests\Test-VbaNames.ps1
.\Tests\Test-EffectMappings.ps1
```

[GitHub Actions](.github/workflows/checks.yml) also runs these checks and both build configurations with `-WhatIf` on pull requests and pushes to `main`. It flags committed `.xlsm` workbooks and Office owner files (`~$…`).

If the demos are out of date, the `demos` job fails and publishes `function-demos.patch` under **Artifacts** for 7 days. Download it from your PR's latest run and save it next to the repository folder. On your PR branch, review the file list before applying the patch. Only `README.md` and demo images under `docs/` should change.

```sh
git apply --stat ../function-demos.patch
git apply --index --include=README.md --include='docs/*.webp' ../function-demos.patch
git diff --cached --stat
```

Review the staged changes, then commit and push them to the same PR. To regenerate locally with the workflow's Linux dependencies, run `python3 -B tools/demos/generate.py`.

[Power Query setup](ShaderLibrary/powerquery/README.md) · [Design (JA)](Concept.md) · [Class diagram (JA)](docs/ClassDiagram.md) · [Excel checks (JA)](Concept.md#windows-版-excel-での確認項目) · [Brand assets](docs/brand/)

---

## 日本語

Arcanula は VBA と OpenGL を使って、Excel の数式でつながるセルの関係をシート上に描きます。数式の入力や再計算に応じて、参照元や `IF` で選ばれた分岐を光や波で示します。Power Query が GLSL シェーダー、関数の対応表、描画設定をブックのデータモデルに読み込みます。

[Arcanula Playground](https://torimaro-q.github.io/Arcanula/) では、GitHub 上の最新の魔法を WebGL 2 対応ブラウザーで試せます。GLSL を編集し、描画を確認して `.frag` を保存できます。**Share** で作成したリンクには編集内容も含まれます。

### 実行前の注意と免責事項

> [!WARNING]
> **実行前に作業内容を保存し、ほかのブックを閉じてください。** 重要なデータを含まないテスト用ブックでお試しください。
>
> Arcanula の[描画処理](src/Graphics/OpenGL/OpenGL4.cls)では、Excel のプロセス内で VBA から [`DispCallFunc`](https://learn.microsoft.com/ja-jp/windows/win32/api/oleauto/nf-oleauto-dispcallfunc) を使って OpenGL 関数を呼び出します。関数ポインターの誤りやグラフィックスドライバーの不具合で、Excel が応答しなくなったり、異常終了したりすることがあります。その場合、同じ Excel で開いているほかのブックでも、未保存の変更が失われるおそれがあります。

マクロとシェーダーライブラリは、信頼できる配布元のものだけを使用してください。ライブラリの更新に失敗すると、データモデルの一部だけが更新されている場合があります。再試行して更新に成功してからブックを保存してください。

Arcanula は現状のまま、無保証で提供されます。保証の否認と損害に対する責任の制限については、[MIT ライセンス](LICENSE)の全文をご確認ください。

### ローカルで試す

Windows 版のデスクトップ Excel（VBA、Power Query、データモデル）、PowerShell、OpenGL 対応のグラフィックス環境を使用します。描画時には OpenGL 4.3 の互換プロファイルを要求します。

#### 1. ブックを作る

Excel のトラスト センターで、ビルド中だけ「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にします。

リポジトリのルートで PowerShell を開き、次の順に実行します。`-WhatIf` では Excel を起動せずに取り込み対象を確認できます。

```powershell
.\build.ps1 -WhatIf
.\build.ps1 -Verbose
```

既定の出力先は `Arcanula.xlsm` です。既にある場合は、2 行目に `-OutputPath .\ArcanulaDev.xlsm` を付けて別名で作成できます。初回の読み込みではブックと同じ場所にある [ShaderLibrary/](ShaderLibrary/) を使います。**ブックを別のフォルダーに作る場合は、初回起動前に `ShaderLibrary` もそこへコピーしてください。**

ビルドの成否にかかわらず、トラスト センターの設定を元に戻します。失敗した場合は `$env:TEMP\Arcanula-build.log` を確認してください。

#### 2. 描画を開始する

1. 作成したブックを開き、**Alt + F8** から `OpenArcanula` を実行してストアを開きます。ブックを開いただけでは取得も描画も始まりません。
2. 初回は取得先を確認し、**OK** を押します。Arcanula がクエリを登録し、Power Query がデータを読み込みます。**キャンセル** を選んだ場合は、後から **Update library** で読み込めます。
3. 関数とシェーダーの一覧が表示されたら **Start rendering** を押します。ブックを保存すると、次回は読み込み済みのデータを使えます。

#### 3. IF の分岐を切り替える

A1 から D5 が同じ画面に収まるようにして、次の表の値を入力します。

| 行 | A | B | C |
| --- | --- | --- | --- |
| 1 | 1 | 10 | 6 |
| 2 | | 20 | 15 |
| 3 | | 15 | 9 |

D5 に次の数式を入力します。

```excel
=IF(A1>0,SUM(B1:B3),AVERAGE(C1:C3))
```

- **A1 が 1 のとき**、D5 は **45** になります。A1 からの黄色い電撃と、B1:B3 からの青い光が D5 に集まります。
- **A1 を -1 に変えると**、D5 は **10** になります。電撃に重なる演出が C1:C3 からの緑の波に切り替わります。手動計算の場合は **F9** を押します。

停止するには **Alt + F8** から `StopArcanula` を実行します。再開は `OpenArcanula` → **Start rendering** です。

### 魔法名

ストアの **Spell names** で、複合式だけに表示する `Composite`（初期値）、単独の関数にも表示する `All`、非表示の `Off` を選べます。監視中は `OpenDebugForm` から次の発動に反映できます。

魔法名は[数式全体に出てくる関数の並び](Concept.md#魔法名の生成規則)で決まります。上の例では、どちらの分岐でも `IF → SUM → AVERAGE` の順に読むため、魔法名は **ISUAGE** です。次の式も試せます。

| 数式 | 魔法名 |
| --- | --- |
| `=ABS(ROUND(-12.76,1))` | **ABOUND** |
| `=ABS(SQRT(81))` | **ABERT** |
| `=SUM(SUM(SUM(A1:A3)))` | **SUUUM** |

### 関数とエフェクト

VBA が数式の入力、計算結果の変化、`IF` の分岐の切り替わりを検出し、OpenGL で既定では一度に最大 5 件のエフェクトを描きます。監視対象は、このブックの表示範囲内で、数式の先頭が登録済みの関数になっているセルです。

既存のエフェクトを別の関数に割り当てるには、[関数の追加手順](ShaderLibrary/powerquery/README.md#publishing-worksheet-effects)に沿って [effect-mappings.json](ShaderLibrary/effect-mappings.json) を編集し、**Update library** → **Start rendering** で反映します。ブックの再ビルドは不要です。

README の関数デモもこの対応表から生成します。関連ファイルを変更した `main` 向けのプルリクエストでは、[Check function demos](.github/workflows/function-demos.yml) が WebP と一覧を検証します。

| 変更したい内容 | 編集するファイル |
| --- | --- |
| シェーダーと画像の説明文 | [manifest.json](ShaderLibrary/manifest.json) の `resourceProfile`、`fragment`、`stages`、`description` |
| 共通の vertex とリソース定義 | [resource-profiles.json](ShaderLibrary/resource-profiles.json) |
| 同時発動数、再生時間、魔法名のフェード、参照点の余白 | [render-settings.json](ShaderLibrary/render-settings.json) |
| デモの入力例、分岐、魔法名、掲載順 | [examples.json](tools/demos/examples.json) |

### 自分のエフェクトを試す

1. このリポジトリをクローンします。`OpenArcanula` でストアを開き、**Browse...** からクローンのルートか `ShaderLibrary` を選びます。初回の確認が別の取得先を示していたら、先に**キャンセル**を選びます。
2. クローンで Codex を開き、[関数エフェクト用 Skill](skills/arcanula-effects/SKILL.md) を使って、例えば「MEDIAN に、金色の火花がらせんを描きながら結果セルに集まる演出を追加して」と依頼します。
3. **Update library** → **Start rendering** を押し、A1:A3 に数値を入れて、D5 に `=MEDIAN(A1:A3)` と入力します。ファイルを編集したら、もう一度ストアで更新します。

共通の頂点シェーダーを使えば、新しい演出に必要なのは `.frag` 1 本と `manifest.json`、`effect-mappings.json` の編集だけです。配布版に戻すには **Library source** で **GitHub**（独自の配布先なら **Published URL**）を選んで更新します。ブックを保存すると取得先も残ります。

### 開発

- `OpenDebugForm` で開発用の画面を開き、[個別のシェーダーやクエリを確認](ShaderLibrary/powerquery/README.md#manual-setup)できます。
- [src/](src/) では[関数エフェクト](src/Plugins/Effect/)と[魔法名](src/Plugins/SpellName/)をプラグインごとにまとめています。共通機能の場所は[フォルダー一覧](Concept.md#ソースの配置)を参照してください。
- 関数エフェクトは `EffectPlugin` が担当します。[`PluginManager.SetEnabled`](Concept.md#共通契約とライフサイクル) を使うと、数式の監視を続けたまま描画だけを切り替えられます。
- [tools/demos/](tools/demos/) に模擬シートを描画する Python スクリプトがあります。
- [Tests/](Tests/) に VBA とデモ生成のテストがあります。次のコマンドで、Excel を起動せずに VBA の名前・イベント配線、マニフェストが参照するファイル、関数の対応表を検査できます。

```powershell
.\Tests\Test-VbaNames.ps1
.\Tests\Test-EffectMappings.ps1
```

[GitHub Actions](.github/workflows/checks.yml) では、プルリクエストと `main` への push 時に上の検査と開発用・配布用の `-WhatIf` を実行します。`.xlsm` や Excel の一時ファイル（`~$…`）が Git に含まれている場合も検出します。

デモに差分があると、`demos` ジョブは `function-demos.patch` を **Artifacts** に 7 日間保存してから失敗します。自分の PR の最新の実行結果からパッチをダウンロードし、リポジトリのフォルダーと同じ階層に保存します。PR のブランチで最初のコマンドを実行し、対象が `README.md` と `docs/` 配下のデモ画像だけであることを確認してから適用します。

```sh
git apply --stat ../function-demos.patch
git apply --index --include=README.md --include='docs/*.webp' ../function-demos.patch
git diff --cached --stat
```

ステージした変更を確認し、同じ PR のブランチにコミットして push します。ワークフローと同じ Linux の依存ライブラリがあれば、`python3 -B tools/demos/generate.py` でローカルでも再生成できます。

[基本設計](Concept.md) · [クラス図](docs/ClassDiagram.md) · [Windows 版 Excel での確認項目](Concept.md#windows-版-excel-での確認項目) · [Power Query の手動設定](ShaderLibrary/powerquery/README.md) · [ロゴとヘッダー](docs/brand/)

## Credits / クレジット

- **Author** — [torimaro-q](https://github.com/torimaro-q)
- **AI-assisted development** — [OpenAI Codex](https://openai.com/codex/)

## License / ライセンス

[MIT License](LICENSE)
