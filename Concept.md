# Arcanula — 基本設計書

| 項目 | 内容 |
| --- | --- |
| ShaderLibrary | [0.1.0](ShaderLibrary/manifest.json) |
| 実行環境 | Microsoft Excel / VBA / OpenGL |
| ライブラリの取得 | Power Query（ローカル / HTTPS） |
| 使用言語・データ形式 | VBA / Power Query M / GLSL / JSON |

## 1. プロジェクト概要

### 1.1 コンセプト

Arcanula は、Microsoft Excel をホストとする、データ駆動型 GPU ビジュアルプラットフォームである。

数式の入力や再計算をきっかけに、参照セルと結果セルの関係をシート上に描く。例えば `SUM` は参照セルから光を集め、`IF` は条件セルから電撃を走らせる。複合式では選択された分岐の演出を重ね、式全体から生成した魔法名を結果セルのそばに表示できる。

数式の計算は Excel に任せる。VBA は関数と参照元を解析し、描画に必要な情報をプラグインに通知する。OpenGL が描画を担当する。

[ShaderLibrary](ShaderLibrary/) で GLSL、関数とシェーダーの対応表、描画設定を管理する。Power Query はストアで選んだローカルフォルダーまたは HTTPS 配布先から読み込み、ブックのデータモデルに格納する。[セットアップ手順](README.md#ローカルで試す)を参照。

### ブラウザーでの試作

[Arcanula Playground](https://torimaro-q.github.io/Arcanula/) は、GitHub Pages で `docs/` から配信するオンライン専用の静的ページである。起動時に GitHub の `main` から関数対応表、マニフェスト、再生設定、デモの入力例を直接取得する。Spellbook は関数対応表の登録順に関数名を並べ、入力例のない関数には共通のサンプルを使う。選んだ場面に必要な `.frag` だけを取得し、同じページを開いている間は再利用する。関数追加時にページの編集や再生成は不要である。Excel 側はこのページに依存しない。

ヘッダーの「Manual (JA)」から、日本語の[取扱説明書](docs/manual.html)を別タブで開ける。取扱説明書は HTML と CSS だけで動作し、シェーダーの読み込みを待たずに読める。

編集・保存の対象は GLSL 1.20 のフラグメントシェーダーとする。描画時だけ共通の頂点シェーダーを WebGL 2 用に差し替え、フラグメントを GLSL ES 3.00 に変換する。Sheet では模擬シートのセル中心を左下原点のピクセル座標で渡し、乗算済みアルファで合成する。Solo は単体プレビューに相当する。ブラウザーではサンプルの入力と分岐を扱い、Excel 本体による再計算や屈折表示は対象外とする。乱数を含む演出には描画環境によって差が出る場合がある。

### 1.2 基本方針

- VBA と GLSL を分離する。
- シェーダーの定義と関数との対応を外部の JSON で管理する。
- Excel の関数解析と GPU 描画を分離する。
- 関数エフェクト、魔法名表示、今後の追加機能を[独立したプラグイン](#プラグインの管理と依存性注入)として管理する。依存関係は `ArcanulaApplication` で組み立てる。
- Texture と SSBO を共通リソースとして扱う。
- Compute Pass と Raster Pass を統一的に管理する。
- Power Query をコンテンツの正式なインポート経路とする。
- コンテンツ更新と実行中 Runtime の状態を分離する。
- 既存の描画方式に対応するシェーダーや関数を、VBA の変更なしで追加できるようにする。

## 2. システム全体構成

### 2.1 アーキテクチャ

常駐描画に使うライブラリは、Power Query で読み込み、VBA で検証してから監視開始時にプラグインと描画サービスに渡す。

```mermaid
flowchart TD
    Source["ShaderLibrary（ローカル / HTTPS）"] --> PQ["Power Query"]
    PQ --> Model["Excel データモデル"]
    Model --> Repo["ShaderRepository"]
    Repo --> Library["ShaderLibrary（検証済み）"]
    Validator["ShaderValidator"] --> Library
    Library -->|関数の対応表| Watcher["FunctionWatcher"]
    Library -->|対応表と GLSL| Effects["EffectPlugin"]
    Library -->|描画設定| Renderer["SheetRenderer"]
```

常駐処理では `PluginManager` がプラグインの登録と有効化を担当する。実線は実装済みの発動通知と描画要求、破線は今後の拡張例を示す。

```mermaid
flowchart LR
    Excel["FunctionWatcher"] --> Form["RenderForm"] --> Dispatcher["EventDispatcher"]
    Dispatcher --> Effects["EffectPlugin"]
    Dispatcher --> Names["SpellNamePlugin"]
    Dispatcher -.-> Log["LoggerPlugin"]
    Effects --> Renderer["SheetRenderer"]
    Names --> Renderer
    Renderer --> GPU["OpenGLFrame"] --> Display["SheetOverlay"]
```

### 2.2 レイヤー構成

レイヤー | 責務
--- | ---
Content Layer | シェーダー、関数の対応表、共通リソース、描画設定の管理
Import Layer | Power Query による取得・展開
Data Layer | Excel データモデルへの格納
Management Layer | 対応表、シェーダーのソース、描画設定の検証と保持
Excel Adapter | 関数と参照元の解析、計算結果の監視、セル座標の取得
Application Layer | 発動通知、プラグインの管理、エフェクトと魔法名の描画依頼
GPU Runtime | Shader・Resource・Pipeline管理
描画バックエンド | 実装に応じた GPU 処理と表示

各レイヤーは独立させ、特定のアプリケーション機能が GPU Runtime に依存しないようにする。

## 3. GPU Runtime 設計

### 3.1 基本方針

初期の描画バックエンドは OpenGL とする。シート描画とプレビューには Raster Shader を使う。将来は Compute Pass と Raster Pass を共通の仕組みで管理する。

UserForm は共通の描画インターフェースを通じて描画バックエンドを利用する。初期の表示経路は `OpenGLFrame` を通じた OpenGL 描画とする。追加候補として、VBA 向け OSS でホストする WebView2 上の WebGL 2 を検討する。

共通インターフェースは表示面の初期化、サイズ変更、描画要求、解放から設計する。初期化の完了はイベントで通知し、描画要求には `ShaderID` と描画パラメータを渡す。各バックエンドでシェーダーのコンパイルと GPU リソースを管理し、WebView2 経路の WebGL 呼び出しは JavaScript 側で行う。 [WebView2 の非同期初期化](https://learn.microsoft.com/en-us/microsoft-edge/webview2/reference/win32/icorewebview2environment#createcorewebview2controller)

同じ `ShaderID` に対して、OpenGL 用 GLSL と WebGL 用 GLSL ES のソースを選べる構成を検討する。WebGL 2 のシェーダーステージは Vertex と Fragment で構成される。Compute Pass を使うエフェクトの対応範囲と、WebGL へ計算結果を渡す方法は検討事項とする。 [WebGL 2 仕様](https://registry.khronos.org/webgl/specs/latest/2.0/)

`OpenGL4` は OpenGL コンテキスト、シェーダーのコンパイルとリンク、テクスチャ、フレームバッファの操作を提供する。Compute Shader の実行、SSBO の読み書き、メモリバリアの API も備える。`compute.copy` は開発画面でソースを閲覧できる。関数エフェクトの実行には Raster Program を使う。

Raster Shader のプレビューでは、`DebugForm` が選択した `ShaderID` と `Stage`、描画先、発火位置を `ShaderManager.RenderPreview` に渡す。発火位置は描画欄の左上を原点とする正規化座標で表す。クリック位置、指定したシート範囲内のセル中心、既定の中央を同じ形式で扱う。

`ShaderManager` は Excel データモデルから対象の vertex と fragment の GLSL を一度に取得する。`OpenGLPass` は各描画先のシェーダーを再生開始時に1回コンパイルしてリンクし、互換プロファイルのフルスクリーンクアッドを描画する。`effect.ripple` は描画サイズと発火位置をピクセル単位で受け取り、進行度 `uProgress` に応じて波紋を描く（既定50コマ、目標60 FPS）。`render.fullscreen` など進行度を使わないシェーダーは1コマ描画する。これらの描画サンプルはGLSL 1.20で記述する。汎用 Renderer の設計時に Core Profile 向けの頂点入力を検討する。

#### シート上での合成

描画先を指定しない場合は `OpenGLFrame` にプレビューを表示する。シート上に表示する場合は、`DebugForm` が `ShaderManager.ReadRasterSources` で両ステージを取得してからフォームを隠す。Excel にフォーカスが戻った後に位置を測り、`IOpenGLTarget` を実装した `SheetOverlay` を同じ描画ループに渡す。`ExcelWindowHost.TrackSheet` がアクティブペイン内の表示矩形と発火セルの中心を求める。シートのスクロール位置は変更しない。

| 表現 | 表示経路 | 操作と制約 |
| --- | --- | --- |
| 発光・粒子 | RGBA8 の FBO に乗算済みアルファで描き、`glReadPixels` で `SheetBitmap` に読み出し、`UpdateLayeredWindow` で合成 | 下のシートにマウス入力を通す。毎コマの転送を抑えるため対象領域を絞る |
| 背景の屈折 | 開始時の表示範囲を `BitBlt` で一度だけ取得し、テクスチャとして渡す。既存の OpenGL コンテキストを一時ウィンドウに切り替えて `SwapBuffers` で表示 | 短時間の演出用。範囲内の画像は固定され、再生中はその部分のセルを直接操作できない |

両経路とも Excel が所有する一時ウィンドウを使う。`ExcelWindowHost` は前面とブックのウィンドウハンドル、対象シート、アクティブペイン番号、ズーム、ウィンドウとシート範囲の画面座標を照合する。リサイズ通知だけでは停止せず、実際の表示状態が変わった場合は再生を中断する。屈折では、画像取得後に選択やセルの内容が変わった場合も中断する。終了時は描画先とコンテキストを戻し、ウィンドウ、ビットマップ、テクスチャ、FBO を解放する。シートの値・書式・図形は変更しない。

`effect.ripple` は同じ GLSL からプレビュー、発光、屈折を選べる。シート対応の判定には有効な Uniform を使う。[シート描画の契約](skills/arcanula-effects/SKILL.md#シート描画の契約)を参照。

#### 登録した関数の常駐描画

`RenderForm` はモデルレスで起動し、`OpenGLFrame` のウィンドウと OpenGL コンテキストの作成後に [Hide](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/hide-method) で非表示にする。`ExcelWindowHost.AttachHiddenForm` は `WS_POPUP` を外し、`WS_CHILD` を付けて [SetParent](https://learn.microsoft.com/en-us/windows/win32/api/winuser/nf-winuser-setparent) で Excel を親にする。Excel の表示サイズやスクロール位置を変更しない。再生中だけ `SheetOverlay` でクリックを通す発光を重ねる。停止要求を受けたら描画ループの後処理を待って購読とコンテキストを解放する。

`RenderForm` は起動時に `ArcanulaApplication.Shaders.CurrentLibrary` を取得する。検証済みならデータモデルへの再問い合わせは発生しない。`FunctionWatcher` には対応表のキーを監視対象として渡す。`ArcanulaApplication.StartPlugins` は同じライブラリを `EffectPlugin` に渡し、ID `effect` で登録・有効化する。監視を停止するまで、このプラグインは起動時のライブラリを使う。[Windows 版 Excel での確認項目](#windows-版-excel-での確認項目)を参照。

同梱の[関数とシェーダーの対応表](ShaderLibrary/effect-mappings.json)には 32 関数を登録している。[デモ用の入力例](tools/demos/examples.json)では D5 を結果セルとして使う。

| 関数 | シェーダー | 描画 |
| --- | --- | --- |
| `SUM` | `effect.converge` | 参照セルから青い光を集め、結果セルで小さな輪を広げる |
| `IF` | `effect.lightning` | 条件セルから結果セルへ黄色い電撃を走らせる |
| `AVERAGE` | `effect.mean` | 参照セルから緑の波を送り、結果セルで波紋を広げる |
| `MAX` | `effect.ripple` | 結果セルから水色の波紋を広げる |
| `MIN` | `effect.frost` | 表示中の参照点から氷片を集め、結果セルで雪の結晶を開く |
| `ABS` | `effect.mirror` | 左右の光の棒を中央に寄せて紫色の閃光を放つ |
| `ROUND` | `effect.orbit` | 2 つの光が円形の目盛りを巡る |
| `SQRT` | `effect.radical` | 結果セルから 3 枚の正方形を回転させて広げる |
| `COUNT` | `effect.tally` | 参照セルから琥珀色の火花が順に飛び、到着するたびに輪が脈打つ |
| `COUNTA` | `effect.constellation` | 参照セルに桃色の星を灯し、点線で結果セルと結ぶ |
| `COUNTIF` | `effect.reticle` | 参照セルの照準が縮み、結果セルに青緑の照準を合わせる |
| `COUNTIFS` | `effect.lattice` | 結果セルを中心に紫の格子が広がり、交点が輝く |
| `SUMIF` | `effect.funnel` | 参照セルから火の粉が流れ込み、結果セルで炎の輪が閉じる |
| `SUMIFS` | `effect.braid` | 青と緑の光が左右から絡み合い、結果セルで一つになる |
| `VLOOKUP` | `effect.scan` | 参照セルを上から下に青い光でなぞり、結果セルを枠で囲む |
| `XLOOKUP` | `effect.compass` | 結果セルで羅針盤が回転し、四方の針が向きをそろえる |
| `IFERROR` | `effect.shield` | 結果セルに緑の盾が現れ、中央に十字が浮かぶ |
| `LEN` | `effect.ruler` | 結果セルから左右へ光の矢印と目盛りが伸びる |

`SheetOverlay` はリンク後に `uSourceCount` が有効な場合だけ、`ExcelWindowHost.FitReferencePoints` で参照セルの位置と描画範囲を求める。描画範囲が決まってから結果セルと参照セルの位置を同じ座標系に変換し、参照数と座標列 `uSources` を再生ごとに1回渡す。関数と演出の対応は `EffectMappings` で切り替える。

##### 呪文パック第 2 弾（Spell Pack Vol. 2）

計算・検索・論理・文字列の 14 関数を追加した。下の数式例は A1、A2、A3 に順に 10、20、15 を入力し、D5 で試せる。検索の演出は参照位置と結果セルの座標を使い、どの値が一致したかは判定しない。

| 関数 | シェーダー | 描画 | 数式例 |
| --- | --- | --- | --- |
| `PRODUCT` | `effect.crossfire` | 参照セルから回転する掛け算の記号が飛び、結果セルで重なる | `=PRODUCT(A1:A3)` |
| `POWER` | `effect.nova` | 光を蓄えた核から金色の光線が放射状に伸びる | `=POWER(2,8)` |
| `MOD` | `effect.remainder` | 回転する数珠から光の粒が一つ外れ、中央に残る | `=MOD(17,5)` |
| `ROUNDUP` | `effect.ascent` | 翡翠色の山形の光が三段に連なって上昇する | `=ROUNDUP(4.21,1)` |
| `ROUNDDOWN` | `effect.descent` | 藍色の結晶が落ち、着地とともに二重の波紋が広がる | `=ROUNDDOWN(4.29,1)` |
| `INDEX` | `effect.coordinates` | 参照セルの四隅が光り、行と列を示す青い線が結果セルで交差する | `=INDEX(A1:B3,2,1)` |
| `MATCH` | `effect.echo` | 参照セルに紫の波紋が順番に広がり、結果セルに虫眼鏡が浮かぶ | `=MATCH(20,A1:A3,0)` |
| `AND` | `effect.intersection` | 緑の輪が左右から近づき、重なる部分が輝く | `=AND(A1>0,A2>0)` |
| `OR` | `effect.fork` | 参照セルから届く琥珀色の光が Y 字の分岐点で合流する | `=OR(A1>10,A2>10)` |
| `NOT` | `effect.eclipse` | 影が円盤を横切り、金色の三日月が左右反転する | `=NOT(A1=0)` |
| `LEFT` | `effect.westwind` | 青緑色の光の羽が左へ飛ぶ | `=LEFT("Arcanula",3)` |
| `RIGHT` | `effect.eastwind` | 火花を引く朱色の矢が右へ飛ぶ | `=RIGHT("Arcanula",3)` |
| `MID` | `effect.slice` | 桃色の刃が左右から寄り、ひし形を連ねた帯の中央を切り出す | `=MID("Arcanula",3,3)` |
| `TEXTJOIN` | `effect.chain` | 参照セルから金の鎖が伸び、結果セルで二つの輪がつながる | `=TEXTJOIN("-",TRUE,A1:A3)` |

#### 複数の関数とセルの同時発動

`FunctionBatch` は 1 回の入力または再計算で発動した全呼び出しの関数名、結果セル、参照範囲を保持する。`SheetRenderer` が描画対象を先頭から `maxEffects` 件（既定で 5 件）に絞る。セルの列挙順に、各数式では外側から内側へ、同じ階層では左から右へ枠を使う。例えば `=IF(A1>0,SUM(B1:B3),AVERAGE(C1:C3))` は条件に応じて IF と SUM、または IF と AVERAGE の 2 件を使い、同じ結果セルに重ねる。上限を超えた演出は予約しない。

`SheetRenderer.Present` は演出ごとに `ExcelWindowHost`、`SheetOverlay`、`OpenGLPass` を用意する。`OpenGLFrame.RenderBatch` は全件の準備後に1つの描画ループを開始し、各コマで全件に同じ進行度を渡す。既定では 50 コマで最大 5 件が同時に進む。演出ごとにプログラム、表示領域、フレームバッファを切り替えるため、同じ SUM でも参照点や合流点は独立する。停止や表示範囲の変更があれば全件を中断し、準備したリソースを解放する。

#### 発動時の魔法名表示

常駐描画で魔法が発動したとき、結果セルのそばに式全体の名前を一度だけ浮かべる。たとえば `=IF(A1>0,SUM(B1:B3),AVERAGE(C1:C3))` の名前は **ISUAGE**。A1 を正から負に変えると電撃に重なる演出は青い光から緑の波に変わる。どちらの発動でも同じ名前を表示する。

##### 表示モード

魔法名の表示はエフェクトの再生と独立して切り替える。次の 3 段階を設け、初期値は `Composite` とする。ストアと開発画面の `SpellNameSelector` が `DynamicControl.InitializeComboBox` で `ArcanulaApplication.SpellNameMode` に接続する。設定はブックの VBA セッション中に保持し、監視を停止しても残る。

| モード | 結果セルごとの表示条件 |
| --- | --- |
| `Off` | 魔法名の生成と描画を省く。関数の監視とエフェクトは継続する |
| `Composite` | 式全体に関数呼び出しが 2 回以上あるときに表示する。同じ関数の繰り返しも数える |
| `All` | 単独の関数を含め、[描画対象](#発動通知と描画の分離)のすべての結果セルで表示する |

`ArcanulaApplication` が `EffectMappings` と独立してブック単位で選択を保持し、次の発動から反映する。`Off` では `PluginManager` が `SpellNamePlugin` を無効化し、プラグイン自身が購読を解除する。`Composite` と `All` の切り替えは同じインスタンスの表示条件だけを変更する。`EffectPlugin` が無効でも魔法名だけを表示できる。

##### 独立クラスと描画の流れ

| クラス | 責務 |
| --- | --- |
| `SpellNamePlugin` | 発動通知を購読し、表示条件を満たす結果セルごとに名前を 1 つ作り、共有の描画サービスに渡す |
| `SpellNameGenerator` | [式全体の関数列から魔法名を合成](#魔法名の生成規則)する。Excel や OpenGL に依存させない |
| `FontAtlas` | GDI で英大文字・数字・一部の記号を 1 枚のテクスチャにまとめ、各文字の UV 座標、幅、送り量を提供する。未収録文字は `?` で表示する |
| `SpellNamePass` | 名前、結果セルの位置、表示範囲、再生の進行度を受け取り、アトラスを参照して文字を描く |

`SpellNamePass` は再生前に文字配置を一度だけ決める。共有の描画ループから進行度を受け取り、結果セルの上で名前を少し浮き上がらせてフェードアウトする。上端では下側に回し、左右はアクティブペイン内に収める。長い名前は表示幅に合わせて縮小し、収まらない場合は表示だけを省略する。

`OpenGLFrame` は OpenGL コンテキストごとに必要なときだけ `FontAtlas` を作り、再生間で共有する。文字は専用の描画領域に乗算済みアルファで描き、`SheetOverlay` のクリックを通す仕組みでエフェクトの上に重ねる。参照点に合わせて切り詰めたエフェクトの描画範囲や `uResolution` は変えない。停止や画面移動で文字も同時に消し、コンテキスト破棄前にアトラスを解放する。文字用リソースの準備に失敗した場合も元の演出は再生する。[魔法名の表示例](README.md#魔法名)を参照。

### 3.2 リソース管理

以下は複数の Pass を組み合わせるための拡張案。リソースは共通の Resource Manager で管理する。

Resource | 用途
--- | ---
Texture2D | 画像・シミュレーション状態
Texture2DArray | 複数レイヤーの状態管理
SSBO | セル・ノード・エッジ・粒子データ
UBO | 共通パラメータ
Framebuffer | Raster出力
Program | Shader実行単位

リソースは次のような論理 ID で参照する。

```text
effect.state
effect.history
excel.nodes
excel.edges
render.output
```

OpenGL の実際のオブジェクト ID は Resource Manager 内部で管理する。

### 3.3 Ping-Pong 管理

Ping-Pong は汎用リソース機能として実装する。

```text
Resource A ── Read
Resource B ── Write
      │
      ▼
   Pass (Compute / Raster)
      │
      ▼
   Swap
      │
      ▼
Resource B ── Read
Resource A ── Write
```

最初の検証候補は、`OpenGL4` の FBO とフルスクリーン描画を使う Raster Pass とする。Vertex Shader と Fragment Shader のプログラムで、入力テクスチャ A を読み、FBO に接続した別のテクスチャ B に描画する。描画後に A と B の役割を交換し、更新済みのテクスチャを画面表示と次のパスの入力に使う。WebGL 2 でもこのパス構成を使える。 [WebGL のフレームバッファ仕様](https://registry.khronos.org/webgl/specs/2.0.0/)

JSON 側では論理リソースを指定する。テクスチャと FBO の実体は各描画バックエンドで管理する。WebGL 2 で例の `rgba32f` を描画先に使う場合は `EXT_color_buffer_float` への対応が必要となる。 [浮動小数点カラー出力の拡張仕様](https://registry.khronos.org/webgl/extensions/EXT_color_buffer_float/)

```json
{
  "id": "simulation.state",
  "type": "texture2d",
  "format": "rgba32f",
  "history": 2
}
```

### 3.4 Pass 管理

GPU Runtime の基本実行単位を Pass とする。Compute Pass と Raster Pass で次の項目を共有する。

項目 | 内容
--- | ---
PassID | 一意な識別子
Type | Compute / Raster
Program | 使用するShader
Inputs | 入力リソース
Outputs | 出力リソース
Dispatch | Compute実行サイズ
Barrier | 実行後の同期条件
Repeat | 繰り返し実行回数

Pass の実行順序とリソース依存関係は Pipeline Manager が管理する。

Memory Barrier は Pass 間の依存関係に基づいて設定する。通常の実行経路では不要な GPU 全体同期を避ける。

### 3.5 Pipeline

複数の Pass を組み合わせた実行単位を Pipeline とする。水の流れを描く場合の構成例を示す。

```text
Water Effect
│
├── Compute: Flow Update
│
├── Compute: Particle Update
│
└── Raster: Water Render
```

単純なエフェクトでは Raster Pass のみでも構成できる。

Compute Shader の利用は必須としない。

## 4. Shader Library 設計

### 4.1 管理方式

[ShaderLibrary/](ShaderLibrary/) にマニフェスト、GLSL ソース、共通リソース、関数の対応表、描画設定を置く。Power Query が JSON を展開し、GLSL を読み込む。VBA はデータモデルからソースを取得し、再生時に OpenGL でコンパイルとリンクを行う。

### 4.2 Shader 定義

[ShaderSources](ShaderLibrary/powerquery/ShaderSources.pq) は `ShaderID` と `Stage` の組み合わせごとに GLSL 全文を 1 行に格納する。

ShaderID | Stage | SourcePath
--- | --- | ---
`compute.copy` | `compute` | `shaders/compute/copy.comp`
`effect.converge` | `vertex` | `shaders/render/fullscreen.vert`
`effect.converge` | `fragment` | `shaders/effects/converge.frag`

### 4.3 Manifest

[manifest.json](ShaderLibrary/manifest.json) の `shaders` 配列にプログラムを登録する。`type` が `compute` の場合は `source` にソースのパスを指定する。`program` では [`resourceProfile` と `fragment`](ShaderLibrary/powerquery/README.md#shared-resources-and-playback-settings) で共通の vertex を使うか、`stages` に vertex と fragment を指定する。`renderSettings` には `"render-settings.json"` を指定する。項目の定義は [JSON Schema](ShaderLibrary/schemas/manifest.schema.json) を参照。

### 4.4 Shader と Effect の分離

Shader は描画・演算方法を定義する。

Effect は関数に対応する視覚表現を定義する。現在は 1 つの Raster Program で 1 つの演出を描く。将来は複数の Pass を組み合わせた演出も扱う。

同じ Shader を複数の Effect から再利用できる設計とする。

## 5. Excel Adapter 設計

### 5.1 役割

Excel Adapter は Excel の構造を GPU Runtime が扱える形式に変換する。

主に次の情報を扱う。

- Formula の取得
- Function Name の解析
- 計算結果の取得
- セル座標の取得
- 参照範囲の取得
- 依存関係の構築
- セル状態の管理

### 5.2 Formula Analyzer

`FormulaAnalyzer` は関数名と引数を解析し、呼び出しごとに参照元を特定する。関数の評価は Excel に任せる。監視する関数は [EffectMappings](ShaderLibrary/effect-mappings.json) で決まる。

`FunctionWatcher` は `ThisWorkbook` のイベントを `WithEvents` で購読する。[SheetChange](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.sheetchange) では変更範囲で数式の先頭の関数名が登録名と完全一致するセルを検出する。[SheetCalculate](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.sheetcalculate) ではアクティブペイン内の登録関数の結果を前回と比較する。数値・文字列・真偽値の型が変わった場合や、計算結果が同じでも IF が選択した分岐が変わった場合も通知対象とする。入力時に再生したセルは次の計算で比較の基準値を設定し、二重再生を防ぐ。値の記録はシートやブックウィンドウの切り替え時に作り直す。全対象セルの比較結果を記録してから `FunctionsTriggered` で `FunctionBatch` を1回だけ通知し、再生中の再計算で同じ変更を拾い直すのを防ぐ。

`FormulaReferences` は単独の関数では結果セルの [DirectPrecedents](https://learn.microsoft.com/en-us/office/vba/api/excel.range.directprecedents) を使い、アクティブシート内の直接参照だけを取得する。表示範囲との交差を先に求めるため、列全体を参照する式でも全行を走査しない。非表示セルを除き、複数の領域を通して最大32点を抽出する。参照が見えないときは結果セルだけを光らせる。

`FormulaAnalyzer` は `Range.Formula` の括弧と引数を解析する。IF の条件を [Worksheet.Evaluate](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheet.evaluate) で `=IF(条件,1,0)` として判定し、選択された引数だけをたどる。判定に使った結果を順に `T`、`F`、`?` で記録する。未対応の条件やエラーでは `?` とし、どちらの分岐にも進まない。元の数式、選択範囲、セルの値は変更しない。

複合式では同一シートの A1 形式の参照を、一番近い登録関数に割り当てる。`=IF(A1>0,SUM(B1:B3),AVERAGE(C1:C3))` の場合、IF は A1、SUM は B1:B3、AVERAGE は C1:C3 を受け取る。`=IF(A1>0,B1,C1)` の場合は IF に A1 と選択されたセルを渡す。参照を持たない呼び出しには空のコレクションを渡し、数式全体の参照が混ざるのを防ぐ。[IF の分岐を切り替える例](README.md#3-if-の分岐を切り替える)を参照。

#### 魔法名の生成規則

`SpellNamePlugin` が受け取った結果セルの式を `FormulaAnalyzer.FunctionNames` に渡し、関数名を出現順に取り出す。外側の関数を先に読み、引数は左から右へたどる。IF の条件と両方の分岐を含め、文字列やシート名に含まれる関数らしい文字は無視する。名前を作るために式を再評価しない。

命名には未登録の関数も含め、描画件数の上限で打ち切らない。たとえば IF が真のとき、描画には `IF → SUM`、命名には `IF → SUM → AVERAGE` を使う。入力値や対応表が変わっても同じ関数列からは同じ名前が得られる。名前は表示用とし、異なる式から同じ名前が生まれることを許容する。

##### 分割と母音補完

関数別の分割辞書を持たず、次の順で合成する。母音は `A E I O U` とする。文字数の上限や補完に使う母音は試作時に調整できる暫定値。

1. 関数名を英大文字にそろえ、同じ関数が連続する部分を 1 組にまとめて回数を記録する。全体が 1 組なら元の関数名を使う。
2. 複数の組がある場合は各関数名を中央で分け、奇数文字なら前半を 1 文字長くする。最後の組は後半の末尾から最大 3 文字、それ以外は前半の先頭から最大 3 文字を採る。1 文字の関数ではその文字を使う。`IF` は `I / F`、`SUM` は `SU / M`、`AVERAGE` は `AVE / AGE` になる。
3. 異なる関数のつなぎ目で同じ母音が重なったら 1 文字にまとめる。異なる母音は両方残す。
4. つなぎ目をまたいで子音が 3 文字以上続く場合は、右の関数の切り落とした部分から、採用した断片に最も近い母音を探す。そこに連続する母音をまとめて、元の順番でつなぎ目に戻す。母音が見つからなければ `E` を挟む。
5. 同じ関数が連続した組では、採用した部分の最後の母音を追加の呼び出し 1 回につき 1 文字伸ばす。断片に母音がない場合は、追加回数分だけ元の関数名の最後の母音を断片の先頭に補う。元の関数名にも母音がなければ `E` を使う。この引き伸ばしは手順 3 の重複整理の対象外とする。

| 関数列 | 組み立て方 | 魔法名 |
| --- | --- | --- |
| `IF → SUM → AVERAGE` | `I + SU + AGE` | **ISUAGE** |
| `IF → MAX → AVERAGE` | `I + MA + AGE` の境界の A をまとめる | **IMAGE** |
| `ABS → ROUND` | `AB + ND` に ROUND の OU を戻す | **ABOUND** |
| `ABS → SQRT` | `AB + RT` の間に E を補う | **ABERT** |
| `SUM → SUM → SUM` | SUM の U を 2 文字伸ばす | **SUUUM** |
| `SUM` が 5 回連続 | SUM の U を 4 文字伸ばす | **SUUUUUM** |
| `IF → SUM → SUM → AVERAGE` | `I + SUU + AGE` | **ISUUAGE** |

### 5.3 Dependency Graph

将来、複数段の参照を扱うため、セルを Node、セル間の参照関係を Edge として管理する。参照関係に沿ったエフェクトの連鎖再生とループ制御を検討する。

```text
Node
├── CellID
├── Position
├── Formula
├── Value
├── Attribute
└── State

Edge
├── SourceNode
├── TargetNode
├── ArgumentIndex
├── Branch
└── State
```

Excel の計算依存関係と、実際に演出する伝播経路は別の情報として扱う。

例えば IF の場合、TRUE / FALSE の両方の参照関係を保持しつつ、実際に選択された経路だけをアクティブな演出対象にできる。

### 5.4 関数ごとの描画範囲

同梱のシェーダーが使う描画対象を示す。

関数 | 描画対象
--- | ---
SUM | 表示中の直接参照セルから結果セルへ収束する光
IF | 条件入力・選択された分岐・結果セル
AVERAGE | 参照元・集約経路・結果セル
MAX | 結果セルの周囲
MIN | 表示中の直接参照セル・結果セル
COUNT、COUNTA、COUNTIF、SUMIF、VLOOKUP | 表示中の直接参照セル・結果セル
ABS、ROUND、SQRT、COUNTIFS、SUMIFS、XLOOKUP、IFERROR、LEN | 結果セルの周囲

参照点はセルの位置を表す。数値の個数や条件に合うセル、検索で一致した行をシェーダーに渡す処理はない。`IFERROR` の盾は関数の発動時に表示し、エラーの有無では切り替えない。選択された分岐だけをたどる処理は `IF` に限る。

この定義は Application Layer の責務とし、GPU Runtime は関数の意味を知らない構成とする。

## 6. エフェクトと属性の設計

### 6.1 Effect Mapping（現行）

関数とシェーダーの対応は [effect-mappings.json](ShaderLibrary/effect-mappings.json) で配布する。各行が `FunctionName` と `ShaderID` を持つ。[EffectMappings](ShaderLibrary/powerquery/EffectMappings.pq) は `LibURL` から JSON を取得し、[Table.FromRecords](https://learn.microsoft.com/en-us/powerquery-m/table-fromrecords) でデータモデル向けの2列に変換する。ブックに埋め込む M 式には対応する関数名を持たせない。[関数の追加手順](ShaderLibrary/powerquery/README.md#publishing-worksheet-effects)を参照。

[resource-profiles.json](ShaderLibrary/resource-profiles.json) は共通の vertex とリソースを定義する。結果セルを中心に描く `worksheet` と、参照点を使う `worksheetWithSources` がある。同梱のエフェクトは `resourceProfile` と `fragment` を指定する。`ShaderDefinitions` はプロファイルの vertex と指定した fragment を組み合わせ、`SourceStages` と `ResourcesJson` に展開する。独自の vertex を使う場合は `stages` に両ステージを記述する。

[render-settings.json](ShaderLibrary/render-settings.json) を Power Query とデモ生成で共有する。`RenderOptions` は `RenderSettings` テーブルから取得した値を検証し、`ShaderLibrary` が対応表と一緒に保持する。`RenderForm` は監視開始時の設定を `SheetRenderer` に渡す。描画件数、フレーム数、FPS、魔法名のフェード、参照点の余白は再生中に変わらない。設定の欠落や不正な値があればライブラリの読み込みを中止する。[設定値の範囲](ShaderLibrary/schemas/render-settings.schema.json)を参照。

[README の関数デモ](README.md)も同じ対応表を参照する。[examples.json](tools/demos/examples.json) に掲載優先度、入力例、複合式の各シーン、表示する魔法名を記述する。英語版と日本語版でデモを共有し、冒頭に最大 2 件を表示して残りは折りたたむ。画像の代替テキストには関数名と [manifest.json](ShaderLibrary/manifest.json) のシェーダー単位の `description`（英語 / 日本語）を使う。この項目はデモ表示用で、データモデルの列は増やさない。CI は登録された関数ごとにマニフェストから描画用の GLSL ソースを解決し、模擬シートに重ねて WebP を生成する。Excel の計算とイベント処理はプレビューに含めない。

[デモ検証ワークフロー](.github/workflows/function-demos.yml)は関連ファイルを変更した `main` 向け PR と手動実行で動作する。リポジトリへの権限は読み取りに限定し、README と WebP に差分があればバイナリを含むパッチを成果物として保存し、検証を失敗とする。更新は[元の PR に含める](README.md#開発)。`main` の必須チェックにはすべての PR で動く[ソース検査](.github/workflows/checks.yml)の `check` を指定する。対象パスで実行を絞る `demos` は必須にしない。

`StoreForm` と `DebugForm` は各画面の `DynamicControl` から同じ `ShaderManager` を利用する。`ArcanulaApplication.OpenStore` は `RenderForm` の購読と描画を停止してからストアをモーダル表示する。更新操作でシェーダーと対応表を読み込み、登録されたシェーダーの両ステージがそろえば描画を開始できる。監視中のデータモデル変更は自動反映しない。[ストアの操作](README.md#2-描画を開始する)を参照。

新しいシート用エフェクトは [arcanula-effects](skills/arcanula-effects/SKILL.md) の手順で試作できる。標準の vertex を共用する場合は、fragment の GLSL とマニフェスト、関数の対応表を編集すればよい。[クローン上での試し方](README.md#自分のエフェクトを試す)を参照。

### 6.2 Attribute（拡張案）

現在は関数名から直接 `ShaderID` を選ぶ。将来、同じテーマの演出を分類するために、関数に論理的な属性（Attribute）を付けることを検討する。以下は属性の候補。

Attribute | 表現 | 関数への割り当て例
--- | --- | ---
Water | 水 | SUM
Fire | 炎 | MAX
Lightning | 雷 | IF
Wind | 風 | AVERAGE
Ice | 氷 | MIN

Attribute と Shader Effect は独立して管理する。

### 6.3 Effect（拡張案）

属性ごとに複数の演出（Effect）を用意し、同じテーマの中で切り替えられるようにする。水と雷の例を示す。

```text
Water
├── Water Flow
├── Water Ripple
└── Water Splash

Lightning
├── Electric Arc
├── Electric Pulse
└── Electric Chain
```

### 6.4 属性を使った対応表（拡張案）

関数・属性・エフェクトを関連付ける定義例を示す。現行の `effect-mappings.json` は `FunctionName` と `ShaderID` の 2 列を使う。

```json
{
  "mappings": [
    {
      "function": "SUM",
      "attribute": "water",
      "effect": "water_flow"
    },
    {
      "function": "IF",
      "attribute": "lightning",
      "effect": "lightning_arc"
    }
  ]
}
```

## 7. Power Query / Content Manager 設計

### 7.1 基本方針

Power Query をすべての外部コンテンツの正式なロード経路とする。

VBA から GitHub に直接アクセスしない。自動登録と[手動設定](ShaderLibrary/powerquery/README.md)のどちらでも、マニフェスト、GLSL、関数の対応表、描画設定の取得先を `LibURL` に統一する。初期値は、開発用ブックではブックの隣の `ShaderLibrary`、配布用ブックではビルド時に設定した HTTPS URL。Power Query はローカルの場合に [File.Contents](https://learn.microsoft.com/en-us/powerquery-m/file-contents)、HTTPS の場合に `Web.Contents` を使う。

#### ストアでの取得先の選択

- `StoreForm` は `DynamicControl` で **Library source** と **Browse...** を配線する。`LibrarySource` が選択中の場所と元の `LibURL` を保持する。フォルダーの選択ではマニフェストと対応表の有無だけを確認し、ソースの取得は Power Query に任せる。
- 明示的に変更したときだけ、`ShaderManager.UpdateLibrary` が `QueryManager` を通して `LibURL` を切り替える。登録済みの読み込み用 M 式は維持する。独自の `LibURL` 式は手動管理とし、配布時の独自 HTTPS URL は必要に応じて接続専用の `RawBaseUrl` に残す。
- 切り替え後の更新や検証に失敗した場合は元の `LibURL` を復元し、検証済みのライブラリを維持する。更新済みのテーブルは個別に残る。[取得先の切り替え手順](ShaderLibrary/powerquery/README.md#switch-between-a-clone-and-the-published-library)を参照。

#### テーブルの読み込み

`ShaderRepository.HasTableData` は [ModelTables](https://learn.microsoft.com/en-us/office/vba/api/excel.model.modeltables) で対象テーブルを探し、[RecordCount](https://learn.microsoft.com/en-us/office/vba/api/excel.modeltable.recordcount) が正のときだけ読み込み済みと判定する。テーブルがない場合や行がない場合は ADO 接続を取得せず、DAX を実行しない。クエリの登録だけでは読み込み完了とみなさない。

ロードしたデータは Excel のデータモデルに格納する。`ShaderManager.UpdateLibrary` は `QueryManager` を通して `ShaderManifest`、`ShaderSources`、`EffectMappings`、`RenderSettings` の順で [WorkbookConnection.Refresh](https://learn.microsoft.com/en-us/office/vba/api/excel.workbookconnection.refresh) を呼ぶ。接続の [BackgroundQuery](https://learn.microsoft.com/en-us/office/vba/api/excel.oledbconnection.backgroundquery) が有効なら同期更新の間だけ無効にし、失敗時にも元に戻す。

### 7.2 データモデル

現行の [Power Query](ShaderLibrary/powerquery/README.md) は次の 4 テーブルを更新する。`LibURL` と `ShaderDefinitions` は接続専用の補助クエリ。列の定義は [各テーブルの M 式](ShaderLibrary/powerquery/)を参照。

テーブル | 内容
--- | ---
`ShaderManifest` | プログラム単位のメタデータ
`ShaderSources` | `ShaderID` と `Stage` ごとの GLSL ソースと相対パス
`EffectMappings` | 関数名と `ShaderID` の対応
`RenderSettings` | 描画設定のキーと数値

複数の Pass や属性を扱う段階で、`LibraryManifest`、`ShaderEffects`、`ShaderPasses`、`ShaderResources`、`Attributes` への分割を検討する。

### 7.3 ロードフロー（目標）

1. Power Query で `LibURL` からライブラリを取得。
2. JSON を展開してテーブル化。
3. Excel データモデルにロード。
4. VBA Content Manager がデータモデルを参照。
5. Schema Validation を実施。
6. 参照整合性を検証。
7. Shader の Compile / Link を実施。
8. Runtime に登録。
9. 利用可能なコンテンツとして公開。

### 7.4 コンテンツ更新

現在は関数の対応表、GLSL、描画設定を一組の `ShaderLibrary` として管理する。初回の `CurrentLibrary` 参照時、または明示的な更新時に、関数名の重複と空欄、参照先ごとの vertex と fragment、描画設定の 6 項目を検証する。同じ `ShaderID` は1回だけ取得する。検証後に参照を差し替え、`LibraryChanged` を通知する。呼び出し側には対応表のコピーを渡す。

ストアの更新に失敗しても、直前の検証済みライブラリはメモリに残る。Excel の 4 テーブルは順次更新され、途中までの変更は巻き戻せない。初回更新に失敗した場合は再試行まで自動読み込みを止める。ストアを開くと監視は停止し、GLSL のコンパイルとリンクは再生時に実行する。

将来は既存 Runtime を維持したまま新しいコンテンツを検証し、GPU リソースの生成まで成功してから切り替える。

## 8. VBA クラス構成

### ソースの配置

[src/](src/) 直下にはマクロの入口 [main.bas](src/main.bas) を置く。各プラグインに固有の処理は `Plugins/<機能名>/` にまとめる。複数の機能が使うクラスは、Excel 連携、ライブラリ管理、描画など、担当する処理ごとに配置する。

| フォルダー | 担当する処理 |
| --- | --- |
| [Application](src/Application/) | ブックの起動と停止、依存関係の組み立て、プラグインの共通契約と発動通知 |
| [Content](src/Content/) | Power Query、データモデルの読み出し、シェーダーライブラリの検証と保持 |
| [Excel](src/Excel/) | ウィンドウの追跡、関数の監視、数式と参照元の解析 |
| [Plugins/Effect](src/Plugins/Effect/) | 発動した関数に対応するシェーダーの選択と描画依頼 |
| [Plugins/SpellName](src/Plugins/SpellName/) | 魔法名の生成、表示モードの選択、文字の配置と描画 |
| [Graphics](src/Graphics/) | 描画設定、エフェクトと魔法名の同時再生、シートへの合成、フォントアトラス |
| [Graphics/OpenGL](src/Graphics/OpenGL/) | OpenGL の呼び出し、フレームと描画パス、共通の型・定数を定義する [glh.bas](src/Graphics/OpenGL/glh.bas) |
| [UI](src/UI/) | ストア、開発用画面、常駐描画のフォーム、共通コントロール |

フォルダーはリポジトリ上の区分で、Excel には全コンポーネントを 1 つの VBA プロジェクトとして取り込む。別フォルダーでも `VB_Name` は大文字・小文字を区別せず一意にする。フォームの `.frm` と `.frx` は一緒に移動する。[Tests/](Tests/) はビルド対象から分け、配布用の [ShaderLibrary/](ShaderLibrary/) は開発用ブックと同じ階層に置く。

### VBA の命名規則

`src/` と `Tests/` の VBA ソースに適用する。ファイル名の拡張子を除いた部分は `Attribute VB_Name` と一致させる。

| 対象 | 規則 | 例 |
| --- | --- | --- |
| クラス・フォーム | 役割を表す名詞を PascalCase で書く。フォームは末尾に `Form`、インターフェースは先頭に `I` を付ける | `FunctionWatcher`、`StoreForm`、`IOpenGLTarget` |
| Sub・Function | PascalCase で動作を表す動詞から始める。初期化は `Initialize`、読み出しは `Read…`、判定は `Is…` や `…Exists` を使う | `InitializeButton`、`ReadShaderSource`、`IsSheetCurrent` |
| プロパティ・イベント | プロパティは値や状態、イベントは発生したことを PascalCase で表す | `PixelWidth`、`IsRendering`、`ShaderStagesChanged` |
| 変数・引数 | 役割を表す camelCase を使う | `renderFrame`、`shaderList`、`triggerCell` |
| 定数 | 大文字または PascalCase を使う | `GL_TEXTURE_2D`、`MaxSources` |

手続き名の `_` は VBA のイベントとインターフェース実装に使う。例は `UserForm_Initialize`、`shaderList_SelectionChanged`、`IOpenGLTarget_Present`。購読元を改名するときは、`WithEvents` の変数、`VB_VarHelpID` 属性、イベントハンドラーの接頭辞をそろえる。

Excel・MSForms のイベント引数、Win32 の宣言、OpenGL の API 名と型サフィックスは元の表記に従う。`CallByName` で使うクエリ名（`LibURL` など）、データモデルの列名、Shader ID、Uniform 名は外部データと共有する。[VBA の名前と呼び出し先の検査](Tests/Test-VbaNames.ps1)を参照。

### Excel からの起動

[main.bas](src/main.bas) は Excel のマクロ一覧から呼べる入口を提供し、フォームの起動と停止を `ArcanulaApplication` に委ねる。[ビルドスクリプト](build.ps1)で作成する配布用ブックの **Open Arcanula Store** ボタンにも `main.OpenArcanula` を割り当てる。

| マクロ | 動作 |
| --- | --- |
| `OpenArcanula` | 常駐描画を止め、ストアを開く。**Start rendering** で監視を開始する |
| `StopArcanula` | フォームを開かずに常駐描画と監視を停止する |
| `OpenDebugForm` | 開発用の `DebugForm` をモデルレスで開く。表示中は何もしない |

ストアは初回の `UserForm_Activate` で `ShaderManager.NeedsLibrarySetup` を確認する。検証済みのライブラリがなく、[4 テーブル](#72-データモデル)のいずれかが未作成または空なら、取得先を示して確認する。**OK** で `UpdateLibrary` を実行し、**キャンセル** ではクエリや接続を変更しない。確認はストアを開くたびに最大1回とし、キャンセル後や取得失敗時も **Update library** で再試行できる。保存済みのモデルがそろっていれば Power Query を更新せずに検証し、同じセッションでは検証済みのライブラリを再利用する。

### ブック単位の共有サービス

通常クラスでは `ArcanulaApplication.cls` にだけ `Attribute VB_PredeclaredId = True` を指定する。フォームはデフォルトインスタンスを使い、サービスは `ArcanulaApplication.Shaders` から取得する。アプリケーションコードで `New ArcanulaApplication` を使わず、`ShaderManager` はこのプロパティで初回に生成する。共有範囲はブックの VBA プロジェクト内。ブックを閉じるか VBA をリセットするとメモリ上の状態は消える。

`DebugForm` と `StoreForm` は `WithEvents` で購読し、終了が確定した `UserForm_QueryClose` で解除する。`Hide` と描画キャンセル待ちの間は購読を維持する。ストアの表示と常駐描画の開始・停止は `ArcanulaApplication` が調整する。

### 実装済みのクラスとフォーム

[クラス図（Mermaid）](docs/ClassDiagram.md) で、フォームのイベント購読、数式の監視、OpenGL の描画先を確認できる。

| 役割 | コンポーネント |
| --- | --- |
| ブックの共有サービスとフォームの起動・停止 | `ArcanulaApplication` |
| ライブラリ操作の窓口とイベント通知 | `ShaderManager` |
| Power Query の取得先、クエリ管理と M 式 | `LibrarySource`、`QueryManager`、`QueryDefinitions` |
| データモデルの読み出し | `IShaderRepository`、`ShaderRepository` |
| 対応表とシェーダーステージの検証、検証済みデータの保持 | `ShaderValidator`、`ShaderLibrary` |
| Excel のウィンドウ管理、関数監視、参照元の取得 | `ExcelWindowHost`、`FunctionWatcher`、`FunctionBatch`、`FormulaAnalyzer`、`FormulaReferences` |
| プラグイン管理と発動通知 | `IArcanulaPlugin`、`PluginManager`、`EventDispatcher` |
| 関数エフェクトの描画依頼 | `EffectPlugin` |
| 共通の描画設定と常駐描画の取りまとめ | `RenderOptions`、`SheetRenderer` |
| 魔法名の表示モードと命名 | `SpellNameSelector`、`SpellNamePlugin`、`SpellNameGenerator` |
| 魔法名の文字配置と描画 | `SpellNamePass`、`FontAtlas` |
| OpenGL の呼び出しと描画 | `OpenGL4`、`OpenGLFrame`、`OpenGLPass`、`IOpenGLTarget` |
| シートへの合成 | `SheetOverlay`、`SheetBitmap` |
| フォームのコントロールとイベント配線 | `DynamicControl` |
| プレビュー・常駐描画・ストア | `DebugForm`、`RenderForm`、`StoreForm` |

### プラグインの管理と依存性注入

関数エフェクトと魔法名表示をそれぞれ `EffectPlugin`、`SpellNamePlugin` として実装した。発動内容を記録するログ機能も同じ契約で追加できる。対応関数やシェーダーの追加には JSON・GLSL と Power Query を使う。

`ArcanulaApplication` を依存関係の組み立て場所（Composition Root）とし、手動で依存性を注入する。具体クラスを `New` し、各クラス固有の `Initialize` に必要なものだけを渡してから `PluginManager` に登録する。プラグイン同士の直接参照や、プラグイン内部からの `ArcanulaApplication.Shaders` などのサービス検索は行わない。

| プラグイン | 注入する依存先 | 発動時の処理 |
| --- | --- | --- |
| `EffectPlugin`（実装済み） | `EventDispatcher`、`SheetRenderer`、監視開始時の `ShaderLibrary` | 選択された分岐の関数と参照元を使って描画を依頼する |
| `SpellNamePlugin`（実装済み） | `EventDispatcher`、`SheetRenderer`、`SpellNameGenerator` | 式全体から名前を生成し、結果セル単位で文字の描画を依頼する |
| `LoggerPlugin`（追加例） | `EventDispatcher` | 描画件数にかかわらず発動内容を記録する |

通常クラスのデフォルトインスタンスは `ArcanulaApplication` に限る。同じプラグインを無効化・再有効化するときは登録済みのインスタンスを使う。遅延生成や同種の複数生成が必要になった段階で、生成を独立した `IPluginFactory` に委ねるか検討する。`CreateInstance` は共通契約に含めない。

#### 共通契約とライフサイクル

各プラグインは `Implements IArcanulaPlugin` を宣言する。`PluginManager` はこの契約だけで登録と状態を管理する。依存先の異なる `Initialize` は具体クラスに置く。

| メンバー | 責務 |
| --- | --- |
| `Property Get Id() As String` | 登録中は変わらない識別子を返す。空の ID と重複登録は拒否する |
| `Sub Activate()` | `WithEvents` で必要なイベントの購読を開始する |
| `Sub Deactivate()` | 購読を解除し、再開に必要な設定を保持する |
| `Sub Terminate()` | 購読と保持している参照を解放する。共有サービスの終了は所有者に任せる |

登録直後は無効とし、`PluginManager.SetEnabled` で切り替える。同じ状態への切り替えは何もしない。有効化に失敗したら `Deactivate` で購読を解除してエラーを返す。再生中の設定変更は次の発動から反映する。常駐処理の終了時は新しい通知を止め、描画の中断と後処理を待ち、有効なものを無効化してから登録済みの全プラグインを終了する。最後に `RenderForm` が描画サービスと `OpenGLFrame` を解放する。

#### 発動通知と描画の分離

1. `FunctionWatcher` は入力・再計算ごとに比較結果を確定し、`FunctionBatch.Seal` で追加を禁止する。通知後の参照アドレスはコレクションのコピーで返す。`Nothing` は直接参照の自動取得、空のコレクションは参照なしを表す。
2. `RenderForm` は `SheetRenderer.BeginBatch` で今回の描画対象を確定し、`EventDispatcher.Publish` が `RaiseEvent SpellTriggered(batch)` で全件を通知する。購読者は同じ発動内容を読み取り専用で扱う。
3. `EffectPlugin` が `SheetRenderer.VisibleCount` の範囲でシェーダーを選び、`QueueEffect` で描画を依頼する。全購読者への通知後、`SheetRenderer.Present` が 1 回の `OpenGLFrame.RenderBatch` にまとめる。要求がなければ描画を省く。
4. 再生中の `DoEvents` で別の発動が届いても、その通知は全購読者に渡す。進行中のバッチと異なるため描画可能件数は 0 件になり、後追い再生もしない。正常終了・中断・エラーのいずれでも `EndBatch` で要求とセル参照を破棄する。

[魔法名の表示](#発動時の魔法名表示)では、ID `spellName` のプラグインが描画対象の呼び出しの結果セルを重複なく選び、`QueueSpellName` に名前を渡す。文字はエフェクトの枠を消費しない。名前の生成には選択されなかった分岐も含む式全体の関数列を別途使う。文字は購読順にかかわらずエフェクトの上に重ねる。[プラグインのテスト](Tests/PluginTests.cls)を参照。

### 今後の分割案

[現在の配置](#ソースの配置)を基に、機能の追加時に次の分割を検討する。

| 配置先 | 追加候補 |
| --- | --- |
| `Content/` | `ContentManager`、`ShaderLibraryManager`、`ContentValidator` |
| `Excel/` | `ExcelAdapter`、`DependencyGraph`、`CellMapper` |
| `Application/` | `AttributeManager` |
| `Plugins/Logger/` | 発動内容を記録するプラグインと専用クラス |
| `Graphics/OpenGL/` | `OpenGLResourceManager`、`OpenGLTexture`、`OpenGLBuffer`、`OpenGLShaderManager`、`OpenGLProgram`、`OpenGLPipeline`、`OpenGLRenderer` |

`OpenGL4` を描画バックエンドとし、動作を検証しながら順に機能を切り出す。シェーダーのコンパイル、プログラムの管理、リソースの管理、シェーダーのキャッシュをそれぞれ独立させる案を検討する。

## 9. 検証・エラー管理

現行のライブラリと将来の Pipeline の検証項目を段階ごとに示す。

### 9.1 Content Validation

- マニフェストの `apiVersion` とスキーマ
- 必須フィールド
- ID重複
- 参照整合性
- 型整合性
- Shader Source の存在

### 9.2 Pipeline Validation

- Pass の依存関係
- Input / Output の整合性
- Resource Binding
- Ping-Pong の成立
- Work Group サイズ
- Barrier 条件

### 9.3 GPU Validation

- Shader Compile
- Program Link
- Resource Creation
- Framebuffer Validation
- Dispatch / Draw

### 9.4 Application Validation

- 関数解析の成功
- 参照範囲の取得
- IF の分岐に応じた発動通知
- 描画件数の上限と結果セルごとの魔法名の重複排除
- Dependency Graph の整合性（拡張時）

各段階のエラーを分離し、原因を追跡できるようにする。

DebugFormは `ShaderManager` と `OpenGLFrame` の `ErrorOccurred` イベントを受け取り、クエリ操作から描画までのエラーをフォームのログ欄に記録する。

## 10. パフォーマンス設計

常駐描画の目標は既定で 60 FPS とする。Excel のイベント処理と GPU 負荷を考慮して、以下の最適化を検討する。

- 不要な GPU / CPU 同期を避ける。
- Shader Program はキャッシュする。
- Resource は再利用する。
- セル変更時に必要な Node / Edge だけ更新する。
- 描画更新と Excel の計算更新を分離する。
- GPU へのデータ転送量を抑える。
- 複数セルをまとめて SSBO に格納する。

特に、Excel のセル単位で GPU 命令を発行する構造にはしない。

セル情報と依存関係をまとめて GPU に渡す。

## 11. 開発ロードマップ

各 Phase は機能別の開発目標を示す。現在の実装範囲と未確認の項目は[初期リリースの範囲](#12-初期リリースの範囲)を参照。

### Phase 1　GPU Runtime の汎用化

- `OpenGL4` の役割ごとの分割
- Resource Manager
- Shader Manager
- Compute / Raster Pass
- Pipeline Manager
- Ping-Pong 管理
- SSBO 管理

外部定義から Shader Pipeline を構築して実行できるようにする。

### Phase 2　GitHub / Power Query 連携

- Repository 構造の確定
- JSON Schema 定義
- Power Query Loader
- Excel Data Model
- Content Manager
- Content Validation

GitHub 上のシェーダーを VBA の変更なしで読み込んで実行できるようにする。

### Phase 3　Excel Formula Adapter

- Formula Analyzer
- 関数名の取得
- 参照範囲の取得
- Dependency Graph
- Node / Edge 生成
- SSBO 連携

Excel の関数と参照関係を GPU 描画用データに変換できるようにする。

### Phase 4　属性を使ったエフェクト

初めに次の 3 関数への属性の割り当てを検討する。

- SUM / Water
- IF / Lightning
- AVERAGE / Wind

関数の属性と参照経路に応じたエフェクトを選べるようにする。

### Phase 5　OSS 公開

- GitHub Repository 整理
- ドキュメント
- Shader 作成ガイド
- 関数の対応表と描画設定の更新ガイド
- サンプルコンテンツ
- バージョン管理
- ライセンス設定

第三者が VBA 本体を変更せずにシェーダーと対応関数を追加できるようにする。

## 12. 初期リリースの範囲

### 同梱版の機能

項目 | 対応内容
--- | ---
実行環境 | Windows 版 Excel、VBA、OpenGL 4.3 互換プロファイル
コンテンツ | ローカルまたは HTTPS のライブラリを Power Query で Excel データモデルに格納
シェーダー | Compute・Vertex・Fragment のソースを取得。プレビューとシート描画は Vertex と Fragment を使う
対応関数 | [同梱の 32 関数](#登録した関数の常駐描画)。JSON の対応表で変更可能
常駐描画 | 入力と再計算に応じた関数エフェクト（既定で最大 5 件を同時再生）と結果セルごとの魔法名
表示先 | UserForm 内のプレビューとシート上のオーバーレイ

### Windows 版 Excel での確認項目

[開発用ブック](README.md#1-ブックを作る)で、同梱ライブラリを既定の設定のまま使う。

- [ ] **初回読み込み**　新規ブックで `OpenArcanula` を実行し、**キャンセル** でクエリや接続が増えないことを確認する。ストアを開き直して **OK** を選ぶと、[データモデルの 4 テーブル](#72-データモデル)にデータが入る。ブックを保存して開き直し、再び `OpenArcanula` を実行すると、初回確認なしで一覧が表示される。
- [ ] **入力と再計算**　**Start rendering** を押し、A1、A2、A3、C2 に順に 10、20、15、5 を入れる。D5 に `=SUM(A1:A3,C2)` を入力したとき（50）と、A1 を 15 に変えて再計算したとき（55）に、4 セルから D5 に光が集まる。結果が変わらない再計算では再生されない。
- [ ] **同時発動の上限**　F1:F6 を選択し、`=SUM($A$1)` を **Ctrl + Enter** で一括入力する。F1:F5 の 5 件が同時に発動し、F6 は後からも再生されない。
- [ ] **シート上の表示と復帰**　`StopArcanula` で監視を停止し、`OpenDebugForm` で `effect.ripple` を選ぶ。**PlayOverlay** では選択セルの中心から波紋が広がり、波紋の上をクリックすると背後のセルを選択できる。**PlayRefraction** の終了後は数字や罫線が元に戻る。スクロールなどで再生を中断した場合もフォームが再表示され、**PreviewShader** を使える。

### 描画基盤の拡張目標

外部定義による複数 Pass の実行、Texture2D と SSBO の共通管理、Memory Barrier による同期、属性を使ったエフェクト選択を検討する。DirectX、Vulkan、複数 GPU Backend などは初期対象外とする。

## 13. 設計上の重要原則

1. GPU Runtime は Excel の関数仕様を知らない。
2. Excel Adapter は Shader の実装を知らない。
3. プラグインは共通の描画サービスを通じて描画を依頼する。
4. Attribute と Effect は独立している。
5. Power Query がコンテンツの正式なインポート経路である。
6. Excel Data Model はコンテンツの格納・参照基盤である。
7. VBA は各レイヤーの管理と連携を担当する。
8. GPU Resource は論理 ID で管理する。
9. 常駐描画は検証済みコンテンツのみを参照する。

## 14. 今後の詳細設計

[現在のクラス構成](docs/ClassDiagram.md)を基に、以下の順で詳細を詰める。

1. GitHub Repository と JSON Schema
2. Excel Data Model のテーブル設計
3. Content Manager のインターフェース
4. GPU Resource / Pass / Pipeline のインターフェース
5. Formula Analyzer と Dependency Graph
6. Attribute / Effect Mapping

## プロジェクトの最終目標

Excel の数式がどのセルを参照し、どの分岐を通って結果に至るかを、シートを操作しながら視覚的にたどれるようにする。

シェーダー開発者は GLSL と JSON で演出を追加でき、Excel 利用者は Power Query の更新でその演出を使える。両者が VBA 本体を変更せずに表現を広げられる OSS を目指す。
