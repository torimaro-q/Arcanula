# Arcanula のクラス図

[src/](../src/) 以下の VBA クラスとフォームの主な依存関係を示す。各クラスの配置は[フォルダー一覧](../Concept.md#ソースの配置)を参照。メンバーと引数は一部省略した。[今後の分割案](../Concept.md#今後の分割案)とテストは対象外。

## 全体像

`main.OpenArcanula` からストアを開き、`main.StopArcanula` で監視と描画を停止する。`main.OpenDebugForm` は開発用の入口。手動プレビューと常駐描画はそれぞれ専用の `OpenGLFrame` を持ち、同じ描画処理を使う。

```mermaid
classDiagram
    direction TB
    main ..> ArcanulaApplication : OpenStore / StopEffects / OpenDebugForm
    ArcanulaApplication ..> DebugForm : Show
    DebugForm ..> ArcanulaApplication : OpenStore / StartEffects / StopEffects
    StoreForm ..> ArcanulaApplication : EffectsActive
    ArcanulaApplication ..> StoreForm : ShowStore
    ArcanulaApplication ..> RenderForm : Unload / Show
    ArcanulaApplication *-- ShaderManager : Shaders
    DebugForm --> OpenGLFrame : preview
    DebugForm --> DynamicControl
    StoreForm --> DynamicControl
    DebugForm --> ShaderManager
    StoreForm --> ShaderManager : UpdateLibrary
    RenderForm ..> ShaderManager : CurrentLibrary
    ArcanulaApplication *-- PluginManager : Plugins
    ArcanulaApplication ..> EffectPlugin : Initialize
    ArcanulaApplication --> SpellNamePlugin : Initialize
    EffectPlugin --> ShaderLibrary : snapshot
    PluginManager --> IArcanulaPlugin
    EffectPlugin ..|> IArcanulaPlugin
    SpellNamePlugin ..|> IArcanulaPlugin
    SpellNamePlugin --> EventDispatcher : WithEvents
    SpellNamePlugin --> FormulaAnalyzer : FunctionNames
    SpellNamePlugin --> SpellNameGenerator : Generate
    SpellNamePlugin --> SheetRenderer : QueueSpellName
    ShaderManager --> ShaderLibrary : CurrentLibrary
    RenderForm --> FunctionWatcher : WithEvents
    RenderForm --> EventDispatcher : Publish
    EffectPlugin --> EventDispatcher : WithEvents
    EffectPlugin --> SheetRenderer : QueueEffect
    RenderForm --> SheetRenderer : Present
    RenderForm *-- OpenGLFrame
    SheetRenderer ..> SheetOverlay : creates
    SheetRenderer ..> OpenGLFrame : RenderBatch
    FunctionWatcher ..> FormulaAnalyzer : Analyze
    FormulaAnalyzer ..> FunctionBatch : returns
    OpenGLFrame *-- OpenGL4
    OpenGLFrame ..> OpenGLPass : Draw
    OpenGLFrame ..> SpellNamePass : Draw
    OpenGLFrame *-- "0..1" FontAtlas
    OpenGLPass --> "0..1" IOpenGLTarget : destination
    SheetOverlay ..|> IOpenGLTarget
    SheetOverlay --> ExcelWindowHost : tracker
    SheetOverlay *-- SheetBitmap
    ExcelWindowHost ..> FormulaReferences : GetVisibleSources
```

実線の矢印は保持する参照、破線の矢印は生成や呼び出し、黒いひし形は所有、白抜きの三角は `Implements` を表す。`WithEvents` の矢印は購読側からイベントの発行元へ向く。

## フォームとライブラリ

```mermaid
classDiagram
    direction TB
    class DebugForm {
        -WithEvents shaders As ShaderManager
        -WithEvents shaderList As DynamicControl
        -WithEvents renderFrame As OpenGLFrame
        +OpenStore()
        +PreviewShader()
        +PlayOverlay()
        +PlayRefraction()
        +StartEffects()
        +StopEffects()
    }
    class StoreForm {
        -WithEvents shaders As ShaderManager
        ~ShowStore() Boolean
        +BrowseLibrary()
        +String SelectedSource
        +UpdateLibrary()
        +StartEffects()
    }
    class DynamicControl {
        +InitializeButton()
        +InitializeComboBox()
        +InitializeListBox()
        +InitializeTextBox()
        +Event SelectionChanged()
    }
    class ArcanulaApplication {
        +ShaderManager Shaders
        +PluginManager Plugins
        +String SpellNameMode
        +OpenDebugForm()
        +OpenStore()
        +StartEffects() String
        +StopEffects()
    }
    class ShaderManager {
        +ShaderLibrary CurrentLibrary
        +Boolean NeedsLibrarySetup
        +ReadLibrarySource() LibrarySource
        +UpdateLibrary(selection)
        +ReloadLibrary()
        +ReadQueryFormula(queryName)
        +ReadRasterSources()
        +RenderPreview()
        +Event UpdatingTable()
        +Event LibraryChanged(effectCount)
        +Event ShaderStagesChanged()
    }
    class TextBox["MSForms.TextBox"]
    ArcanulaApplication *-- ShaderManager : Shaders
    DebugForm --> DynamicControl
    StoreForm --> DynamicControl : buttons, source and catalog
    StoreForm --> LibrarySource : pending source
    DebugForm *-- SpellNameSelector
    StoreForm *-- SpellNameSelector
    SpellNameSelector *-- DynamicControl : InitializeComboBox
    DynamicControl ..> ArcanulaApplication : SpellNameMode
    DebugForm --> ShaderManager
    StoreForm --> ShaderManager
    DebugForm --> OpenGLFrame
    ShaderManager ..> OpenGLFrame : Render
    DynamicControl --> TextBox : InitializeTextBox
```

- `DynamicControl` はボタンに登録したメソッドを `CallByName` で呼ぶ。シェーダー一覧の選択は `SelectionChanged` で `DebugForm` に通知する。
- 両フォームの `SpellNameSelector` はコンボボックスの選択を `VbLet` で `ArcanulaApplication.SpellNameMode` に渡す。設定は監視を停止しても VBA セッション中は残る。
- `ArcanulaApplication` のデフォルトインスタンスがブック内の `ShaderManager` を共有する。`StoreForm` は `UpdatingTable` で更新状況を表示し、`DebugForm` は `ShaderStagesChanged` で一覧を再取得する。両フォームとも閉じる際に購読を解除する。

## ライブラリの読み込みと検証

```mermaid
classDiagram
    direction TB
    class IShaderRepository {
        <<interface>>
        +HasTableData(tableName) Boolean
        +ReadMappingRows()
        +ReadSettingRows()
        +ReadRasterRows(shaderID)
        +ReadShaderStages()
        +ReadShaderSource(shaderID, stageName)
    }
    class ShaderLibrary {
        +Long EffectCount
        +RenderOptions Settings
        +ReadMappings()
        +ReadSources(shaderID)
    }
    ShaderManager *-- QueryManager
    QueryManager *-- QueryDefinitions
    QueryManager ..> LibrarySource : ReadLibrarySource / ChangeSource / RestoreSource
    ShaderManager --> IShaderRepository : dataSource
    ShaderRepository ..|> IShaderRepository
    ShaderManager *-- ShaderValidator
    ShaderManager --> ShaderLibrary : CurrentLibrary
    ShaderLibrary *-- RenderOptions : Settings
    ShaderLibrary ..> IShaderRepository : Initialize
    ShaderLibrary ..> ShaderValidator : Initialize
    EffectPlugin --> ShaderLibrary : snapshot
```

ストアは `NeedsLibrarySetup` で初回の読み込みが必要か調べ、確認画面で **OK** が選ばれたら `UpdateLibrary` を呼ぶ。`HasTableData` は DAX の実行前に [4 テーブル](../Concept.md#72-データモデル)の有無と行数を調べる。

[取得先の選択](../Concept.md#ストアでの取得先の選択)は `LibrarySource` に保持する。`UpdateLibrary` は選択が変更された場合に `LibURL` を切り替え、Power Query の 4 テーブルを更新し、新しい `ShaderLibrary` を検証してから公開する。`ReloadLibrary` は現在のモデルを読み直す。検証が失敗しても検証済みのライブラリは保持される。`EffectPlugin` は停止するまで起動時の参照を使う。

## 関数監視と常駐描画

```mermaid
classDiagram
    direction TB
    class RenderForm {
        +Boolean IsRunning
        +Boolean IsBusy
        -watcher_FunctionsTriggered(batch)
    }
    class FunctionWatcher {
        +StartWatching(source, functions)
        +StopWatching()
        +Event FunctionsTriggered(batch)
        +Event Closing()
    }
    class Workbook["Excel.Workbook"]
    class FormulaAnalyzer {
        +String BranchPath
        +Analyze(cell, functions) FunctionBatch
        +FunctionNames(formulaText) Collection
    }
    class FunctionBatch {
        +Long Count
        ~Add()
        ~Append()
        ~Seal()
        +FunctionName(index) String
        +ResultCell(index) Range
        +SourceAddresses(index) Collection
    }
    RenderForm --> FunctionWatcher : WithEvents watcher
    FunctionWatcher --> Workbook : WithEvents book
    FunctionWatcher --> ExcelWindowHost : view
    FunctionWatcher ..> FormulaAnalyzer : Analyze
    FormulaAnalyzer ..> FunctionBatch : Add
    FunctionWatcher ..> FunctionBatch : Append
    RenderForm --> EventDispatcher : Publish
    EventDispatcher ..> FunctionBatch : SpellTriggered
```

`FunctionWatcher` は入力や再計算を受けて表示中の数式を調べ、発動した関数を全件まとめて `FunctionsTriggered` で通知する。`RenderForm` は描画対象のバッチを設定し、`EventDispatcher` を通じて同じ `FunctionBatch` を購読者に公開する。

## プラグインの登録と描画要求

```mermaid
classDiagram
    direction TB
    class IArcanulaPlugin {
        <<interface>>
        +String Id
        +Activate()
        +Deactivate()
        +Terminate()
    }
    class PluginManager {
        +Register(plugin)
        +SetEnabled(pluginId, enabled)
        +IsEnabled(pluginId) Boolean
        +Terminate()
    }
    class EventDispatcher {
        +Publish(batch)
        +Event SpellTriggered(batch)
    }
    class SheetRenderer {
        ~BeginBatch(batch)
        +VisibleCount(batch) Long
        +QueueEffect()
        +QueueSpellName()
        ~Present(frame)
        ~EndBatch()
    }
    ArcanulaApplication *-- PluginManager : Plugins
    ArcanulaApplication ..> EffectPlugin : Initialize
    ArcanulaApplication --> SpellNamePlugin : Initialize / ShowSingles
    PluginManager --> "0..*" IArcanulaPlugin
    EffectPlugin ..|> IArcanulaPlugin
    EffectPlugin --> EventDispatcher : WithEvents
    EffectPlugin --> ShaderLibrary : snapshot
    EffectPlugin --> SheetRenderer : QueueEffect
    SpellNamePlugin ..|> IArcanulaPlugin
    SpellNamePlugin --> EventDispatcher : WithEvents
    SpellNamePlugin --> FormulaAnalyzer : FunctionNames
    SpellNamePlugin --> SpellNameGenerator : Generate
    SpellNamePlugin --> SheetRenderer : QueueSpellName
    RenderForm --> EventDispatcher : Publish
    RenderForm --> SheetRenderer : BeginBatch / Present / EndBatch
    SheetRenderer --> RenderOptions : MaxEffects / FrameCount
    SheetRenderer ..> ExcelWindowHost : tracks cells
    SheetRenderer ..> SheetOverlay : creates
    SheetRenderer ..> OpenGLPass : creates
    SheetRenderer ..> SpellNamePass : creates
    SheetRenderer ..> OpenGLFrame : RenderBatch
```

`EffectPlugin` は有効な間だけ `SpellTriggered` を購読し、`SheetRenderer` が選んだ呼び出し（既定では先頭 5 件）のシェーダーを指定する。`=IF(A1>0,SUM(B1:B3),AVERAGE(C1:C3))` なら IF と選択側の関数が同じ結果セルで 2 件を使う。

`SpellNamePlugin` は描画対象の結果セルごとに一度、`FormulaAnalyzer.FunctionNames` で数式全体の関数を抽出する。上の例では選択側にかかわらず `SpellNameGenerator` が **ISUAGE** を返す。名前の表示はエフェクトの件数に含めない。

通知後に `SheetRenderer` が `OpenGLPass` と `SpellNamePass` を別々のコレクションにまとめ、`OpenGLFrame.RenderBatch` に渡す。再生中に別の通知が届いても進行中の描画は上書きしない。[プラグインの管理と依存性注入](../Concept.md#プラグインの管理と依存性注入)も参照。

## 描画先とシート合成

```mermaid
classDiagram
    direction TB
    class OpenGLFrame {
        +Render()
        +RenderBatch(passes, frameCount, names, settings)
        +CancelRender()
    }
    class OpenGLPass {
        +Boolean IsPreview
        +Prepare()
        +Draw(gl, progress)
        +ReleaseResources(gl)
    }
    class IOpenGLTarget {
        <<interface>>
        +Long PixelWidth
        +Long PixelHeight
        +Bind()
        +Activate()
        +IsCurrent() Boolean
        +Present()
        +Unbind()
    }
    class SheetOverlay {
        +Initialize(position, capture, settings)
        ~BindText(gl, area)
    }
    class ExcelWindowHost {
        +GetVisibleField()
        +TrackSheet()
        +FitReferencePoints()
        +IsSheetCurrent()
        +StopTracking()
    }
    class FormulaReferences {
        +GetVisibleSources() Collection
    }
    class SheetBitmap {
        +Capture()
        +PresentAlpha()
    }
    OpenGLFrame *-- OpenGL4 : gl
    OpenGLFrame ..> RenderOptions : FramesPerSecond / SpellOpacity
    SheetOverlay --> RenderOptions : SourceMargin
    OpenGLFrame ..> OpenGLPass : RenderBatch
    OpenGLFrame ..> SpellNamePass : RenderBatch
    OpenGLFrame *-- "0..1" FontAtlas
    FontAtlas ..> SheetBitmap : rasterize glyphs
    SpellNamePass --> FontAtlas : Glyph / Bind
    SpellNamePass --> ExcelWindowHost : FieldArea / ResultArea
    SpellNamePass ..> SheetOverlay : BindText
    SpellNamePass --> "0..1" IOpenGLTarget : target
    OpenGLPass ..> OpenGL4 : uses
    OpenGLPass --> "0..1" IOpenGLTarget : destination
    IOpenGLTarget <|.. SheetOverlay : Implements
    SheetOverlay ..> OpenGL4 : uses
    SheetOverlay --> ExcelWindowHost : tracker
    SheetOverlay *-- "0..1" SheetBitmap : bitmap
    ExcelWindowHost ..> FormulaReferences : GetVisibleSources
```

| 描画先 | `OpenGLPass` の `destination` | 表示方法 |
| --- | --- | --- |
| フォーム内プレビュー | `Nothing` | `OpenGL4.SwapBuffers` で表示する。 |
| シート上の発光 | `SheetOverlay`（`capture = False`） | 描画結果を `SheetBitmap` に読み戻し、`PresentAlpha` で重ねる。 |
| シート上の屈折 | `SheetOverlay`（`capture = True`） | `SheetBitmap.Capture` で背景を一度だけ取得し、テクスチャとして使う。 |

参照セルを使うシェーダーでは、`SheetOverlay` が `ExcelWindowHost.FitReferencePoints` を呼び出す。`FormulaReferences` が表示範囲内の参照セルを選び、`ExcelWindowHost` が座標に変換する。

魔法名の初回表示時に `FontAtlas` が文字を GDI で描き、OpenGL コンテキストごとに 1 枚のテクスチャに保存する。`SpellNamePass` は結果セル付近に独立した透明ウィンドウを用意し、各フレームでエフェクトの後に同じ進捗率で文字を描く。
