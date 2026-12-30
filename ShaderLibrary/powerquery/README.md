# Power Query setup

Run `OpenArcanula` from **Alt + F8** or click **Open Arcanula Store** in a distribution workbook. On first use, check the library location and choose **OK** to register and refresh the queries. **Cancel** leaves the workbook queries unchanged. Use **Update library** to retry or refresh the library. Once the effects appear, choose **Start rendering**. Run `StopArcanula` to stop. Opening the store also stops the current renderer.

## Switch between a clone and the published library

In the store, **Browse...** accepts a clone root or the `ShaderLibrary` directory containing `manifest.json` and `effect-mappings.json`. Check the displayed path, choose **Update library**, then **Start rendering**. To return to the published source, choose **GitHub** or **Published URL** and update again. Closing the store before updating discards the selection.

An explicit switch changes `LibURL`. A custom HTTPS endpoint can be kept in the connection-only `RawBaseUrl` query. Complex M expressions remain under manual control. Use `LibURL` for all content queries. See [source selection (JA)](../../Concept.md#ストアでの取得先の選択).

## Manual setup

These `.pq` files are individual Power Query M expressions. Create queries in Excel with the matching names, then paste each file's contents into **Advanced Editor**.

1. Create a connection-only query named `LibURL`. For a published library, paste the quoted URL from [RawBaseUrl.pq](RawBaseUrl.pq) and adjust the owner, repository, and branch to match the published files. For a local library, use a quoted absolute path such as `"C:\Projects\Arcanula\ShaderLibrary"`.
2. Create the connection-only helper `ShaderDefinitions` from [ShaderDefinitions.pq](ShaderDefinitions.pq).
3. Create `ShaderManifest`, `ShaderSources`, `EffectMappings`, and `RenderSettings` with the expressions in the corresponding files.
4. Load `ShaderManifest`, `ShaderSources`, `EffectMappings`, and `RenderSettings` to the Data Model. See [the Data Model overview (JA)](../../Concept.md#72-データモデル).
5. In `ShaderSources`, `ShaderID` plus `Stage` identifies one GLSL source. In `ShaderManifest`, `ResourcesJson` and `WorkGroupJson` retain structured metadata as JSON text for VBA to parse.
6. Refresh the queries, open `DebugForm`, and click **RefreshShaderStages**. Select either stage of `render.fullscreen` and click **PreviewShader**. The preview displays a blue fullscreen quad. The text box below it shows the result or the error log.
7. Select either stage of `effect.ripple` and left-click the preview. A ripple expands from the click over 50 frames. **PreviewShader** starts it at the center. If the shader is missing, check that the configured library includes `shaders/effects/ripple.frag` and refresh the Data Model before reloading the list.
8. Select `effect.converge` to preview four sample beams. To use actual references, enter `=SUM(A1:A3,C2)` in D5, select D5 and click **PlayOverlay**. Keep all five cells visible in the same pane.

`ShaderDefinitions` expands the manifest and resource profiles. `ShaderSources` loads one `compute` row per compute shader and one `vertex` and one `fragment` row per raster program. You can inspect all three source types in `DebugForm`. Previews and worksheet effects use raster programs.

## Shared resources and playback settings

[ShaderDefinitions.pq](ShaderDefinitions.pq) resolves each `resourceProfile` from [resource-profiles.json](../resource-profiles.json). The bundled worksheet effects each specify a `fragment` and use the vertex shader from their profile. To supply your own vertex shader, specify both vertex and fragment in `stages`. To define resources individually, use `resources` with `stages` and omit `resourceProfile`.

Set `renderSettings` in [manifest.json](../manifest.json) to `"render-settings.json"`. [RenderSettings.pq](RenderSettings.pq) loads the [six required settings](../render-settings.json) as `Name` and numeric `Value` columns. After editing the library, choose **Update library**, then **Start rendering** to apply the validated settings. A missing or empty settings table prevents loading the library.

## Publishing worksheet effects

[effect-mappings.json](../effect-mappings.json) is the published list of functions. Each object pairs an English Excel function name with one raster shader. The leading function must be mapped. The resident renderer also plays mapped calls in the selected IF branch, up to three effects per event by default. To add a function, append an object such as `{"FunctionName":"PRODUCT","ShaderID":"effect.converge"}` to the array. Names must be unique after trimming and ignoring case. A program needs a vertex stage, a fragment stage and an active `uSheetMode` uniform.

With **Spell names** set to **Composite**, `=IF(A1>0,SUM(B1:B3),AVERAGE(C1:C3))` shows lightning with either blue beams or green waves. Both branches display **ISUAGE**.

For the README gallery, put English and Japanese alt text in the shader's optional `description` field in [manifest.json](../manifest.json), for example `"Ripples spread from the result cell / 結果セルから広がる波紋"`. All functions using that shader share the description. Power Query ignores this field. To supply arguments and a result for a function demo, edit [examples.json](../../tools/demos/examples.json).

Shaders that use direct references can opt in with `uniform int uSourceCount` and `uniform vec2 uSources[32]`. Positions use the same bottom-left pixel coordinates as `uOrigin`. Handle zero visible sources.

Run `.\Tests\Test-EffectMappings.ps1` from the project root. Publish the validated JSON alongside `manifest.json` and the shader files. The workbook downloads the mappings as data and keeps its Power Query formulas unchanged. Users can update the same workbook to receive added or removed functions.
