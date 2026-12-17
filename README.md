# TOUHOKU (PCA) WEIGHT SOLUTION
Solution to help 西山 team of エマール group transfer data faster for 東北 (プレキャス) 重量 type normal from 文化シャッター partner.

## MASK
<p align='center'>
<img src='pic/0.png'></img>
</p>

## USE
- Microsoft Excel must be installed. The app starts its own hidden Excel and closes it when done; Excel windows you already have open are left alone.
- Close the template in Excel before you pick it. A file that is read-only or open elsewhere is refused before any question.
- When the workbook has several sheets, the app asks which one to fill (Enter = the active sheet).
- Counts accept `12`, full-width `１２`, `1,500` and empty (= 0). Anything else is asked again. Yes/no questions take `1` or `0`.
- An item answered `0` or left empty is not written, so the template's value stays. The app warns when the sheet already looks filled (its name ends with 様邸).
- Before saving, a copy of the file is kept next to it as `<name>_backup.xlsx`. If saving fails, you can retry, or the app prints every answer so nothing is lost.

## CODE DEMO
```vb
''' <summary>
''' 運賃 (2トン車).
''' </summary>
''' <param name="plan">Cells to write.</param>
''' <param name="truck2Ton">Selection.</param>
Friend Sub Fare(plan As WritePlan, truck2Ton As Boolean)
    If truck2Ton Then
        plan.SetNumber("BA150", 1)
    End If
End Sub
```

### PACKAGES
<img src='pic/1.png' align='left' width='3%' height='3%'></img>
<div style='display:flex;'>

- Microsoft.Office.Interop.Excel » 15.0.4795.1001

</div>

## UPDATE
At start the app reads the latest version from `ver/Touhoku Pca Weight` in the Tynab/Tynab repository and compares it with its own `AssemblyVersion`.
When it is newer, the app asks first, then downloads the one `.msi` attached to the GitHub release
`v<version>` of this repository and runs it only when its SHA-256 matches the digest GitHub shows for that file.
When the release has no digest, or anything fails, the app keeps running and offers to open the release page.
Network calls time out after 10 seconds, and the download window closes with Esc or Alt+F4.

To publish an update: set the same version in `AssemblyInfo.vb`, the `.vbproj` and the setup project,
build the MSI, create the release `v<version>` from that commit with the MSI as its only `.msi` asset, then update `ver/Touhoku Pca Weight`.

## BUILD
- Restore: `nuget restore "Touhoku Pca Weight/packages.config" -PackagesDirectory packages`.
- App: `msbuild "Touhoku Pca Weight\Touhoku Pca Weight.vbproj" /p:Configuration=Release` (.NET Framework 4.8.1).
- Tests: `dotnet test "Touhoku Pca Weight.Tests\Touhoku Pca Weight.Tests.vbproj"`.
- Installer: build `Touhoku Pca Weight Setup` in Visual Studio with the Installer Projects extension.
- CI builds the app and runs the tests on every pull request.
