# Build and verification

## What was checked

- The workbook contains seven sheets, including its 576-row fictional ledger and eight-client lookup. Structural readback checks the native `vbaProject.bin`, sheet code names, seven standard modules, the named UserForm, its control persistence, and the worksheet button entrypoint.
- Headless LibreOffice recalculated the worksheet version. Base ILS 697,223.11, downside ILS 259,443.91, upside ILS 1,135,002.30, planning reserve ILS 174,305.78, and receipts WAPE 7.83% match an independent calculation. The middle sensitivity cell equals the base forecast. The dashboard image was rendered from the workbook, not painted to suggest the form ran.
- A direct GET to the [official BoI CSV endpoint](https://edge.boi.gov.il/FusionEdgeServer/sdmx/v2/data/dataflow/BOI.STATISTICS/EXR/1.0/RER_USD_ILS?format=csv&lastNObservations=10) returned ten observations with `SERIES_CODE`, `TIME_PERIOD` and `OBS_VALUE`. The response was used for schema verification only; it is not included.
- This does not establish that Excel has compiled or executed the VBA, nor that WinHTTP or GIF export behaves the same across desktop installations. [Excel for the web does not run VBA](https://support.microsoft.com/en-us/excel/work-with-vba-macros-in-excel-for-the-web).

## Desktop acceptance checklist

Use a fresh copy on Windows desktop Excel. If the file is blocked by Office policy, follow the policy or use the macro-free workbook. Do not enable macros globally.

1. Open the VBA editor and choose **Debug > Compile VBAProject**. Run `VerifyOffline` on the clean demo. It checks input guards, malformed CSV, scenario totals, the date boundary, the single-client roll-up and that the sensitivity center equals base.
2. Open the workbench. Search `C104`, then `Toolmaking`, then `zzzz`. Start from a client match, calculate, and check the selection, KPI values, six monthly rows and four chart traces. A no-match search should clear its result and report that no clients match. Enter a bad assumption, then correct it and recalculate.
3. Choose a manual USD/ILS rate, calculate and confirm that booked cash is unchanged. Choose **Refresh BoI FX** and inspect the observation date, source label and changed forecast. If offline or behind a blocking proxy, the cache should stay unchanged. Close without saving to keep the demo snapshot.
4. If chart rendering reports an error, the scenario numbers should remain usable. Validate the form layout at the intended display scale and confirm Excel opens the workbook after save/reopen.

## Reproducible source build

The pack route uses Python 3 with `xlsxwriter`, Go and the [xlflow project](https://github.com/harumiWeb/xlflow), pinned to commit `e01d6733cd94e39ef1fb433248d61a0525c93995`. Run `bash tools/build-pack.sh /absolute/path/to/xlflow-checkout`. The checkout is read-only during the build. The command generates a seed for the seven Excel document modules, joins it to the original workbook, and packs the source and UserForm into a new `.xlsm`. The script does not run VBA.

For the alternative desktop build, run `.\Build-Workbook.ps1` in Windows PowerShell on a machine with desktop Excel. It uses Excel's VBIDE to import local modules and build the UserForm. If allowed by policy, temporarily enable **Trust access to the VBA project object model** for this build only, then turn it off. Leave global macro execution settings unchanged; [Microsoft documents the distinction](https://learn.microsoft.com/en-us/office/vba/library-reference/concepts/security-notes-for-microsoft-office-solution-developers). Optional `-Verify`, `-VerifyChart` and `-VerifyLiveFx` invoke the built-in tests in that Excel instance. The last switch makes one real BoI request and restores the original demo cache afterward. The alternative build path itself was not run on Windows here.
