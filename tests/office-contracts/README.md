# Independent Office contract checks

This suite checks the data exchanged between the Office host, the portable analysis layer and the worksheet writer. Run both parts from the repository root using Node.js 20+ and a restored .NET 10 SDK environment.

```powershell
npm test --prefix tests/office-contracts
dotnet test tests/office-contracts/Execution/Execution.Tests.csproj -c Debug --no-restore
```

- [JavaScript readers and checks](js/) exercise typed cell values, range identity, acquisition, output plans and workbook safety. Preserve the distinctions between empty cells, text, Excel errors and numeric values.
- [Execution tests](Execution/) and [reference material](execution-reference/) cover lifecycle, transport, cancellation and response handling. A malformed, incomplete or stale reply must never reach the worksheet.
- [Fixtures](fixtures/) capture specific contracts. Preserve [integer token encodings](fixtures/integer-tokens/README.md) and [typed output examples](fixtures/typed-output/README.md). Keep expected results independent of the production reader.

For a new analysis, check exact identifiers, dimensions, numeric roles and unavailable results. Exercise a shortened report, a complete report and an output-only retry. Include controls that change one field and verify the reader refuses the invalid payload.

Use the [Office test guide](../../BESHStat.OfficeAddin/tests/README.md) for production editor, WebAssembly and live Excel workflows. [All verification commands](../../scripts/README.md)
