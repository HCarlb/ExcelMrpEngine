## Purpose
Short, actionable guidance for AI coding agents editing the ExcelMrpEngine VBA codebase. Focus on where to make safe changes, architecture, data flows, and concrete examples to avoid breaking workbook expectations.

## Big picture
- This repository is a single Excel macro-enabled workbook (`ExcelMrpEngine.xlsm`) implementing a VBA MRP engine.
- High-level flow: `Services_MrpEngineContextLoader.Load` -> `Services_MrpEngine.Run` (entry: `MRP.ExecuteMRP`) -> results written by `Services_SheetWriter` to output sheets.
- State is kept in `Models_MrpEngineContext` (Scripting.Dictionary collections for Products, Boms, Inventories, Demands, Orders, Routings, Resources). The engine mutates these collections and returns a `Models_MrpEngineResult`.

## Entry points & runtime
- User-run macro: `MRP.ExecuteMRP` (start here when running full scenario).
- Context loader: `Services_MrpEngineContextLoader.Load(wb As Workbook)` reads named Excel tables into the `Models_MrpEngineContext` object.
- Writer: `Services_SheetWriter` writes outputs into sheets (bulk writes using arrays for performance).

## Key files to reference (examples)
- `MRP.bas` — macro entry, error handling, wiring of loader/engine/writer.
- `Services_MrpEngine.cls` — core algorithm: low-level code ordering, product loop, demand/order netting, creation of planned orders.
- `Services_MrpEngineContextLoader.cls` — mapping from Excel ListObjects (tables) into model objects. Table names are hard-coded here; changing them must be deliberate.
- `Services_SheetWriter.cls` and `Services_SheetManager.cls` — output sheet creation/management and efficient array writes.
- `Factories_*` and `IDemandFactory.cls`/`IOrderFactory.cls` — lot-sizing and demand/order factory patterns.
- `Models_*.cls` — entity models and small utilities (many implement `Clone` or `Initialize`).
- `Globals.bas` — logging configuration, error constants, sheet/table/column names, enum text values, and system policies.

## Important table & sheet names (do not rename lightly)
The loader expects specific worksheet tables and table names (see `Services_MrpEngineContextLoader`):
- `Products` -> table `TableProducts`
- `Resources` -> table `TableResources`
- `Bill of Materials` -> table `TableBOM`
- `Routing` -> table `TableRouting`
- `Balance on Hand` -> table `TableBOH`
- `Indep. Demands` -> table `TableIndepDemands`
- `Orders` -> table `TableOrders`

Output sheets created/used by `MRP.WriteResults` / `Services_SheetWriter`:
- `OutputOrders`, `OutputDemands`, `OutputCapacityUsage`, `OutputProjStock`

If you change column names or table names, update the corresponding `tbl.ListColumns("...").Index` lookups in the loader.

## Conventions & patterns to follow
- Use the global `Logger` object (ILogger interface) with methods `LogDebug`, `LogInfo`, `LogWarn`, `LogError` instead of Debug.Print for consistent output and filtering. Logging level is set in `Globals.bas` via `LOGGER_LOGLEVEL` constant.
- Raise domain errors with `err.Raise` using constants in `Globals.bas` (e.g., `ERR_DATA_NOT_FOUND`, `ERR_DIVIDE_BY_ZERO`) — callers expect these errors.
- Work with `Scripting.Dictionary` via `CreateObject("Scripting.Dictionary")` and VBA `Collection` for lists. Many methods assume these types; preserve them on refactors.
- Factories implement interfaces (`IOrderFactory`, `IDemandFactory`). To add a new lot-sizing method, implement `IOrderFactory` and wire `Models_ProductEntity.GetOrderFactory`.
- Model methods: prefer `.Clone` when duplicating domain objects (existing code relies on cloning to avoid mutating original collections).

## Debugging & developer workflows
- To run full flow: open `ExcelMrpEngine.xlsm` and invoke macro `ExecuteMRP` (or run `MRP.ExecuteMRP` in VBE). The workbook contains the tables the loader expects.
- To get verbose logs: set `LOGGER_LOGLEVEL = LogLevel.DebugLevel` in `Globals.bas` and use the Immediate window (Ctrl+G) in the VBA editor to view `Debug.Print` output.
- Use breakpoints inside the VBE (F9) and step through `MRP.ExecuteMRP` to inspect `ctx` (a `Models_MrpEngineContext`) and its dictionaries.
- Unit-ish tests: look at `Tests_DemandFactory.cls` and `Tests_OrderFactory.cls` for example test macros. Tests are VBA subs — run them from VBE.

## Safe edit rules (for AI agents)
- Do not rename or remove Excel ListObjects (tables) or their column names unless you update `Services_MrpEngineContextLoader` accordingly.
- Preserve public API names used across files: `Models_MrpEngineContext` properties (`Boms`, `Products`, `Demands`, `Orders`, `Inventories`, `Routings`, `Resources`) and `Services_MrpEngine.Run` signature.
- Prefer small, local changes. If changing data shape (e.g., adding a property to models), update loader, engine processing, and writers together.
- When adding new error codes, add them to `Globals.bas` (keep numbers in range vbObjectError + 1000 to 1999) and handle them in `MRP.ExecuteMRP` if appropriate.

## Concrete examples (to reuse in patches)
- Sorting demands/orders: call `SortCollectionByDueTime coll` (in `Helpers.bas`).
- Create an order using factory: `Set orderFac = Product.GetOrderFactory(): orderFac.Create Product, dueTime, outOrders, qty` (see `Services_MrpEngine.CreateOrdersForMakeAndBuyProducts`).

## When to ask a human
- If a change requires renaming a workbook table, or changes expected output sheet names, confirm with a human and update the loader/writer mapping.
- If adding a new public API surface (new service class or model property), ask for intended backwards-compatibility and update all call sites.

---
If anything above is unclear or you'd like a shorter or more detailed version (e.g., a checklist for contributing a new factory), tell me which part to expand and I will update this file.
