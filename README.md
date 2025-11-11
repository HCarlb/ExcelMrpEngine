# Excel MRP Engine

A VBA-powered Material Requirements Planning (MRP) engine for Microsoft Excel that performs multi-level production planning and scheduling.

## Features

### Planning Capabilities
- **Multi-level Bill of Materials (BOM)** - Handles complex product structures with dependent demand explosion
- **Lot Sizing Techniques**: 
  - Lot-for-Lot (L4L)
  - Lot-for-Lot with Rounding (RND)
  - Fixed Order Quantity (FOQ)
- **Advanced Scheduling**:
  - Backward scheduling from due dates
  - Calendar-aware scheduling with production calendars
  - Resource-based routing with processing times
  - Safety time offsets and procurement lead times
- **Scrap Management** - Accounts for product and component scrap rates
- **Safety Stock** - Handles negative stock and safety stock requirements

### Technical Features
- Configurable logging with debug levels
- Efficient low-level code calculation for BOM processing
- Projected stock calculation across all products
- Capacity usage tracking by resource

## Data Model

### Inputs

The MRP engine reads from Excel tables (ListObjects) on specific worksheets:

| Worksheet | Table Name | Description |
|-----------|------------|-------------|
| Products | TableProducts | Product master data (type, lot sizing, scrap rate, lead time, safety stock) |
| Resources | TableResources | Resource master data |
| Calendars | TableCalendars | Production calendars with time slots per resource |
| Routing | TableRouting | Routing data (product-resource mapping, processing time, lead time) |
| Bill of Materials | TableBOM | BOM structure with components and quantities |
| Balance on Hand | TableBOH | Initial inventory levels |
| Indep. Demands | TableIndepDemands | Customer demands and forecasts |
| Orders | TableOrders | Existing orders (ongoing, released, firmed) |

### Outputs

Results are written to output sheets:

- **OutputOrders** - Planned production and purchase orders with detailed timestamps:
  - `StartTimeFirstPiece` - When first piece starts processing
  - `EndTimeFirstPiece` - When first piece completes
  - `StartTimeLastPiece` - When last piece starts processing
  - `EndTimeLastPiece` - When last piece completes (batch completion)
  - `DueTime` - Final deadline (when in stock)
- **OutputDemands** - Independent and dependent demands
- **OutputCapacityUsage** - Resource utilization

## Running the MRP

### Quick Start
1. Open `ExcelMrpEngine.xlsm`
2. Populate input tables with your data
3. Run the macro: `ExecuteMRP` (or press assigned shortcut)
4. Review results in output sheets

### Initial Setup of Empty Workbook

To create a new MRP workbook from scratch with all required tables and sample data:

1. **Create a new Excel workbook** or open an existing one
2. **Enable macros** and import the VBA modules from this repository
3. **Run the setup macro**: `BuildWorkbook` (located in `InitialSetup.bas`)
4. **Confirm the action** when prompted (this will create/overwrite sheets)

The `BuildWorkbook` macro will automatically create:
- All required input worksheets (Products, Bill of Materials, Resources, etc.)
- Properly named Excel tables with correct column headers
- Sample pedagogical data demonstrating:
  - A 3-level product structure (Final Assembly → Sub-Assembly → Raw Material)
  - Different lot-sizing methods (FOQ, L4L, L4LR)
  - Make vs Buy products
  - Multi-day production calendars
  - Customer demands and initial inventory

**Sample Data Overview:**
- **PROD-A** (Final Assembly - MAKE, FOQ lot size 100)
- **PROD-B** (Sub-Assembly - MAKE, L4L)
- **PROD-C** (Raw Material - BUY, L4LR)
- Two resources (R1: Assembly Station, R2: Machining Center)
- 5 working days of production calendar (Nov 10-14, 2025)
- Two customer orders for PROD-A (50 and 30 units)

After running `BuildWorkbook`, you can immediately run `ExecuteMRP` to see the MRP engine in action with the sample data, or clear the sample data and replace it with your own.

### Configuration

Adjust settings in `Policies.bas`:
- `LOGGER_LOGLEVEL` - Set logging verbosity (DebugLevel, InfoLevel, WarnLevel, ErrorLevel)

## Architecture

### Key Components

- **`Main.bas`** - Entry point (`ExecuteMRP` macro)
- **`Services_MrpEngine.cls`** - Core MRP algorithm
  - Product-by-product processing in low-level code order
  - Demand netting with available stock and existing orders
  - Order generation using lot-sizing factories
  - Backward scheduling with resource assignment
- **`Services_MrpEngineContextLoader.cls`** - Loads data from Excel tables into domain models
- **`Services_SheetWriter.cls`** - Writes results back to Excel
- **`Factories_OrderFactory*.cls`** - Lot-sizing implementations (L4L, FOQ, RND)
- **`Models_*.cls`** - Domain entities (Product, Order, Demand, BOM, Routing, etc.)

### Scheduling Logic

Orders are backward-scheduled from the due date:
1. **EndTimeLastPiece** = DueTime - SafetyTime
2. **EndTimeFirstPiece** = EndTimeLastPiece - ProcessingTime
3. **StartTimeLastPiece** = EndTimeLastPiece - LeadTime
4. **StartTimeFirstPiece** = EndTimeFirstPiece - LeadTime

When production calendars are defined, the engine uses calendar-aware scheduling; otherwise it falls back to simple date arithmetic.

## Requirements

- Microsoft Excel 2016 or later (tested on Excel 2016 and Excel 365)
- Macros must be enabled

## Development

The codebase follows VBA best practices with:
- Class-based architecture with clear separation of concerns
- Factory pattern for lot-sizing strategies
- Extensive logging for debugging
- Modular design for easy extension

For detailed development guidelines, see `.github/copilot-instructions.md`.

## License

*(Add your license information here)*

