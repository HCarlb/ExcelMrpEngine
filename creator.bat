@echo off
setlocal enabledelayedexpansion

REM ===========================================================
REM Usage: create_solution_structure.bat [AppName]
REM Example: create_solution_structure.bat MyPlanningApp
REM If AppName is omitted, defaults to "ProductionPlanning"
REM ===========================================================

IF "%~1"=="" (
    set ROOT=AppName
) ELSE (
    set ROOT=%~1
)

echo Creating solution root: %ROOT%
mkdir "%ROOT%" 2>nul
cd "%ROOT%"

REM ===========================================================
REM misc folders
REM ===========================================================
mkdir "doc" 2>nul
mkdir ".github" 2>nul
echo ## Purpose > ".github\copilot-instructions.md" 

REM ===========================================================
REM src root
REM ===========================================================
mkdir "src" 2>nul

REM ===========================================================
REM Domain
REM ===========================================================
mkdir "src\%ROOT%.Domain" 2>nul
mkdir "src\%ROOT%.Domain\Common" 2>nul
mkdir "src\%ROOT%.Domain\Common\Entities" 2>nul
mkdir "src\%ROOT%.Domain\Common\ValueObjects" 2>nul
mkdir "src\%ROOT%.Domain\Common\Enums" 2>nul
mkdir "src\%ROOT%.Domain\Common\Events" 2>nul

mkdir "src\%ROOT%.Domain\Users" 2>nul
mkdir "src\%ROOT%.Domain\Products" 2>nul
mkdir "src\%ROOT%.Domain\Resources" 2>nul
mkdir "src\%ROOT%.Domain\Customers" 2>nul
mkdir "src\%ROOT%.Domain\Routings" 2>nul
mkdir "src\%ROOT%.Domain\Calendars" 2>nul
mkdir "src\%ROOT%.Domain\Production" 2>nul
mkdir "src\%ROOT%.Domain\Inventory" 2>nul
mkdir "src\%ROOT%.Domain\DemandPlanning" 2>nul
mkdir "src\%ROOT%.Domain\Orders" 2>nul
mkdir "src\%ROOT%.Domain\Jobs" 2>nul
mkdir "src\%ROOT%.Domain\Logging" 2>nul
mkdir "src\%ROOT%.Domain\Services" 2>nul

REM ===========================================================
REM Application
REM ===========================================================
mkdir "src\%ROOT%.Application" 2>nul
mkdir "src\%ROOT%.Application\Common" 2>nul
mkdir "src\%ROOT%.Application\Common\Interfaces" 2>nul
mkdir "src\%ROOT%.Application\Common\Behaviors" 2>nul
mkdir "src\%ROOT%.Application\Repositories" 2>nul

mkdir "src\%ROOT%.Application\Jobs" 2>nul
mkdir "src\%ROOT%.Application\Jobs\Commands" 2>nul
mkdir "src\%ROOT%.Application\Jobs\Queries" 2>nul

mkdir "src\%ROOT%.Application\MRP" 2>nul
mkdir "src\%ROOT%.Application\MRP\Commands" 2>nul
mkdir "src\%ROOT%.Application\MRP\Services" 2>nul

mkdir "src\%ROOT%.Application\Inventory" 2>nul
mkdir "src\%ROOT%.Application\Inventory\Commands" 2>nul
mkdir "src\%ROOT%.Application\Inventory\Queries" 2>nul

mkdir "src\%ROOT%.Application\Demand" 2>nul
mkdir "src\%ROOT%.Application\Demand\Commands" 2>nul
mkdir "src\%ROOT%.Application\Demand\Queries" 2>nul

mkdir "src\%ROOT%.Application\Orders" 2>nul
mkdir "src\%ROOT%.Application\Orders\Commands" 2>nul
mkdir "src\%ROOT%.Application\Orders\Queries" 2>nul

mkdir "src\%ROOT%.Application\Products" 2>nul
mkdir "src\%ROOT%.Application\Products\Commands" 2>nul
mkdir "src\%ROOT%.Application\Products\Queries" 2>nul

mkdir "src\%ROOT%.Application\Resources" 2>nul
mkdir "src\%ROOT%.Application\Resources\Commands" 2>nul
mkdir "src\%ROOT%.Application\Resources\Queries" 2>nul

mkdir "src\%ROOT%.Application\Users" 2>nul
mkdir "src\%ROOT%.Application\Users\Commands" 2>nul
mkdir "src\%ROOT%.Application\Users\Queries" 2>nul

REM ===========================================================
REM Infrastructure (Dapper + PostgreSQL + FluentMigrator space)
REM ===========================================================
mkdir "src\%ROOT%.Infrastructure" 2>nul

REM DB / Dapper
mkdir "src\%ROOT%.Infrastructure\Database" 2>nul
mkdir "src\%ROOT%.Infrastructure\Database\Sql" 2>nul
mkdir "src\%ROOT%.Infrastructure\Persistence" 2>nul
mkdir "src\%ROOT%.Infrastructure\Persistence\Dapper" 2>nul

REM FluentMigrator project space
mkdir "src\%ROOT%.Infrastructure\Migrations" 2>nul
mkdir "src\%ROOT%.Infrastructure\Migrations\Scripts" 2>nul

REM Jobs integration
mkdir "src\%ROOT%.Infrastructure\Jobs" 2>nul
mkdir "src\%ROOT%.Infrastructure\Jobs\Scheduling" 2>nul
mkdir "src\%ROOT%.Infrastructure\Jobs\Execution" 2>nul

REM Logging, security, misc services
mkdir "src\%ROOT%.Infrastructure\Logging" 2>nul
mkdir "src\%ROOT%.Infrastructure\Security" 2>nul
mkdir "src\%ROOT%.Infrastructure\Services" 2>nul

REM ===========================================================
REM WebApi (Backend API for Web UI / Excel Add-in integration)
REM ===========================================================
mkdir "src\%ROOT%.WebApi" 2>nul
mkdir "src\%ROOT%.WebApi\Controllers" 2>nul
mkdir "src\%ROOT%.WebApi\Models" 2>nul
mkdir "src\%ROOT%.WebApi\Models\Requests" 2>nul
mkdir "src\%ROOT%.WebApi\Models\Responses" 2>nul
mkdir "src\%ROOT%.WebApi\Configuration" 2>nul
mkdir "src\%ROOT%.WebApi\Filters" 2>nul

REM ===========================================================
REM Jobs (Worker / service to run MRP, cleanup, etc.)
REM ===========================================================
mkdir "src\%ROOT%.Jobs" 2>nul
mkdir "src\%ROOT%.Jobs\HostedServices" 2>nul
mkdir "src\%ROOT%.Jobs\Configuration" 2>nul

REM ===========================================================
REM Contracts (shared DTOs, API contracts)
REM ===========================================================
mkdir "src\%ROOT%.Contracts" 2>nul
mkdir "src\%ROOT%.Contracts\Jobs" 2>nul
mkdir "src\%ROOT%.Contracts\Mrp" 2>nul
mkdir "src\%ROOT%.Contracts\Demand" 2>nul
mkdir "src\%ROOT%.Contracts\Orders" 2>nul
mkdir "src\%ROOT%.Contracts\Products" 2>nul

REM ===========================================================
REM Web UI placeholder (SPA / MVC / Razor Pages)
REM ===========================================================
mkdir "src\%ROOT%.WebUI" 2>nul
mkdir "src\%ROOT%.WebUI\ClientApp" 2>nul
mkdir "src\%ROOT%.WebUI\wwwroot" 2>nul
mkdir "src\%ROOT%.WebUI\Pages" 2>nul
mkdir "src\%ROOT%.WebUI\Components" 2>nul

REM ===========================================================
REM Excel Add-in placeholder (VSTO or Office JS add-in host)
REM ===========================================================
mkdir "src\%ROOT%.ExcelAddIn" 2>nul
mkdir "src\%ROOT%.ExcelAddIn\AddIn" 2>nul
mkdir "src\%ROOT%.ExcelAddIn\Configuration" 2>nul
mkdir "src\%ROOT%.ExcelAddIn\Interop" 2>nul
mkdir "src\%ROOT%.ExcelAddIn\Services" 2>nul

REM ===========================================================
REM Tests root
REM ===========================================================
mkdir "tests" 2>nul

REM Domain tests
mkdir "tests\%ROOT%.Domain.Tests" 2>nul

REM Application tests
mkdir "tests\%ROOT%.Application.Tests" 2>nul

REM Infrastructure tests
mkdir "tests\%ROOT%.Infrastructure.Tests" 2>nul

REM WebApi tests (integration / functional)
mkdir "tests\%ROOT%.WebApi.Tests" 2>nul

REM WebUI tests (UI / component / integration tests)
mkdir "tests\%ROOT%.WebUI.Tests" 2>nul

REM Excel Add-in tests
mkdir "tests\%ROOT%.ExcelAddIn.Tests" 2>nul

echo.
echo Folder structure created for solution "%ROOT%" under:
echo   %CD%
echo.
echo Next steps:
echo   - Create .sln and .csproj files under src\%ROOT%.*
echo   - Add FluentMigrator project(s) under src\%ROOT%.Infrastructure\Migrations
echo   - Implement Web UI in src\%ROOT%.WebUI and Excel add-in in src\%ROOT%.ExcelAddIn
echo   - Add test projects under tests\%ROOT%.*.Tests
echo.
pause
endlocal