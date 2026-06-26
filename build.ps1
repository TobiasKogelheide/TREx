# build.ps1
# Build the Excel-DNA add-in from the repository root.

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$Project = Join-Path $PSScriptRoot "src\TREx\TREx.csproj"

dotnet restore $Project
dotnet build $Project -c Release

Write-Host ""
Write-Host "Build complete. Look for the packed xll under:" -ForegroundColor Green
Write-Host "  src\TREx\bin\Release\net48\publish"
