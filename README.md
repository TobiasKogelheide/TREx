# T-REx — Terminal-based R in Excel

T-REx is a Windows Excel add-in that connects Excel to a local R session. It lets you run R from worksheets, send data between Excel and R, create plots, run  scripts, and inspect the shared R environment from inside Excel.

![T-REx add-in ribbon and panes in Excel](docs/assets/trex_example.png)

## Main features

- Use R from Excel like an RStudio-style workspace: console, environment pane, helper pane, history, and plot support.
- Execute R code from worksheet cells.
- Bidirectional Excel/R communication: send data to R and write R results back to Excel.
- Create R plots inside Excel using ordinary R graphics code.
- R macro buttons: attach R code or scripts to worksheet buttons for one-click workflows.
- Script-based projects: organize larger analyses with project folders and external .R files.

## Download

Download the latest Windows 64-bit package from the repository's **Releases** page: [TREx-AddIn-v0.1.0-win-x64.zip](../../releases/latest/download/TREx-AddIn-v0.1.0-win-x64.zip)

```text
Releases -> Assets -> TREx-AddIn-v0.1.0-win-x64.zip
```

The downlaoded zip file contains:

```text
TREx-AddIn64-packed.xll
README.txt
r/
  start_bridge.R
  trex_bridge.R
  trex_console_client.R
```

## Requirements

- Windows 11
- 64-bit Microsoft Excel
- 64-bit R for Windows
- Internet access during first start if the required R packages are not installed yet

## Installation

### 1. Download the release ZIP

Download the latest version from the release assets.

### 2. Extract the ZIP

Extract the ZIP file. Keep the `.xll` file and the `r` folder together. The add-in needs the R bridge scripts at runtime. 

### 3. Unblock the `.xll` file if needed

Windows may block files downloaded from the internet.

Right-click:

```text
TREx-AddIn64-packed.xll
```

then choose:

```text
Properties -> Unblock -> OK
```

### 4. Add the folder as an Excel Trusted Location

In Excel, go to:

```text
File -> Options -> Trust Center -> Trust Center Settings -> Trusted Locations
```

Add the folder where you extracted the T-REx add-in. Close and restart Excel after adding the trusted location.

### 5. Load the add-in

In Excel, go to:

```text
File -> Options -> Add-ins
```

At the bottom of the dialog, choose:

```text
Manage: Excel Add-ins -> Go...
```
Then click **Browse...** and select:

```text
TREx-AddIn64-packed.xll
```

Confirm the dialogs. Excel should now show a **T-REx** tab in the Ribbon.

### 6. Configure R if necessary

T-REx tries to find R automatically. If it cannot find R, or if you want to use a specific R installation, open:

```text
T-REx -> Project -> Settings
```

Set the path to `R.exe`, for example:

```text
C:\Program Files\R\R-4.x.x\bin\x64\R.exe
```

### 7. Trust the workbook

Open the workbook in which you want to use R. Then select:

```text
T-REx -> Security -> Trust
```

T-REx requires explicit workbook trust before active R execution. This is intentional: R code can read files, write files, and run system commands.

### 8. Start the bridge

Select:

```text
T-REx -> Session -> Start Bridge
```

A terminal window should open and the bridge should listen on:

```text
http://127.0.0.1:8765
```

You can now use T-REx worksheet functions and Ribbon commands.

## Quick test

In an empty workbook, after starting the bridge, try:

```excel
=R_RUN("x <- 1:5")
```

and:

```excel
=R_GET("x^2")
```

## Basic workflow

A typical T-REx session is:

1. Open a workbook.
2. Select **T-REx -> Security -> Trust**.
3. Optionally select **T-REx -> Project -> Project Dir** to choose a project folder.
4. Select **T-REx -> Session -> Start Bridge**.
5. Run R code from worksheet formulas, selected cells, macro buttons, or project scripts.

## Main worksheet functions

### `R_RUN()`

Runs R Rode.

```excel
=R_RUN("x <- rnorm(100)")
```

Alternatively, you can run R code in cells, select one or more cells and press select the cell and press `ctrl + enter` to run R code.

### `R_GET()`

Evaluates an R expression and returns the result to Excel.

```excel
=R_GET("summary(x)")
```

### `R_CALL()`

Calls one R function with Excel-supplied arguments.

```excel
=R_CALL("mean"; R_VECTOR(A1:A100))
```

### `R_SOURCE_EXCEL()`

Runs an R script through the Excel-aware callback pathway. Scripts run this way can use `EXCEL_GET()`, `EXCEL_PUT()`, and `EXCEL_PLOT()`.

```excel
=R_SOURCE_EXCEL("scripts\\analysis.R")
```

### `R_PLOT_FILE()`

Runs plotting code and returns the generated image path.

```excel
=R_PLOT_FILE("plot(mtcars$wt, mtcars$mpg)")
```

## Excel-aware R helper functions

R code executed through the Excel-aware pathway can interact with the workbook directly.

```r
x <- EXCEL_GET("A1:A10", as = "numeric")
result <- data.frame(mean = mean(x), sd = sd(x))

EXCEL_PUT(result, "C1", rownames = FALSE, colnames = TRUE)

EXCEL_PLOT({
  hist(x, main = "Histogram", xlab = "x")
}, "E1", name = "TREx_Histogram", replace = TRUE)
```

Common helpers are:

```r
EXCEL_GET("A1:C10")
EXCEL_PUT(value, "E1")
EXCEL_PLOT({ plot(x, y) }, "H1")
EXCEL_TABLE_GET("InputTable")
EXCEL_TABLE_PUT(result, "A20", table_name = "ResultTable")
```

## Ribbon overview

The **T-REx** Ribbon contains these main areas:

- **Session**: start, stop, restart, check status, and rebuild the R session.
- **Run**: run selected R code, insert output, or insert an R macro button.
- **Plots**: run plotting code from selected cells and insert the result into Excel.
- **Panes**: open the console, environment, history, help, and plot panes.
- **Project**: choose/open the project directory and edit settings, including the R executable path.
- **Security**: trust or untrust the active workbook and inspect trust status.
- **Diagnostics**: inspect errors, audit information, dependency diagnostics, and toggle diagnostic mode.

## Environment pane and diagnostic mode

The Environment pane shows user-created R objects in the shared `.GlobalEnv`. T-REx internal helper functions are hidden.

Normal execution is optimized for responsiveness and avoids expensive full workspace scans. If you need detailed dependency/audit diagnostics, use:

```text
T-REx -> Diagnostics -> Toggle Diagnostic Mode
```

Diagnostic mode may be slower when large objects, fitted models, or large data frames are loaded in the R environment.

## Connecting a terminal to the same R session

After starting the bridge from Excel, you can connect to the R session from another terminal window. Start R and run:

```r
source("r\\trex_console_client.R")
trex_console_client()
```

Commands entered at the `TREx>` prompt are sent to the bridge and evaluated in the same R session used by Excel.

Use:

```text
:q
```

to leave the terminal client without stopping the bridge.

## Installing visible workbook macros

Some Excel workflows require visible VBA wrapper macros, for example to assign commands to ordinary worksheet buttons.

Use:

```text
T-REx -> Diagnostics -> Install Macros
```

This installs wrapper macros into the active workbook. Excel may require enabling:

```text
File -> Options -> Trust Center -> Trust Center Settings -> Macro Settings -> Trust access to the VBA project object model
```

Save the workbook as `.xlsm` if it contains VBA macros.

## Removing the add-in

In Excel, go to:

```text
File -> Options -> Add-ins -> Manage: Excel Add-ins -> Go...
```

Uncheck the T-REx add-in and click **OK**. Then close Excel and delete the folder where you extracted T-REx.

If Excel reports that the add-in cannot be found, confirm that Excel should remove the missing add-in entry from the list.

## Troubleshooting

### Excel blocks the add-in

Unblock the `.xll` file and add the installation folder as a Trusted Location.

### The bridge does not start

Open **T-REx -> Project -> Settings** and check the R executable path. Use a 64-bit `R.exe`.

### R packages are missing

Start R manually and run:

```r
install.packages(c("httpuv", "jsonlite"))
```

Then restart Excel and start the bridge again.

### R execution is blocked

Use:

```text
T-REx -> Security -> Trust
```

for the active workbook.

## Security note

T-REx executes R code from Excel. Only trust workbooks whose formulas, scripts, and macro buttons you understand.

The bridge binds to `127.0.0.1`, so it is local to your PC. The R code itself still has the same permissions as your user account.
