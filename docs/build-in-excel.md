# Building the workbook from inside Excel

Use this when you cannot run PowerShell on your PC. It builds the same `PHRosterPlanner.xlsm` as `build\build.ps1`, using nothing but Excel.

If you only want to use the planner, you do not need to build it at all: ask someone who has built it for a copy of `PHRosterPlanner.xlsm`.

**Status:** this build path has not yet been run on a real PC. If it stops with an error, the message says which step failed; please report it with the error text.

## What you need

- Windows with desktop Excel 2016 or later, including Microsoft 365.
- The project folder on your PC, with its `src`, `fixtures` and `build` folders. If you have no Git, use the green **Code** button on the GitHub page, choose **Download ZIP**, and extract it. Put it somewhere simple such as `C:\roster-planning`; a OneDrive or network folder can cause the save step to fail.

## Step 1: let Excel build macros (one time)

1. Open Excel.
2. Go to **File > Options > Trust Center > Trust Center Settings > Macro Settings**.
3. Tick **Trust access to the VBA project object model** and click **OK** twice.

This setting is only needed for building. You can untick it afterwards; the finished workbook does not need it.

## Step 2: import the builder

1. In Excel, open a **blank workbook**.
2. Press **Alt+F11** to open the Visual Basic editor.
3. In the Project pane on the left, click **VBAProject (Book1)** (the blank workbook; the number may differ). The import goes into whichever project is selected, so do not leave another one, such as PERSONAL.XLSB, selected. If you cannot see the Project pane, press **Ctrl+R**.
4. Choose **File > Import File...**
5. Browse to the project folder, open the `build` folder, and select `modBuilder.bas` (full path: `build\modBuilder.bas`). Click **Open**.
6. In the Project pane, open **Modules** under that project and double-click **modBuilder**.

## Step 3: run it

1. Click anywhere inside the lines that start with `Public Sub BuildPlanner()`.
2. Press **F5**.
3. A folder picker appears. Select the **top folder of the project** (the one that contains `src`, `fixtures` and `build`) and click **OK**.
4. Wait. Excel creates a new workbook, fills it, imports the macros, saves it and runs the self-test. This may take a minute.

You can also run it from Excel itself: press **Alt+F8**, select **BuildPlanner**, and click **Run**.

## Step 4: read the result

A message box appears when the build ends:

| Message | Meaning |
| --- | --- |
| `Built ...\dist\PHRosterPlanner.xlsm` and `Self-test: PASS: 15 scenarios` | The workbook is ready to use. |
| `The self-test did not pass:` followed by `FAIL` lines | The workbook was saved, but a rule does not behave as designed. Send the lines to the developer. |
| `The build stopped while ...` followed by an error | The build did not finish and the half-built workbook was closed. See the table below. |

The finished workbook is at `dist\PHRosterPlanner.xlsm` inside the project folder, and is also left open in Excel. Close the blank workbook you started from **without saving it**; it only held the builder.

Then follow "First run" in the [README](../README.md#first-run).

## If something goes wrong

| What you see | What to do |
| --- | --- |
| The build stopped while importing the VBA modules, with "Programmatic access to Visual Basic Project is not trusted" | Step 1 was not done, or Excel was not restarted after it. Tick the setting, close and reopen Excel, and start again from Step 2. |
| "PHRosterPlanner.xlsm is open. Close it and run BuildPlanner again." | Close that workbook first; the build replaces the file. |
| "That folder does not contain ..." | You picked the wrong folder. Pick the top folder of the project, not `build` or `src`. |
| The build stopped while saving the workbook | The `dist` folder may be read-only or synced by OneDrive. Move the project folder to a plain local folder such as `C:\roster-planning` and try again. |
| A box titled "Microsoft Visual Basic" saying "Compile error", with a line highlighted | The macros did not compile. Note the highlighted line and the module name shown in the title bar, click **OK**, then choose **Run > Reset**. Send those details to the developer. |
| Macros are disabled, or F5 does nothing | Your organisation may block macros entirely. In that case the planner itself cannot run on this PC either; ask your IT team. |

## What the builder does

`modBuilder.bas` is a tool for building only. It is not copied into the finished workbook. It:

1. creates a new workbook with the sheets Settings, Staff, Holidays, LastYear, Leave, Roster, Review, Summary, Approvals and Test;
2. writes the headers and loads the fictional sample data from `fixtures\normal_year`;
3. loads `fixtures\testsheet.csv` into the hidden Test sheet as text;
4. imports every `.bas` file from `src\vba`;
5. adds the buttons and the notes on cell A1 of each sheet, and hides the Approvals and Test sheets;
6. saves the result as `dist\PHRosterPlanner.xlsm`;
7. runs the built-in self-test and shows its result.

The automated tests compare `modBuilder.bas` with `build.ps1` (sheet names, headers, data loads, buttons, notes), so the two build paths stay the same.
