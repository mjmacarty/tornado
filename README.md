# Sensitivity Analysis Add-in — Installation Guide
## Tornado Chart & Spider Chart Generator for Excel
### Free to use and distribute

---

## What You Get

| Feature | Details |
|---|---|
| Tornado Chart | Ranked horizontal bar chart showing which inputs drive the most output variation |
| Spider Chart | Line chart showing output sensitivity across a ±40% range for each input |
| Cell selection | Point-and-click to select output and input cells directly in Excel |
| Auto-labeling | Reads adjacent cell labels automatically |
| Up to 20 inputs | Handles most real-world models |
| Safe with formulas | Input cells that contain formulas are put back exactly as they were |
| Cross-platform | Works on Excel for Windows and Mac (Excel 365) |

---

## Option A — Quick Install (Recommended)

Do these steps **in order**. Unblocking the file before loading it avoids most problems.

1. Download `sensitivity.xlam`.
2. Create a folder for it in **Documents**, for example `Documents\Excel Add-ins`, and move the file there. Keep it there permanently; Excel loads it from this spot every time it starts.
3. If your Documents folder is in OneDrive, right-click the `Excel Add-ins` folder and choose **Always keep on this device**, so the add-in still loads when you're offline.
4. **Windows only:** right-click `sensitivity.xlam` → **Properties**. If you see an **Unblock** checkbox at the bottom, check it and click **OK**. If there's no Unblock checkbox, skip this step.
5. Open Excel → **File → Options → Add-ins**.
6. At the bottom, set **Manage: Excel Add-ins** → click **Go…**
7. Click **Browse…** → go to your `Excel Add-ins` folder → select `sensitivity.xlam` → **OK**.
8. Make sure the checkbox next to **Sensitivity** is ticked → **OK**.
9. Close and reopen Excel. A **Sensitivity** tab appears in the ribbon.

**Mac:** use **Tools → Excel Add-ins → Browse…** for steps 5–8. There is no Unblock step on Mac.

> **If Excel shows a red "Security Risk" bar or the Sensitivity tab doesn't work:**
> make the folder a trusted location. Go to **File → Options → Trust Center → Trust Center Settings → Trusted Locations → Add new location… → Browse…**, select your `Excel Add-ins` folder, click **OK**, then restart Excel.
> Only trust this dedicated folder, not all of Documents.

---

## Option B — Build It Yourself from Source

Use this option if you want to inspect, modify, or repackage the code yourself.
You'll need the free **Office RibbonX Editor** (Windows): https://github.com/fernandreu/office-ribbonx-editor/releases

### Step 1: Create the .xlam file

1. Open a **new, blank** Excel workbook
2. Press **Alt+F11** (Windows) or **Option+F11** (Mac) to open the VBA editor
3. Go to **File → Import File** and import `Module1.bas`
   (it appears in the Project Explorer as the module **SensitivityAnalysis**)
4. Choose **Debug → Compile VBAProject** — it should finish with no message
5. Close the VBA editor
6. **File → Save As** → choose file type: **Excel Add-in (*.xlam)**
7. Name it `sensitivity.xlam` and save

### Step 2: Add the Ribbon button via RibbonX Editor

1. **Close Excel completely** — RibbonX Editor requires Excel to be closed to save
2. Open `sensitivity.xlam` in RibbonX Editor
3. Click **Insert → Office 2010+ Custom UI Part**
4. Paste the contents of `customUI14.xml` into the editor
5. Click **Validate** — should show no errors
6. Click **Save**
7. Close RibbonX Editor

### Step 3: Install the add-in

Follow the same steps as Option A above.

---

## How to Use

1. Open any Excel model with input cells that drive an output calculation
2. Click the **Sensitivity** tab in the ribbon → **Run Analysis**
3. **Step 1** — Click to select your **output cell** (e.g. NPV, profit, total cost)
4. **Step 2** — Select the **input cells** you want to vary. You can drag over a whole block (for example `B4:B24`) or hold Ctrl to add separate blocks. Blank cells and text labels are skipped automatically; only cells containing numbers are used.
5. **Step 3** — Enter a **default variation %** (e.g. `10` for ±10%)
6. **Check the list** — a confirmation box shows every input it found, with its label and address. Click **OK** to run, or **Cancel** to go back and fix your selection.
7. When it finishes, two new sheets are added to the end of your workbook, and the Tornado Chart opens:
   - **Tornado Chart** — ranked by impact, widest bar = most sensitive input
   - **Spider Chart** — shows the output as each input moves from -40% to +40%

Your input cells are always put back to their original contents when the analysis finishes, including if it stops with an error.

---

## Tips

- **Select true inputs**: Choose cells you type numbers into. If an input is a formula that points to another input you selected (e.g. `=B17`), varying the first one moves both.
- **Labels**: Put descriptive text in the cell to the left of or above each input cell — the tool reads these automatically as chart labels. If none are found it uses the cell address instead.
- **Re-running**: Simply click Run Analysis again — old Tornado/Spider sheets are replaced automatically.
- **Zero-value inputs**: Inputs with a base value of 0 will show no variation (0 × any % = 0). Set these inputs to a small non-zero value before running.
- **Model must recalculate**: The output cell must update via formulas when input cells change. If your model uses VBA to compute results this tool may not work correctly.

---

## How to Read the Charts

### Tornado Chart
- Each bar represents one input variable, ranked with the most sensitive at the top
- Bars start at the base case output (the vertical axis line) and extend to the output when the input is lowered or raised by the chosen %
- **Wider bar = more sensitive input**
- **Blue = the output goes up; red = the output goes down**
- Normally, raising an input produces the blue bar. Inputs marked **(↓ raises NPV)** (or whatever your output is called) work the other way: lowering them raises the output. This is typical for costs and rates
- If both bars point the same way, the base case is near a peak or trough for that input; those bars are labeled with the input change (+10% / −10%) that produced each one

### Spider Chart
- Each line represents one input variable
- X-axis = % change in the input (-40% to +40%); Y-axis = resulting output value
- **Steeper line = more sensitive input**
- All lines cross at the base case (0% change)

---

## Compatibility

| Platform | Status |
|---|---|
| Excel 365 (Windows) | ✅ Supported |
| Excel 365 (Mac) | ✅ Supported |
| Excel 2016+ (Windows) | ✅ Should work |
| Excel 2016+ (Mac) | ✅ Should work |
| Excel for the web | ❌ Not supported (VBA add-ins don't run in the browser) |
| Google Sheets | ❌ Not supported |

---

## License

This tool is free to use, modify, and distribute. No attribution required.
If you improve it, consider sharing your changes!

---

## Troubleshooting

**Red "Security Risk: Microsoft has blocked macros" bar**
→ The file is still marked as downloaded from the internet. Close Excel, unblock the file (Option A, step 4) or add its folder as a trusted location (see the note under Option A), then restart Excel.

**Sensitivity tab doesn't appear after installation**
→ Make sure the add-in is checked in File → Options → Add-ins → Excel Add-ins. Then close and fully restart Excel.

**"Can't find" the add-in when Excel starts**
→ The file was moved, or OneDrive removed the local copy. Put it back in your `Excel Add-ins` folder and set the folder to **Always keep on this device**.

**Charts appear in the wrong workbook**
→ Make sure your model workbook is the active window when you click Run Analysis.

**"The output cell did not return a number…"**
→ Changing that input made your model return an error (for example #DIV/0!). Your inputs have been restored. Try a smaller variation %, or leave that input out.

**Output doesn't change when inputs are varied**
→ Check that your output cell is connected to the input cells via formulas. If the output is hardcoded or calculated by a separate macro it won't respond to input changes.
