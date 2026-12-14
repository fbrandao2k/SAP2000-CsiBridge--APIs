# Parametric Cable-Stayed Bridge in SAP2000 with Excel VBA (CSI OAPI)

An Excel workbook and a VBA macro that build a simple 2D cable-stayed bridge model in SAP2000 through the CSI Open API (OAPI), run the analysis, and write the deck deflections back to Excel.

Every input lives in the spreadsheet: deck sections, node coordinates, restraints, links, loads, and the target forces in the stays. Change the numbers, run the macro again, and you get a new model. That makes it a starting point for parametric studies, many-case runs, and reliability analysis.

▶ **Video walkthrough (8 min):** [CsiBridge and SAP2000 API (oAPI) using VBA - Example of a simple parametric bridge](https://www.youtube.com/watch?v=XJkhrJNiH_Y)

> This is a teaching example to show how the API works, not a real project.

---

## What's in the Repository

| File | What it is |
| :--- | :--- |
| `OAPI_POF_4_DEMO.xlsm` | Macro-enabled workbook with all the input data, the `CableStayedBridge` VBA module already inside, and a results chart. |
| `CableStayedBridge_VBA.bas` | The macro (`Sub POF_4`) as plain text, so you can read it on GitHub or import it into another workbook. |

### Workbook Sheets

| Sheet | Used for |
| :--- | :--- |
| `Secoes` | Concrete properties and the deck cross-sections, drawn as polygons in SAP2000's Section Designer. |
| `Secoes_VAR` | Non-prismatic (variable) deck sections between the main ones. |
| `Frames` | Start and end coordinates and section of each deck and pylon (`Mastro`) frame. |
| `Restraints` | Support conditions. |
| `Links` | Start and end coordinates of the rigid links. |
| `Stays` | Cable coordinates, cable areas, and the target force of each stay. |
| `Loads_Patterns` | Pavement, barrier (`GUARDARODAS`), ducts and plates, and fill (`ENCHIMENTOS`) loads. |
| `Loads_Cases` | Staged load case definitions, such as `DEAD+OTHERS+PROT+ENC`. |
| `Results_Case2` | Deck vertical displacements written back by the macro, plotted as Uz vs. distance along the deck. |

---

## What the Macro Does

In order, `POF_4` will:

1. Start SAP2000 through the API and open a blank model in kN, m, °C.
2. Create the materials: concrete for the deck and pylon, and a tendon material for the stays (E = 195 GPa).
3. Build the deck sections in Section Designer, plus the non-prismatic sections.
4. Add the deck and pylon frames, the rigid links, and the stay cables from the sheet coordinates.
5. Assign the restraints, load patterns, distributed loads, and cable target forces.
6. Define the staged load cases, save the `.sdb` model, and run the analysis.
7. Read the vertical displacement (U3) of every deck node and write it to `Results_Case2`, which feeds the chart.

---

## How to Run It

**You need:** Windows, a licensed SAP2000 installation, and Microsoft Excel with macros enabled.

1. **Download** `OAPI_POF_4_DEMO.xlsm` and open it in Excel. Allow macros if Excel asks.
2. **Show the Developer tab** if you don't see it: right-click the ribbon, choose **Customize the Ribbon**, tick **Developer**, and click **OK**.
3. **Open the VBA editor** with **Developer → Visual Basic**. The code is in the `CableStayedBridge` module.
4. **Add the SAP2000 API reference:** in the VBA editor, open **Tools → References** and tick the SAP2000 library. If it wasn't ticked, tick it, then close Excel and open the workbook again.
5. **Set the output folder:** near the top of `POF_4`, change `ModelDirectory` to a folder you can write to. The model is saved there as `SAP_1-POF.sdb`.
6. **Run** `POF_4` (put the cursor inside the macro and press **F5**). SAP2000 opens, and you can watch it create the sections, points, restraints, links, and cables, then run the analysis.
7. **Check the results** in the `Results_Case2` sheet and its Uz vs. distance chart.

To try another bridge, change the input sheets and run the macro again.

---

## Learn the API

The official OAPI documentation is installed with SAP2000, in the program's folder under `C:\Program Files\Computers and Structures\`. It describes every function, with example code in VBA, .NET, MATLAB, and Python. Search for the function you need and follow its example.

## CSiBridge

CSiBridge uses a very similar API. To adapt the macro, reference the CSiBridge API instead of SAP2000's and change a few lines. You can also open an existing model instead of starting from a blank one, then change it and run as many cases as you need.

---

## Known Limitations

- The output folder is hard-coded in `ModelDirectory`, so edit it before the first run.
- The macro starts a new SAP2000 instance by default. Set `AttachToInstance = True` to use one that is already open, or set `SpecifyPath = True` and `ProgramPath` to pick a specific SAP2000 version.
- The last block of the macro repeats the analysis 100 times, reading stay forces from a sheet named `Sheet1` and writing to a sheet named `Results`. Neither sheet is in this demo workbook, so expect the macro to stop with an error at that loop, after `Results_Case2` is filled. Comment out the loop, or add both sheets, to run it cleanly.

---

## Author

**Felipe da Silva Brandão**. Questions and suggestions are welcome in [Issues](https://github.com/fbrandao2k/SAP2000-CsiBridge--APIs/issues).
