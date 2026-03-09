# Real Estate Summary Tool - User Guide

This tool summarizes raw real estate project data into professional, year-by-year market reports.

---

## 🖥️ How to Use the Tool

1. **Upload Your Data:**
   - Drag and drop your `.xlsx` file into the "Excel Processor" box.
   - Alternatively, click the box to select a file from your computer.
2. **Review the Title:**
   - After the file processes, the **Report Title** box will automatically show your filename.
   - You can edit this text to change the main header inside the Excel file and the final filename.
3. **Download Your Report:**
   - Click the **Download Excel Report** button to save your formatted summary.

---

## 📊 Input File Format (.xlsx)

To ensure the tool works correctly, your input Excel file must contain these exact column headers:

| Column Name | Required Data |
| :--- | :--- |
| **Launch Date** | The date the project was launched (used for yearly grouping). |
| **PropertySegment** | Must be labeled as: `Affordable`, `Mid`, or `Luxury`. |
| **Launched Units** | The number of units released for sale. |
| **AbsorbedUnits** | The number of units actually sold. |
| **1 BHK** to **6 BHK** | Individual columns for each unit configuration count. |

---

## 📑 Output Report Format (.xlsx)

The generated report is a professional, color-coded table featuring:

- **Custom Header:** Your chosen title displayed across the top of the sheet.
- **Yearly Grouping:** Every project is summarized by its Launch Year.
- **Project Counts:** Breakdown of projects by segment (Affordable, Mid, Luxury).
- **Unit Counts:** Total units launched per segment.
- **BHK Configuration:** Summarized counts for 1, 2, 3, and 4+ BHK units.
- **Sales Performance:** Total units sold and the absorption percentage.
- **Grand Totals:** A bolded final row providing the sum of all data in the file.
- **Professional Styling:** All cells include thin borders and centered alignment.
