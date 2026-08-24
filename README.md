A Script that reads an Excel file, analyzes the data, writes the analysis and statistics to a new Excel file,
and creates a pie chart to visualize the data.
---
# How does it work?
* First, this code is written in a more organized way, using functions where each function performs a specific task.
It is also dynamic, meaning it can be reused in other projects involving the same type of task.
Each function is independent, accepts parameters, and returns the required result.
* The program reads the Excel file to be analyzed, which in this case is `menu_items.xlsx`,
and creates a new file with any name you choose, which in this case is `menu_items_statistics.xlsx`.
These two tasks are handled by the first two functions in the code.
* The third function analyzes the data from the file and stores the statistics in two dictionaries: `countries_dishes`
and `countries_sales`.
* The next function writes these statistics to the new Excel file (`menu_items_statistics.xlsx`) and
also adds a cell labeled **`Total`**, which automatically calculates the sum of the rows above it in the same column
using a formula.
* The following function improves the appearance of the new file by formatting the first row,
which contains the main headers, with a larger font and a yellow background.
It also adjusts the width of each cell and the font size, and centers the content within the cells.
* The second-to-last function creates the chart using the data and statistics written in the percentage column of
the new Excel file, which were previously calculated during the analysis.
* The final function saves the new file with the desired name in the working directory.

# How to Run the Program?
* Place both files, `the program.py` and the Excel file to be analyzed (in this case, `menu_items.xlsx`),
in the same folder. Open `the program.py` file in any text editor or IDE and simply click **Run**.
The statistics file will be created automatically.
If you want to use the code with another file for the same type of task, make sure to update the file names in the code
and specify the desired name for the statistics file.

# Author
*I used the `menu_items.xlsx` file from the website **Maven Analytics' Data Playground**.*

Sief Nasr








