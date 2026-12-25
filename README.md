# Excel Office Assistant



![Version](https://img.shields.io/badge/version-1.0.0-blue)

![Python](https://img.shields.io/badge/Python-3.9+-3776AB)

![License](https://img.shields.io/badge/license-MIT-green)

![Status](https://img.shields.io/badge/status-V1.0_Complete-brightgreen)



A Python-based business automation application designed to simplify inventory management, order processing, and data validation using Microsoft Excel workbooks.



Excel Office Assistant processes incoming order data, identifies invalid or duplicate entries, and automatically generates organized inventory reports. Orders requiring additional attention are separated into a manual review worksheet, reducing the need for repetitive manual data processing.



## Current Features



- Interactive command-line menu.

- Automated Excel workbook processing.

- Input spreadsheet header validation.

- Detection of duplicate order lines using Order ID and Item.

- Validation of inventory quantities and unit costs.

- Detection of missing required fields.

- Detection of negative and invalid numerical values.

- Conversion of valid numeric text into numerical values.

- Separation of approved orders and orders requiring manual review.

- Automatic inventory value calculations using Excel formulas.

- Currency formatting and automatic column sizing.

- Timestamped output filenames to prevent accidental overwrites.

- Error handling for missing, inaccessible, and corrupted input files.

- Processing summaries and approval rate statistics.



## Technologies Used



- Python

- OpenPyXL

- Microsoft Excel

- Git

- GitHub



## Project Structure



```text

Excel_Office_Assistant/

├── data/

│   └── incoming_orders.xlsx

├── examples/

│   └── sample_inventory.xlsx

├── output/

├── main.py

├── requirements.txt

├── .gitignore

├── LICENSE

└── README.md

```



The output directory is automatically created when the application generates a report.



## Installation



### Prerequisites



- Python 3.9 or newer

- Git (optional if downloading the repository as a ZIP file)

- Microsoft Excel or another compatible spreadsheet application for viewing reports



### Clone the Repository



```bash

git clone https://github.com/TThroneburg/excel-office-assistant.git

cd excel-office-assistant

```



### Install Dependencies



```bash

python -m pip install -r requirements.txt

```



## Usage



1. Place the incoming order spreadsheet in the `data` directory.

2. Name the spreadsheet `incoming_orders.xlsx`.

3. Run the application:



```bash

python main.py

```



4. Select option 1 to process incoming orders.

5. Review the processing summary displayed in the terminal.

6. Open the generated inventory report in the `output` directory.



## Input Spreadsheet Requirements



The input workbook must contain the following column headers in the specified order:



| Order ID | Item | Department | Quantity | Unit Cost |

|----------|------|------------|----------|-----------|

| 1001 | Keyboard | IT | 5 | 25.00 |

| 1002 | Monitor | IT | 2 | 150.00 |

| 1003 | Paper | Administration | 10 | 5.00 |



The application reads the active worksheet of the input workbook.



Quantities must be non-negative whole numbers, and unit costs must be finite, non-negative numerical values.



## Application Workflow



1. Load the incoming Excel workbook.

2. Validate the spreadsheet headers.

3. Identify duplicate order lines.

4. Validate individual order entries.

5. Separate approved orders from orders requiring manual review.

6. Generate and format the Excel report.

7. Save the report with a unique timestamp.

8. Display processing statistics.



## Generated Reports



Each generated workbook contains two worksheets.



### Inventory



Contains approved order lines, including:



- Order ID

- Item

- Department

- Quantity

- Unit Cost

- Total Value



### Manual Review



Contains order lines that failed validation, along with the reason each entry requires manual review.



An example report is available in the [examples directory](examples/).



## Example Program Output



```text

===========================

EXCEL OFFICE ASSISTANT V1.0

===========================

1. Process incoming orders

2. Exit program

Select an option: 1



Inventory spreadsheet created!



Total order lines: 12

Approved order lines: 4

Manual review: 8

Approval rate: 33.3%

Total value: $375.00

```



## Testing and Validation



The application has been manually tested against multiple input scenarios, including:



- Valid order entries.

- Duplicate order lines.

- Missing required fields.

- Negative quantities.

- Fractional quantities.

- Invalid numerical input.

- Negative unit costs.

- Infinite and NaN unit costs.



During a 12-line stress test, the application correctly approved four order lines and flagged eight for manual review.



## Skills Demonstrated



- Python programming

- Business process automation

- Data validation and integrity

- Exception handling

- File and directory management

- Modular program design

- Type hints

- Software testing and debugging

- Version control

- Technical documentation



## Planned Improvements



Potential improvements for future releases include:



- Graphical user interface (GUI).

- Automated logging and processing history.

- User-selectable input files.

- Automated unit testing.

- Enhanced duplicate detection.

- Configurable validation rules.

- Additional reporting and analytics.



## Project Purpose



I developed Excel Office Assistant as part of my IT training and personal programming portfolio.



My goal was to build a practical application that addresses a real business problem while developing my skills in Python, automation, troubleshooting, data validation, and software development.



This project represents my progression from learning fundamental Python concepts to developing, testing, documenting, and releasing a functional business automation application.



## License



This project is licensed under the MIT License. See the [LICENSE](LICENSE) file for details.



## Author



Timothy Throneburg



IT Student | U.S. Army Veteran | Aspiring IT Professional



[GitHub](https://github.com/TThroneburg) | [LinkedIn](https://www.linkedin.com/in/timothy-thronebrg-967a83441)




## Screenshots



### Main Menu



The application's interactive command-line menu.



![Main Menu](screenshots/Main_menu.png)



### Program Demonstration



The command-line interface displays validation results and processing statistics.



![Program Demonstration](screenshots/program_demo.png)




### Inventory Report




Approved order lines with automatically calculated inventory values.




![Inventory Report](screenshots/inventory_report.png)




### Manual Review Report




Invalid and duplicate order lines with their associated validation reasons.




![Manual Review Report](screenshots/manual_review.png)
