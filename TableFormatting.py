import openpyxl, datetime
from openpyxl.utils import get_column_letter
from pathlib import Path
from openpyxl.styles import Font
from openpyxl.chart import BarChart, Reference

def pathFile():
    while True:
        pathToFile = input("Please, enter Path to file: ")
        pathToFile = Path(pathToFile)
        if pathToFile.is_file():
            print("File found successfully!")
            break

        else:
            print("Incorrect path entered!")

    return pathToFile

class FormatTable():
    def __init__(self, fileToPath):
        self.fileToPath = fileToPath
        self.allManagers = {}
        self.headings = {}
        self.resultDict = {}

        workBook = openpyxl.load_workbook(self.fileToPath)
        self.sheet = workBook.active

    def TableReader(self):
        try:
            self.headings = {}
            self.allManagers = {}
            for column in range(1, self.sheet.max_column+1):
                for row in range(1, 2):
                    self.headings[self.sheet[get_column_letter(column)+str(row)].value] = column
    
            for column in range(1, self.sheet.max_column+1):
                for row in range(1, self.sheet.max_row+1):
                    if (self.sheet[get_column_letter(column)+"1"].value).lower() == "Manager".lower():
                        self.allManagers.setdefault(self.sheet[get_column_letter(column)+str(row)].value, [])

            if not self.allManagers:
                print("Error: The selected Excel file does not contain all required columns.")
                raise SystemExit

        except KeyError:
            print("Error: The selected Excel file does not contain all required columns.")
            raise SystemExit

        return self.allManagers

    def allData(self):
        if "Date" not in self.headings.keys() or "Total" not in self.headings.keys():
            print("Error: The selected Excel file does not contain all required columns.")
            raise SystemExit
         
        for key in self.headings.keys():
            if key.lower() == "Date".lower():
                date = self.headings[key]

            elif key.lower() == "Total".lower():
                total = self.headings[key]

            elif key.lower() == "Manager".lower():
                manager = self.headings[key]

        for key in self.allManagers.keys():
            if key.lower() == "Manager".lower():
                continue

            else:
                for tup in self.sheet[get_column_letter(manager)+"1":get_column_letter(manager)+str(self.sheet.max_row)]:
                    for rowValue in tup:
                        if key == rowValue.value:
                            rowValueCoordinateTotal = str(rowValue.coordinate)
                            rowValueCoordinateTotal = get_column_letter(total) + rowValueCoordinateTotal[1:]
                            self.allManagers[key].append(self.sheet[rowValueCoordinateTotal].value)

                            rowValueCoordinateDate = str(rowValue.coordinate)
                            rowValueCoordinateDate = get_column_letter(date) + rowValueCoordinateDate[1:]
                            self.allManagers[key].append(self.sheet[rowValueCoordinateDate].value)

        return self.allManagers

    def formatData(self):
        for key in list(self.allManagers.keys()):
            if key.lower() == "Manager".lower():
                del self.allManagers[key]

        for key, values in self.allManagers.items():
            self.resultDict[key] = {}
            for i in range(0, len(values), 2):
                firstElement = values[i]
                secondElement = values[i + 1]

                if isinstance(firstElement, datetime.datetime):
                    date = firstElement
                    s = secondElement

                elif isinstance(values[i], (float, int)):
                    s = firstElement
                    date = secondElement

                if date is None:
                    month = 0

                else:
                    month = date.month

                if month in self.resultDict[key]:
                    self.resultDict[key][month] += s

                else:
                    self.resultDict[key][month] = s

        return self.resultDict

    def newSheet(self):
        months = {
            1: "January",
            2: "February",
            3: "March",
            4: "April",
            5: "May",
            6: "June",
            7: "July",
            8: "August",
            9: "September",
            10: "October",
            11: "November",
            12: "December"
        }

        
        keysList = []
        valuesListDate = []
        valuesListSum = []
        newWorkBook = openpyxl.Workbook()
        newSheet = newWorkBook.active

        for key in self.resultDict.keys():
            keysList.append(key)

        for valueDict in self.resultDict.values():
            valuesListDate.append(valueDict.keys())
            valuesListSum.append(valueDict.values())

        newSheet["A1"] = "Manager"
        newSheet["A1"].font = Font(bold=True)
        for index, name in enumerate(keysList):
            newSheet["A"+str(index+2)] = name

        for index, value in months.items():        
            newSheet[get_column_letter(index+1)+"1"] = value
            newSheet[get_column_letter(index+1)+"1"].font = Font(bold=True)

        for i, manager in enumerate(keysList):
            for month, total in list(self.resultDict[manager].items()):
                row = i + 2
                column = month + 1
                newSheet.cell(row=row, column=column).value = total

        maxColumn = newSheet.max_column + 1
        maxRow = newSheet.max_row + 1
        newSheet.cell(row=1, column=maxColumn).value = "Total"
        newSheet.cell(row=1, column=maxColumn).font = Font(bold=True)

        for row in range(2, maxRow):
            total = 0
            for column in range(2, maxColumn):
                if isinstance(newSheet[get_column_letter(column)+str(row)].value, (int, float)):
                    total += newSheet[get_column_letter(column)+str(row)].value

                else:
                    continue

            newSheet[get_column_letter(maxColumn) + str(row)] = f"=SUM(B{row}:{get_column_letter(maxColumn-1)}{row})"

        chart = BarChart()
        chart.type = "col"
        chart.title = "Total Sales by Manager"
        chart.y_axis.title = "Total sales"
        chart.x_axis.title = "Managers"

        refObj = openpyxl.chart.Reference(
            newSheet, 
            min_col=newSheet.max_column,
            min_row=1,
            max_col=newSheet.max_column,
            max_row=newSheet.max_row
            )

        categoriesObj = openpyxl.chart.Reference(newSheet, 
                               min_col=1,
                               min_row=2,
                               max_row=newSheet.max_row)
        chart.add_data(refObj, titles_from_data=True)
        chart.set_categories(categoriesObj)

        newSheet.add_chart(chart, str(get_column_letter(newSheet.max_column+1)+str(newSheet.max_row+5)))

        newWorkBook.save("New" + self.fileToPath.name)

        return f"{keysList}, \n\n{valuesListDate}, \n\n{valuesListSum}"

path = pathFile()

myClass = FormatTable(path)
myClass.TableReader()
myClass.allData()
myClass.formatData()
myClass.newSheet()