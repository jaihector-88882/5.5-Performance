print("<Jaihea8080>")
# Final Exam - Python Program
# Student ID: JaiHea8080

import csv
import openpyxl
from openpyxl.chart import PieChart, Reference
import matplotlib.pyplot as plt
from datetime import date


def askUser():
    total = 0
    for i in range(5):
        num = float(input("Please enter a number: "))
        total += num
    print(f"The sum for the 5 numbers entered is: {int(total)}")


def askIncome():
   
   with open("C:\\FinalExam\\final.csv", "a", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        for i in range(5):
            name = input("Please enter a name: ")
            income = input("Please enter their income: ")
            writer.writerow([name, income])


def excelPie():
    today = date.today().strftime("%B %d, %Y")
    title = f"Jaihea8080 {today}"   
    data = []
    with open("C:\\FinalExam\\final.csv", "r", encoding="utf-8") as file:
        reader = csv.reader(file)
        for row in reader:
            if row:
                data.append([row[0], int(row[1])])

   # New Excel worksheet
    wb = openpyxl.Workbook()
    
    ws = wb.active

 
    for row in data:
        ws.append(row)

   
    chart = PieChart()
  
    chart.title = title

    
    chart_data = Reference(ws, min_col=2, min_row=1, max_row=len(data))
   
    labels = Reference(ws, min_col=1, min_row=1, max_row=len(data))

  
    chart.add_data(chart_data)
   
    chart.set_categories(labels)

    ws.add_chart(chart, "D2")

   
    wb.save("C:\\FinalExam\\final.xlsx")
    print("Excel pie chart saved to C:\\FinalExam\\final.xlsx")


def verticalBar():
    today = date.today().strftime("%B %d, %Y")
    title = f"Jaihea8080 {today}"

    names = []
    incomes = []

    with open("C:\\FinalExam\\final.csv", "r", encoding="utf-8") as file:
        reader = csv.reader(file)
        for row in reader:
            if row:
                names.append(row[0])
                incomes.append(int(row[1]))

    plt.bar(names, incomes, color="green", label="Income")
    plt.title(title)
    plt.xlabel("Name")
    plt.ylabel("Income")
    plt.legend()
    plt.tight_layout()
    plt.show()


askUser()
askIncome()
excelPie()
verticalBar()


