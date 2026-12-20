import os
from openpyxl import Workbook, load_workbook

FILE_NAME = "bike_mileage.xlsx"

def calculate_mileage():
    price_of_petrol = 105  # Default
    one_rupee = 1 / price_of_petrol

    date_of_refuel = input("Enter the date of refuel (DD-MM-YYYY): ")
    new_fuel_amount = int(input("Enter the amount: "))
    km_run = float(input("Enter the distance travelled: "))

    fuel_added = new_fuel_amount * one_rupee
    mileage = round(km_run / fuel_added, 2)

    print(f"The mileage of the bike is: {mileage:.2f} km/litre")

    # Load existing file or create a new one with headers
    if os.path.exists(FILE_NAME):
        wb = load_workbook(FILE_NAME)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Data"
        ws.append(["Date", "Amount", "Km Travelled", "Mileage"])

    # Append the single row directly
    ws.append([date_of_refuel, new_fuel_amount, km_run, mileage])

    # Save to disk
    wb.save(FILE_NAME)
    print(f"Saved to {FILE_NAME}")

if __name__ == "__main__":
    calculate_mileage()