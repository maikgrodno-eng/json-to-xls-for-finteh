import json
import csv
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill


input_file = "name.txt"  # ваш второй файл
output_file = "transactions_format2.csv"

with open(input_file, 'r', encoding='utf-8') as infile, \
        open(output_file, 'w', newline='', encoding='utf-8') as outfile:
    writer = None

    for line in infile:
        line = line.strip()
        if not line:
            continue

        parts = line.split('\t\t')
        if len(parts) >= 2:
            timestamp = parts[0]
            json_str = parts[1]

            try:
                data = json.loads(json_str)
                data['timestamp'] = timestamp

                # Конвертируем суммы в сумы (делим на 100)
                amount_fields = [
                    'transactionAmount', 'iiaAccountAvailableAmount',
                    'backOfficeAmount', 'iiaAccountAvailableAfter',
                    'cardHolderBillingAmount'
                ]

                for field in amount_fields:
                    if field in data and data[field] is not None:
                        data[f'{field}_sum'] = data[field] / 100

                if writer is None:

                    fieldnames = ['timestamp'] + list(data.keys())
                    seen = set()
                    unique_fields = []
                    for f in fieldnames:
                        if f not in seen:
                            seen.add(f)
                            unique_fields.append(f)

                    writer = csv.DictWriter(outfile, fieldnames=unique_fields)
                    writer.writeheader()

                writer.writerow(data)

            except Exception as e:
                print(f"Ошибка в строке: {e}")
                continue

print(f"✅ Файл создан: {output_file}")
print(f"📊 Откройте его в Excel")


# Прямая конвертация transactions_format2.csv в Excel
csv_file = "transactions_format2.csv"
excel_file = "transactions_format2.xlsx"

with open(csv_file, 'r', encoding='utf-8') as f:
    reader = csv.reader(f)
    data = list(reader)

wb = Workbook()
ws = wb.active
ws.title = "Транзакции"

for row in data:
    ws.append(row)

header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True)

for cell in ws[1]:
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center")

for column in ws.columns:
    max_length = 0
    column_letter = column[0].column_letter

    for cell in column:
        try:
            if len(str(cell.value)) > max_length:
                max_length = len(str(cell.value))
        except:
            pass

    ws.column_dimensions[column_letter].width = min(max_length + 2, 50)

wb.save(excel_file)
print(f"✅ Создан файл: {excel_file}")