import json
import csv


def convert_log_to_excel(input_file, output_csv='transactions.csv'):

    records = []
    processed = 0
    errors = 0

    with open(input_file, 'r', encoding='utf-8') as f:
        for line_num, line in enumerate(f, 1):
            line = line.strip()
            if not line:
                continue

            try:
                parts = line.split('\t')

                parts = [p for p in parts if p != '']

                if len(parts) >= 2:
                    timestamp = parts[0]
                    json_str = parts[1]  # JSON идет после timestamp

                    record = json.loads(json_str)

                    record['timestamp'] = timestamp

                    if 'reqamt' in record:
                        record['reqamt_sum'] = record['reqamt'] / 100
                    if 'conamt' in record:
                        record['conamt_sum'] = record['conamt'] / 100

                    resp = record.get('resp', '')
                    if resp == '-1':
                        record['status'] = 'Ошибка'
                    elif resp == '0':
                        record['status'] = 'Успех'
                    else:
                        record['status'] = f'Код: {resp}'

                    records.append(record)
                    processed += 1

                    if processed % 10 == 0:
                        print(f"Обработано: {processed} записей...", end='\r')

                else:
                    print(f"⚠️  Строка {line_num}: неверный формат - {line[:50]}...")
                    errors += 1

            except json.JSONDecodeError as e:
                print(f"❌ Строка {line_num}: ошибка JSON - {e}")
                errors += 1
            except Exception as e:
                print(f"❌ Строка {line_num}: ошибка - {e}")
                errors += 1

    print(f"✅ Обработка завершена!")
    print(f"   Успешно: {processed} записей")
    print(f"   Ошибок: {errors}")

    if not records:
        print("❌ Нет данных для сохранения!")
        return

    print("\nСоздаю CSV файл...")

    # Определяем порядок полей для красоты
    preferred_order = [
        'timestamp', 'utrnno', 'hpanMask',
        'reqamt', 'reqamt_sum', 'conamt', 'conamt_sum',
        'transType', 'serviceId', 'merchantId', 'terminalId',
        'acqInst', 'issInst', 'mcc', 'currency', 'udate', 'utime',
        'resp', 'status', 'reversal', 'currTrans'
    ]

    all_keys = set()
    for record in records:
        all_keys.update(record.keys())

    ordered_keys = []
    for key in preferred_order:
        if key in all_keys:
            ordered_keys.append(key)
            all_keys.remove(key)

    ordered_keys.extend(sorted(all_keys))

    with open(output_csv, 'w', newline='', encoding='utf-8') as csvfile:
        writer = csv.DictWriter(csvfile, fieldnames=ordered_keys)
        writer.writeheader()

        for record in records:
            row = {key: record.get(key, '') for key in ordered_keys}
            writer.writerow(row)

    print(f"✅ CSV файл создан: {output_csv}")
    print(f"   Столбцов: {len(ordered_keys)}")

    try:
        import openpyxl
        from openpyxl import Workbook
        from openpyxl.styles import Font, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        print("\nСоздаю Excel файл с форматированием...")

        wb = Workbook()
        ws = wb.active
        ws.title = "Транзакции"

        for col_num, header in enumerate(ordered_keys, 1):
            cell = ws.cell(row=1, column=col_num, value=header)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='center')

        for row_num, record in enumerate(records, 2):
            for col_num, key in enumerate(ordered_keys, 1):
                value = record.get(key, '')
                ws.cell(row=row_num, column=col_num, value=value)

        for col_num, header in enumerate(ordered_keys, 1):
            max_length = len(str(header))
            for row_num in range(2, len(records) + 2):
                cell_value = ws.cell(row=row_num, column=col_num).value
                if cell_value:
                    max_length = max(max_length, len(str(cell_value)))

            column_letter = get_column_letter(col_num)
            ws.column_dimensions[column_letter].width = min(max_length + 2, 30)

        ws.auto_filter.ref = f"A1:{get_column_letter(len(ordered_keys))}1"

        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )

        for row in ws.iter_rows(min_row=1, max_row=len(records) + 1, max_col=len(ordered_keys)):
            for cell in row:
                cell.border = thin_border

        money_columns = ['reqamt', 'conamt', 'reqamt_sum', 'conamt_sum']
        for col_num, header in enumerate(ordered_keys, 1):
            if header in money_columns:
                column_letter = get_column_letter(col_num)
                for row in range(2, len(records) + 2):
                    cell = ws[f"{column_letter}{row}"]
                    if cell.value:
                        cell.number_format = '#,##0.00'

        excel_file = output_csv.replace('.csv', '.xlsx')
        wb.save(excel_file)

        print(f"✅ Excel файл создан: {excel_file}")
        print(f"   Форматирование применено")

    except ImportError:
        print("\n⚠️  Библиотека openpyxl не установлена.")
        print("   CSV файл создан. Чтобы получить Excel:")
        print("   1. Откройте transactions.csv в Excel")
        print("   2. Сохраните как 'Транзакции.xlsx' (Файл → Сохранить как)")
        print("   ИЛИ установите openpyxl: pip install openpyxl")

    # Выводим статистику
    print("\n" + "=" * 50)
    print("📊 СТАТИСТИКА:")
    print("=" * 50)

    # Статистика по статусам
    status_counts = {}
    for record in records:
        status = record.get('status', 'Неизвестно')
        status_counts[status] = status_counts.get(status, 0) + 1

    print("\n📈 Статусы транзакций:")
    for status, count in status_counts.items():
        percentage = (count / len(records)) * 100
        print(f"   {status}: {count} ({percentage:.1f}%)")

    total_reqamt = sum(r.get('reqamt', 0) for r in records) / 100
    total_conamt = sum(r.get('conamt', 0) for r in records) / 100

    print(f"\n💰 Суммарные объемы:")
    print(f"   Запрошено: {total_reqamt:,.2f} сум")
    print(f"   Проведено: {total_conamt:,.2f} сум")

    mcc_counts = {}
    for record in records:
        mcc = record.get('mcc', '')
        if mcc:
            mcc_counts[mcc] = mcc_counts.get(mcc, 0) + 1

    if mcc_counts:
        print(f"\n🏪 Топ MCC коды:")
        sorted_mcc = sorted(mcc_counts.items(), key=lambda x: x[1], reverse=True)[:5]
        for mcc, count in sorted_mcc:
            percentage = (count / len(records)) * 100
            print(f"   MCC {mcc}: {count} транзакций ({percentage:.1f}%)")

    print("\n" + "=" * 50)
    print("🎉 Готово! Файлы созданы успешно!")
    print("=" * 50)


if __name__ == "__main__":
    input_file = "name.txt"  # Ваш файл с логами!!! имя заменить!
    output_file = "transactions.csv"

    convert_log_to_excel(input_file, output_file)

    print("\n📌 ИНСТРУКЦИЯ:")
    print("1. Откройте файл 'transactions.csv' или 'transactions.xlsx' в Excel")
    print("2. Используйте автофильтр (стрелочки в заголовках) для фильтрации")
    print("3. Для суммы в сумах смотрите столбцы 'reqamt_sum' и 'conamt_sum'")
    print("4. Все транзакции со статусом 'Ошибка' (resp = -1)")