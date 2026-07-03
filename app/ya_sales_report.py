import io
import os
from datetime import datetime

import httpx
import pandas as pd
import xlsxwriter
from dotenv import load_dotenv

load_dotenv()

TOKEN = os.getenv('YA_DISK_TOKEN')

if not TOKEN:
    raise ValueError("YANDEX_DISK_TOKEN не найден в .env-файле")


# ============================================================
# ФУНКЦИИ ДЛЯ РАБОТЫ С ДАННЫМИ И EXCEL
# ============================================================

def prepare_data() -> pd.DataFrame:
    """Создаёт DataFrame с данными о продажах и итоговой строкой"""
    data = {
        'Товар': ['Ноутбук', 'Мышь', 'Стол', 'Стул', 'Бумага'],
        'Категория': ['Электроника', 'Электроника', 'Мебель', 'Мебель', 'Канцелярия'],
        'Цена': [89990, 1500, 12990, 4990, 349],
        'Количество': [5, 20, 3, 8, 50]
    }

    df = pd.DataFrame(data)
    df['Сумма'] = df['Цена'] * df['Количество']

    total_row = pd.DataFrame({
        'Товар': ['ИТОГО:'],
        'Категория': [''],
        'Цена': [''],
        'Количество': [''],
        'Сумма': [df['Сумма'].sum()]
    })

    df = pd.concat([df, total_row], ignore_index=True)

    return df


def create_excel_report(df: pd.DataFrame) -> bytes:
    """Создаёт Excel-файл с отчётом и возвращает его в виде байтов"""
    output = io.BytesIO()
    workbook = xlsxwriter.Workbook(output)
    worksheet = workbook.add_worksheet("Продажи")

    header_format = workbook.add_format({
        'bold': True,
        'bg_color': '#4472C4',
        'font_color': 'white',
        'border': 1,
        'align': 'center'
    })

    text_format = workbook.add_format({
        'border': 1,
        'align': 'left'
    })

    number_format = workbook.add_format({
        'border': 1,
        'num_format': '# ##0',
        'align': 'right'
    })

    money_format = workbook.add_format({
        'border': 1,
        'num_format': '# ##0 ₽',
        'align': 'right'
    })

    total_format = workbook.add_format({
        'bold': True,
        'border': 1,
        'num_format': '# ##0 ₽',
        'align': 'right',
        'bg_color': '#D9E1F2'
    })

    headers = ['Товар', 'Категория', 'Цена', 'Количество', 'Сумма']
    for col_num, header in enumerate(headers):
        worksheet.write(0, col_num, header, header_format)

    for row_num, row in enumerate(df.iterrows(), start=1):
        row_data = row[1]

        if row_data['Товар'] == 'ИТОГО:':
            worksheet.write(row_num, 0, row_data['Товар'], total_format)
            worksheet.write(row_num, 1, '', total_format)
            worksheet.write(row_num, 2, row_data['Цена'], total_format)
            worksheet.write(row_num, 3, row_data['Количество'], total_format)
            worksheet.write(row_num, 4, row_data['Сумма'], total_format)
        else:
            worksheet.write(row_num, 0, row_data['Товар'], text_format)
            worksheet.write(row_num, 1, row_data['Категория'], text_format)
            worksheet.write(row_num, 2, row_data['Цена'], money_format)
            worksheet.write(row_num, 3, row_data['Количество'], number_format)
            worksheet.write(row_num, 4, row_data['Сумма'], money_format)

    worksheet.set_column('A:A', 15)
    worksheet.set_column('B:B', 18)
    worksheet.set_column('C:C', 15)
    worksheet.set_column('D:D', 12)
    worksheet.set_column('E:E', 18)

    workbook.close()
    output.seek(0)

    return output.getvalue()


def get_filename_with_date() -> str:
    """Формирует имя файла с текущей датой"""
    now = datetime.now()
    date_str = now.strftime('%Y-%m-%d %H:%M:%S')
    return f"отчёт_о_продажах_{date_str}.xlsx"


# ============================================================
# КЛИЕНТ ДЛЯ РАБОТЫ С ЯНДЕКС ДИСКОМ
# ============================================================

class YandexDiskClient:
    """Простой клиент для Яндекс Диска"""

    def __init__(self, token: str):
        self.token = token
        self.base_url = "https://cloud-api.yandex.net/v1/disk"
        self.headers = {"Authorization": f"OAuth {token}"}

    def get_upload_url(self, file_path: str) -> str:
        """Получает ссылку для загрузки файла"""
        params = {
            "path": file_path,
            "overwrite": "true"
        }
        with httpx.Client() as client:
            response = client.get(
                f"{self.base_url}/resources/upload",
                headers=self.headers,
                params=params
            )
            response.raise_for_status()
            return response.json()["href"]

    def upload_file(self, upload_url: str, file_content: bytes):
        """Загружает файл по полученной ссылке"""
        with httpx.Client(verify=False) as client:
            response = client.put(
                upload_url,
                content=file_content,
                headers={"Content-Type": "application/octet-stream"}
            )
            response.raise_for_status()
            print("   Файл успешно загружен")

    def publish_file(self, file_path: str) -> str:
        """Делает файл публичным и возвращает ссылку"""
        params = {"path": file_path}
        with httpx.Client() as client:
            response = client.put(
                f"{self.base_url}/resources/publish",
                headers=self.headers,
                params=params
            )
            response.raise_for_status()

            response = client.get(
                f"{self.base_url}/resources",
                headers=self.headers,
                params=params
            )
            response.raise_for_status()
            data = response.json()
            return data.get("public_url", "")


# ============================================================
# ЗАПУСК ПРОГРАММЫ
# ============================================================

def main():
    print("\n" + "=" * 60)
    print("АВТОМАТИЧЕСКИЙ ОТЧЁТ НА ЯНДЕКС ДИСК")
    print("=" * 60)

    print("\n1. Формируем данные о продажах...")
    df = prepare_data()
    print(f"   Создано {len(df)} записей")
    print(f"   Общая сумма продаж: {df[df['Товар'] == 'ИТОГО:']['Сумма'].values[0]:,.0f} ₽")

    print("\n2. Создаём Excel-отчёт...")
    file_content = create_excel_report(df)
    print(f"   Размер файла: {len(file_content)} байт")

    print("\n3. Формируем имя файла...")
    filename = get_filename_with_date()
    print(f"   Имя файла: {filename}")

    print("\n4. Загружаем на Яндекс Диск...")
    client = YandexDiskClient(TOKEN)

    file_path = f"disk:/{filename}"
    upload_url = client.get_upload_url(file_path)
    client.upload_file(upload_url, file_content)

    print("\n5. Делаем файл публичным...")
    public_url = client.publish_file(file_path)

    print("\n" + "=" * 60)
    print("ГОТОВО!")
    print("=" * 60)
    print(f"\nФайл загружен на Яндекс Диск")
    print(f"Имя файла: {filename}")
    print(f"\nПубличная ссылка: {public_url}")
    print("\nВы можете открыть ссылку в браузере или скопировать её.")


if __name__ == "__main__":
    main()
