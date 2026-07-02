import os

from dotenv import load_dotenv

from app.yandex_uploader import YandexDiskClient

load_dotenv()

TOKEN = os.getenv('YA_DISK_TOKEN')

if not TOKEN:
    raise ValueError('DISK_TOKEN not found in .env')


def main():
    """Основная функция для демонстрации работы"""
    print("=" * 50)
    print("ЗАГРУЗКА ФАЙЛА НА ЯНДЕКС ДИСК")
    print("=" * 50)

    client = YandexDiskClient(TOKEN)

    folder = 'disk:/Мои отчёты'
    filename = 'тестовый_отчёт'

    print(f"\nСоздаём и загружаем файл '{filename}.xlsx "
          f"в папку '{folder}'...")

    try:
        public_url = client.create_and_upload_excel(folder, filename)
        print("\n" + "=" * 50)
        print("УСПЕХ! Файл загружен")
        print("=" * 50)
        print(f"Публичная ссылка: {public_url}")
        print("\nВы можете открыть эту ссылку в браузере")
    except Exception as e:
        print(f"\nОшибка: {e}")


if __name__ == '__main__':
    main()
