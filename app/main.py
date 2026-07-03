import os

from dotenv import load_dotenv

from app.yandex_uploader import YandexDiskClient

load_dotenv()

TOKEN = os.getenv('YA_DISK_TOKEN')

if not TOKEN:
    raise ValueError('DISK_TOKEN not found in .env')


def main():
    """Основная функция для демонстрации работы"""
    print("=" * 60)
    print("УПРАВЛЕНИЕ ФАЙЛАМИ НА ЯНДЕКС ДИСКЕ")
    print("=" * 60)

    client = YandexDiskClient(TOKEN)

    folder = "disk:/Мои отчёты"
    filename = "отчёт_2025"

    print("\n1. Создаём и загружаем файл...")
    public_url = client.create_and_upload_excel(folder, filename)
    print(f"   Публичная ссылка: {public_url}")

    print("\n2. Скачиваем файл...")
    content = client.download_file(f"{folder}/{filename}.xlsx")
    # Сохраняем на диск
    with open("скачанный_файл.xlsx", "wb") as f:
        f.write(content)

    print(f"   Скачано {len(content)} байт")

    print("\n3. Перемещаем файл в архив...")
    # Создаём папку "Архив", если её нет
    if not client.check_folder_exists("disk:/Архив"):
        client._create_folder("disk:/Архив")

    client.move_file(
        f"{folder}/{filename}.xlsx",
        f"disk:/Архив/{filename}.xlsx"
    )

    print("\n4. Проверяем, опубликован ли файл в новом месте...")
    is_pub = client.is_public(f"disk:/Архив/{filename}.xlsx")
    print(f"   Публикация: {'активна' if is_pub else 'не активна'}")

    print("\n5. Снимаем публикацию...")
    client.unpublish_file(f"disk:/Архив/{filename}.xlsx")

    print("\n6. Удаляем файл...")
    client.delete_file(f"disk:/Архив/{filename}.xlsx")

    print("\n" + "=" * 60)
    print("ВСЕ ОПЕРАЦИИ ВЫПОЛНЕНЫ")
    print("=" * 60)


if __name__ == '__main__':
    main()
