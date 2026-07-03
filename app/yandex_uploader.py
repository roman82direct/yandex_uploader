import io  # позволяет работать с файлами в оперативной памяти. Вместо сохранения Excel на диск мы создадим его в памяти
import httpx
import xlsxwriter


class YandexDiskClient:
    """Простой клиент для работы с Яндекс Диском."""

    def __init__(self, token: str):
        self.token = token
        self.base_url = 'https://cloud-api.yandex.net/v1/disk'
        self.headers = {'Authorization': f'OAuth {token}'}

    def _create_folder(self, folder_path: str):
        """Создаёт папку на Диске, если её нет"""
        params = {'path': folder_path}

        with httpx.Client() as client:
            response = client.put(
                f'{self.base_url}/resources',
                headers=self.headers,
                params=params
            )

            if response.status_code == 409:
                print(f"Папка '{folder_path}' уже существует")
                return
            response.raise_for_status()
            print(f"Папка '{folder_path}' успешно создана")

    def check_folder_exists(self, folder_path: str) -> bool:
        """Проверяет, существует ли папка на Диске"""
        params = {"path": folder_path}

        with httpx.Client() as client:
            response = client.get(
                f"{self.base_url}/resources",
                headers=self.headers,
                params=params
            )

            if response.status_code == 200:
                return True
            elif response.status_code == 404:
                return False
            else:
                response.raise_for_status()
                return False

    def get_upload_url(self, file_path: str, overwrite: bool = True) -> str:
        """Получает ссылку для загрузки файла"""
        params = {
            "path": file_path,
            "overwrite": str(overwrite).lower()
        }

        with httpx.Client() as client:
            response = client.get(
                f"{self.base_url}/resources/upload",
                headers=self.headers,
                params=params
            )
            response.raise_for_status()
            #  href — это и есть временная ссылка для загрузки.
            # Эта ссылка действует ограниченное время (обычно около 30 минут)
            # и только для одной загрузки.
            return response.json()["href"]

    def upload_file(self, upload_url: str, file_content: bytes):
        """Загружает файл по полученной ссылке"""
        with httpx.Client(verify=False) as client:
            response = client.put(
                upload_url,
                content=file_content,
                headers={"Content-Type": "application/octet-stream"}  # отправляем бинарные данные
            )
            response.raise_for_status()
            print("Файл успешно загружен")

    def is_public(self, file_path: str) -> bool:
        """Проверяет, опубликован ли файл"""
        params = {"path": file_path}

        with httpx.Client() as client:
            response = client.get(
                f"{self.base_url}/resources",
                headers=self.headers,
                params=params
            )
            response.raise_for_status()
            data = response.json()
            return data.get("public_url") is not None

    def publish_file(self, file_path: str) -> str:
        """
        Делает файл публичным и возвращает ссылку.

        Если файл уже был опубликован, повторная публикация не создаёт
        новую ссылку — возвращается старая.
        """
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

    def unpublish_file(self, file_path: str):
        """Снимает публикацию с файла"""
        params = {"path": file_path}

        with httpx.Client() as client:
            response = client.put(
                f"{self.base_url}/resources/unpublish",
                headers=self.headers,
                params=params
            )
            response.raise_for_status()
            print(f"Публикация файла '{file_path}' отключена")

    def create_and_upload_excel(self, folder_path: str, filename: str) -> str:
        """
        Создаёт простой Excel-файл в памяти и загружает его на Диск.
        Возвращает публичную ссылку на файл.
        """
        # 1. Проверяем, существует ли папка
        if not self.check_folder_exists(folder_path):
            print(f"Папка '{folder_path}' не найдена, создаём...")
            self._create_folder(folder_path)

        # 2. Формируем полный путь к файлу
        file_path = f"{folder_path}/{filename}.xlsx"

        # 3. Создаём Excel-файл в памяти
        output = io.BytesIO()
        workbook = xlsxwriter.Workbook(output)
        worksheet = workbook.add_worksheet("Тестовый лист")

        worksheet.write('A1', 'Привет, Яндекс Диск!')
        worksheet.write('A2', 'Это наш первый загруженный файл')
        worksheet.write('B1', 'Дата')
        worksheet.write('B2', '2025')

        workbook.close()
        output.seek(0)  # Возвращаем указатель в начало

        # 4. Получаем ссылку для загрузки
        upload_url = self.get_upload_url(file_path)

        # 5. Загружаем файл
        self.upload_file(upload_url, output.getvalue())

        # 6. Делаем файл публичным и возвращаем ссылку
        public_url = self.publish_file(file_path)
        return public_url

    def get_download_url(self, file_path: str) -> str:
        """Получает ссылку для скачивания файла"""
        params = {"path": file_path}

        with httpx.Client() as client:
            response = client.get(
                f"{self.base_url}/resources/download",
                headers=self.headers,
                params=params
            )
            response.raise_for_status()
            return response.json()["href"]

    def download_file(self, file_path: str) -> bytes:
        """Скачивает файл с Диска и возвращает его содержимое в виде байтов"""
        download_url = self.get_download_url(file_path)

        # follow_redirects=True — важно, потому что Яндекс возвращает редирект
        with httpx.Client(verify=False, follow_redirects=True) as client:
            response = client.get(download_url)
            response.raise_for_status()
            print(f"Файл '{file_path}' успешно скачан")
            return response.content

        # # Скачиваем файл и сохраняем себе на диск
        # file_content = client.download_file("disk:/Мои отчёты/отчёт.xlsx")
        # with open("скачанный_файл.xlsx", "wb") as f:
        #     f.write(file_content)

    def delete_file(self, file_path: str, permanently: bool = False):
        """
        Удаляет файл или папку с Диска
        permanently: если True — удаляет навсегда, если False — в корзину
        """
        params = {
            "path": file_path,
            "permanently": str(permanently).lower()
        }

        with httpx.Client() as client:
            response = client.delete(
                f"{self.base_url}/resources",
                headers=self.headers,
                params=params
            )
            response.raise_for_status()
            print(f"Файл '{file_path}' успешно удалён")

    def move_file(self, from_path: str, to_path: str, overwrite: bool = False):
        """Перемещает файл или папку из одного места в другое"""
        params = {
            "from": from_path,
            "path": to_path,
            "overwrite": str(overwrite).lower()
        }

        with httpx.Client() as client:
            response = client.post(
                f"{self.base_url}/resources/move",
                headers=self.headers,
                params=params
            )
            response.raise_for_status()
            print(f"Файл перемещён из '{from_path}' в '{to_path}'")

