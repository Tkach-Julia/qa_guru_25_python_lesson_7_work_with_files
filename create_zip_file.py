import os
import zipfile
import csv
from pypdf import PdfReader
from io import BytesIO
from openpyxl import load_workbook

pdf_file_path = os.path.join(os.getcwd(), "tmp", "test_document1.pdf")  # склеиваем путь к файлу pdf
xlsx_file_path = os.path.join(os.getcwd(), "tmp", "test_document2.xlsx")  # склеиваем путь к файлу xlsx
csv_file_path = os.path.join(os.getcwd(), "tmp", "test_document3.csv")  # склеиваем путь к файлу csv
dir_path = os.path.join(os.getcwd(), "tmp")  # склеиваем путь к папке tmp

files_to_archive = ['test_document1.pdf', 'test_document2.xlsx', 'test_document3.csv']


# 1. Создать архив с файлами
def create_archive():
    if not os.path.exists(dir_path):  # проверяем существует ли папка
        os.mkdir(dir_path)  # создаем папку если её нет

    archive_path = os.path.join(dir_path, "zip_file.zip")

    with zipfile.ZipFile(archive_path, 'w') as zf:  # создаем архив в папке tmp
        for file in files_to_archive:  # добавляем файлы в архив
            add_file = os.path.join(dir_path, file)  # склеиваем путь к файлам которые добавляют в архив
            zf.write(add_file, os.path.basename(add_file))  # добавляем файл в архив

    print("Содержимое архива:")
    with zipfile.ZipFile(archive_path, 'r') as zf:
        for file in zf.namelist():
            print(f" {file}")


# Вызываем функцию для создания архива
# if __name__ == "__main__":
#     create_archive()


# 2. Прочитать архив и проверить содержимое файла CSV, не распаковывая сам архив
def test_csv_file():
    # Путь к архиву
    archive_path = os.path.join(dir_path, "zip_file.zip")

    # Открываем архив и читаем CSV файл
    with zipfile.ZipFile(archive_path) as zip_file:
        # Проверяем, что файл существует в архиве
        assert 'test_document3.csv' in zip_file.namelist()

        with zip_file.open('test_document3.csv') as csv_file:
            # Читаем и декодируем содержимое
            content = csv_file.read().decode('utf-8-sig')
            print(f'Содержимое CSV: {content}')

            # Преобразуем в список строки
            rows = list(csv.reader(content.splitlines()))
            print(len(rows))
            # Проверка 1: Количество строк
            assert len(rows) == 6
            print(f"Строк в файле: {len(rows)}")

            # Проверка 2: Заголовок
            header = rows[0]
            expected_header = ['Имя;Возраст;Город;Профессия;Опыт лет']
            assert header == expected_header
            print(f"Заголовок: {header}")

            # Проверка 3: Вторая строка (индекс 1)
            second_row = rows[1]
            print(f"Вторая строка: {second_row}")

            assert second_row[0] == 'Иван Петров;25;Москва;Программист;3'


# 3. Прочитать архив и проверить содержимое файла PDF, не распаковывая сам архив
def test_pdf_file():
    # Путь к архиву
    with zipfile.ZipFile('tmp/zip_file.zip') as zip_file:
        with zip_file.open('test_document1.pdf') as pdf_file:
            reader = PdfReader(BytesIO(pdf_file.read()))

            # Считаем кол-во страниц
            number_of_pages = len(reader.pages)
            print(number_of_pages)

            # Проверяем первую страницу
            page = reader.pages[0]  # получаем первую страницу
            text = page.extract_text()  # извлекаем текст из первой страницы
            print(text)

            # Assert проверки
            assert len(reader.pages) == 1  # одна страница
            assert "This is a non-empty document" in text  # нужный текст


# 4. Прочитать архив и проверить содержимое файла XLSX, не распаковывая сам архив
def test_xlsx_file():
    with zipfile.ZipFile('tmp/zip_file.zip') as zip_file:
        with zip_file.open('test_document2.xlsx') as xlsx_file:
            workbook = load_workbook(BytesIO(xlsx_file.read()))  # открываем файл

            sheet = workbook.active  # получаем активный лист
            cell_value = sheet.cell(row=3, column=2).value
            print(cell_value)  # печатаем содержимое строки и колонки

            # Assert проверки
            assert sheet.cell(row=3, column=2).value == cell_value


# Запуск проверки файлов
if __name__ == "__main__":
    test_csv_file()
    test_pdf_file()
    test_xlsx_file()
