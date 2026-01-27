from openpyxl import load_workbook
import shutil
import os


class ExcelWriter:
    """
    Wrapper dla openpyxl,
    który NIE niszczy istniejącego pliku.
    """

    def __init__(self, path: str):
        self.original_path = path
        self.temp_path = path.replace(".xls", "_tmp.xls")

        shutil.copy2(self.original_path, self.temp_path)

        self.workbook = load_workbook(
            self.temp_path,
            data_only=False,
            keep_vba=True
        )

    def sheet(self, name):
        """Zwraca worksheet o podanej nazwie"""
        return self.workbook[name]

    def write(self, sheet, cell, value):
        """Zapis pojedynczej komórki"""
        self.workbook[sheet][cell].value = value

    def save(self):
        """Commit transakcji"""
        self.workbook.save(self.temp_path)
        shutil.move(self.temp_path, self.original_path)

    def close(self):
        self.save()

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        if exc_type is None:
            self.save()
        else:
            os.remove(self.temp_path)
