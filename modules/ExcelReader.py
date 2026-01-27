from openpyxl import load_workbook


class ExcelReader:
    """
    ExcelReader oparty o openpyxl.
    Bezpieczny dla plików produkcyjnych.
    """

    def __init__(self, path: str, values_only=False):
        """
        Inicjalizuje czytnik pliku Excel.

        Parametry:
            path (str): Ścieżka do pliku (np. .xlsx, .xlsm).
            values_only (bool): Jeśli True, zwraca wartości obliczone (data_only).
        """
        self.path = path
        self.values_only = values_only

        self.workbook = load_workbook(
            path,
            data_only=values_only,  
            keep_vba=True
        )

    def sheets(self):
        """
        Zwraca listę nazw arkuszy w workbooku.

        Zwraca:
            list[str]: Nazwy arkuszy.
        """
        return self.workbook.sheetnames

    def sheet(self, name):
        """
        Zwraca obiekt arkusza o podanej nazwie.

        Parametry:
            name (str): Nazwa arkusza.

        Zwraca:
            openpyxl.worksheet.worksheet.Worksheet: Arkusz.
        """
        return self.workbook[name]

    def cell(self, sheet, cell):
        """
        Zwraca wartość pojedynczej komórki.

        Parametry:
            sheet (str): Nazwa arkusza.
            cell (str): Adres komórki (np. 'A1').

        Zwraca:
            dowolny: Wartość komórki.
        """
        return self.workbook[sheet][cell].value

    def range(self, sheet, start_cell, end_cell):
        """
        Zwraca dane z zakresu jako listę wierszy (lista list).

        Parametry:
            sheet (str): Nazwa arkusza.
            start_cell (str): Komórka startowa (np. 'A1').
            end_cell (str): Komórka końcowa (np. 'C10').

        Zwraca:
            list[list]: Lista wierszy z wartościami komórek.
        """
        ws = self.workbook[sheet]
        data = []
        for row in ws[start_cell:end_cell]:
            data.append([c.value for c in row])
        return data

    def row(self, sheet, row_number):
        """
        Zwraca wartości z określonego wiersza.

        Parametry:
            sheet (str): Nazwa arkusza.
            row_number (int or str): Numer wiersza (np. 1).

        Zwraca:
            list: Lista wartości w wierszu.
        """
        ws = self.workbook[sheet]
        return [c.value for c in ws[row_number]]

    def column(self, sheet, col_letter):
        """
        Zwraca wartości z określonej kolumny.

        Parametry:
            sheet (str): Nazwa arkusza.
            col_letter (str): Litera kolumny (np. 'A').

        Zwraca:
            list: Lista wartości w kolumnie.
        """
        ws = self.workbook[sheet]
        return [c.value for c in ws[col_letter]]

    def iter_rows(self, sheet, min_row=None, max_row=None):
        """
        Iteruje po wierszach arkusza i zwraca wartości jako listy.

        Parametry:
            sheet (str): Nazwa arkusza.
            min_row (int, opcjonalnie): Numer pierwszego wiersza do iteracji.
            max_row (int, opcjonalnie): Numer ostatniego wiersza do iteracji.

        Zwraca:
            list: Lista wartości dla każdego wiersza.
        """
        ws = self.workbook[sheet]
        for row in ws.iter_rows(min_row=min_row, max_row=max_row):
            yield [c.value for c in row]

    def close(self):
        """
        Zamyka workbook i zwalnia zasoby.
        """
        self.workbook.close()
