from main_with_class import ExcelParserService


def start():
    sheet_data = ExcelParserService(excel_path='timetable_test.xlsx')()
    print(sheet_data)


if __name__ == '__main__':
    start()

