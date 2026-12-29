"""
Заготовка прямого подключения к 1С через COM (V83.COMConnector).
Используется, если Python запускается на машине с установленной 1С:Предприятие 8.3
и включено право «Внешнее соединение».

Если доступа к COM нет (например, работа через RDP-терминал), основной пайплайн
работает через файловые выгрузки: 1С -> CSV/XLSX -> main.py.
"""

from dataclasses import dataclass
from typing import Optional


@dataclass
class OneCConnectionConfig:
    connection_string: str  # например: 'File="C:\\Bases\\Acc";Usr="Admin";Pwd="";'


def fetch_stock_via_com(config: OneCConnectionConfig) -> Optional[list[tuple]]:
    try:
        import win32com.client  # pywin32
    except ImportError:
        print("pywin32 не установлен. Используйте файловый режим (main.py).")
        return None

    try:
        connector = win32com.client.Dispatch("V83.COMConnector")
        conn = connector.Connect(config.connection_string)

        # Пример выполнения запроса на встроенном языке 1С:
        query = conn.NewObject("Query")
        query.Text = (
            "ВЫБРАТЬ ПЕРВЫЕ 100 "
            "Номенклатура.Наименование КАК Номенклатура, "
            "ЕСТЬNULL(Остатки.КоличествоОстаток, 0) КАК Количество "
            "ИЗ Справочник.Номенклатура КАК Номенклатура "
            "ЛЕВОЕ СОЕДИНЕНИЕ РегистрНакопления.ТоварыНаСкладах.Остатки КАК Остатки "
            "ПО Остатки.Номенклатура = Номенклатура.Ссылка"
        )
        result = query.Execute().Unload()
        rows = []
        for row in result:
            rows.append((str(row.Номенклатура), float(row.Количество)))
        return rows
    except Exception as exc:  # noqa: BLE001
        print(f"COM-подключение недоступно: {exc}")
        return None


if __name__ == "__main__":
    # Пример строки подключения к файловой базе 1С:
    cfg = OneCConnectionConfig(
        connection_string='File="C:\\1C_Bases\\Demo";Usr="Администратор";Pwd="";'
    )
    data = fetch_stock_via_com(cfg)
    print(data if data is not None else "Работаем через файловую выгрузку main.py")