# -*- coding: utf-8 -*-
"""
Zabbix Junk Triggers Tool — отключение/включение «мусорных» триггеров уведомлений.
Один exe: настройка URL, токен или логин/пароль, выбор триггеров, ручной ввод.
Сохраняет настройки и пользовательские триггеры в папке запуска.
"""
# Версия для сборки (формат X.YY.ZZZ). При запуске build_exe.bat версия увеличивается автоматически:
#   build_exe.bat         — мелкие правки, +0.00.001
#   build_exe.bat minor   — средние, +0.01.0
#   build_exe.bat major   — значительные, +1.00.0
APP_VERSION = "1.02.000"

import base64
import json
import os
import re
import ssl
import sys
import threading
import tkinter as tk
from datetime import datetime
from tkinter import ttk, messagebox, scrolledtext
import urllib.request
import urllib.error
from urllib.parse import urljoin, urlparse

# Папка конфигурации — рядом с exe или со скриптом
def _config_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))

CONFIG_DIR = _config_dir()
CONFIG_FILE = os.path.join(CONFIG_DIR, "zabbix_junk_tool_config.json")
HISTORY_FILE = os.path.join(CONFIG_DIR, "zabbix_junk_tool_history.csv")
HISTORY_HTML_FILE = os.path.join(CONFIG_DIR, "zabbix_junk_tool_history.html")
HISTORY_XLSX_FILE = os.path.join(CONFIG_DIR, "zabbix_junk_tool_history.xlsx")
CSV_SEP = ";"  # разделитель для CSV (Excel корректно открывает с ;)
# В ячейке «Детали» список храним в одну строку (без переносов), чтобы одна запись = одна строка CSV и Excel не ломал таблицу
DETAILS_IN_CELL_SEP = " | "
# Порядок колонок по правилам оформления журналов: дата, время, действие, описание, счётчики, детали последним
HISTORY_HEADERS = ["Дата", "Время", "Действие", "Краткое описание", "Отключено", "Закрыто проблем", "Список отключённых (детали)"]

# Простое шифрование токена (XOR + base64), чтобы не хранить в открытом виде
_TOKEN_KEY = b"ZjT0olLk9"  # ключ повторяется по длине

def _token_encrypt(plain: str) -> str:
    if not plain:
        return ""
    b = plain.encode("utf-8")
    key = (_TOKEN_KEY * (len(b) // len(_TOKEN_KEY) + 1))[:len(b)]
    return base64.b64encode(bytes(x ^ y for x, y in zip(b, key))).decode("ascii")

def _token_decrypt(enc: str) -> str:
    if not enc:
        return ""
    try:
        b = base64.b64decode(enc.encode("ascii"))
        key = (_TOKEN_KEY * (len(b) // len(_TOKEN_KEY) + 1))[:len(b)]
        return bytes(x ^ y for x, y in zip(b, key)).decode("utf-8")
    except Exception:
        return ""

def load_config():
    """Загрузить настройки из файла. Возвращает dict: base_url, port_override, token_encrypted, custom_triggers, template_filter, template_id, template_name."""
    out = {
        "base_url": "", "port_override": "", "token_encrypted": "", "custom_triggers": [],
        "template_filter": False, "template_id": "", "template_name": "",
    }
    if not os.path.isfile(CONFIG_FILE):
        return out
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        out["base_url"] = data.get("base_url", "")
        out["port_override"] = data.get("port_override", "")
        out["token_encrypted"] = data.get("token_encrypted", "")
        out["custom_triggers"] = data.get("custom_triggers", [])
        if not isinstance(out["custom_triggers"], list):
            out["custom_triggers"] = []
        out["template_filter"] = bool(data.get("template_filter", False))
        out["template_id"] = data.get("template_id", "") or ""
        out["template_name"] = data.get("template_name", "") or ""
    except Exception:
        pass
    return out

def save_config(base_url: str, port_override: str, token_plain: str, custom_triggers: list,
                template_filter: bool = False, template_id: str = "", template_name: str = ""):
    """Сохранить настройки. Токен сохраняется в зашифрованном виде."""
    data = {
        "base_url": base_url,
        "port_override": port_override,
        "token_encrypted": _token_encrypt(token_plain) if token_plain else "",
        "custom_triggers": custom_triggers,
        "template_filter": template_filter,
        "template_id": template_id,
        "template_name": template_name,
    }
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

def _csv_escape(s: str) -> str:
    """Экранировать поле для CSV (если содержит разделитель или кавычки)."""
    s = str(s).replace('"', '""')
    if CSV_SEP in s or "\n" in s or '"' in s:
        return '"' + s + '"'
    return s


def append_history(action: str, keys_or_count: str, triggers_count: int, problems_closed: int = 0, details: str = None):
    """Добавить запись в CSV (только дописывание, без перезаписи) и обновить HTML/XLSX. details — список триггеров/проблем (в CSV хранится в одну строку через |)."""
    try:
        now = datetime.now()
        date_str = now.strftime("%d.%m.%Y")
        time_str = now.strftime("%H:%M:%S")
        # Детали в одну строку: одна запись = одна строка файла (Excel и парсер не путают колонки)
        details_one_line = (details or "").replace("\r\n", "\n").replace("\r", "\n").replace("\n", DETAILS_IN_CELL_SEP).strip()
        need_header = not os.path.isfile(HISTORY_FILE)
        with open(HISTORY_FILE, "a", encoding="utf-8-sig") as f:
            if need_header:
                f.write(CSV_SEP.join(HISTORY_HEADERS) + "\n")
            row = [date_str, time_str, action, keys_or_count, str(triggers_count), str(problems_closed), details_one_line]
            f.write(CSV_SEP.join(_csv_escape(x) for x in row) + "\n")
        _write_history_html()
        _write_history_xlsx()
    except Exception:
        pass


def _read_history_csv_rows():
    """Прочитать все строки из CSV (без заголовка). Возвращает list of list."""
    if not os.path.isfile(HISTORY_FILE):
        return []
    rows = []
    try:
        with open(HISTORY_FILE, "r", encoding="utf-8-sig") as f:
            lines = f.readlines()
        if not lines:
            return []
        for line in lines[1:]:  # skip header
            line = line.rstrip("\n\r")
            if not line:
                continue
            # простой разбор CSV (поля в кавычках могут содержать ;)
            row = []
            i = 0
            while i < len(line):
                if line[i] == '"':
                    i += 1
                    cell = []
                    while i < len(line):
                        if line[i] == '"':
                            if i + 1 < len(line) and line[i + 1] == '"':
                                cell.append('"')
                                i += 2
                            else:
                                i += 1
                                break
                        else:
                            cell.append(line[i])
                            i += 1
                    row.append("".join(cell))
                else:
                    cell = []
                    while i < len(line) and line[i] != CSV_SEP:
                        cell.append(line[i])
                        i += 1
                    row.append("".join(cell).strip())
                    if i < len(line):
                        i += 1
            rows.append(row)
    except Exception:
        pass
    return rows


def _details_to_lines(details_raw: str):
    """Из ячейки «Детали» (в CSV — одна строка с разделителем | или старый формат с \\n) получить список строк для отображения."""
    if not details_raw or not details_raw.strip():
        return []
    s = details_raw.replace("\r\n", "\n").replace("\r", "\n").replace(DETAILS_IN_CELL_SEP, "\n")
    return [x.strip() for x in s.split("\n") if x.strip()]


def _write_history_html():
    """Сгенерировать HTML-отчёт по истории из CSV. Одна запись = одна строка; колонки по стандарту журнала событий."""
    rows = _read_history_csv_rows()
    try:
        with open(HISTORY_HTML_FILE, "w", encoding="utf-8") as f:
            f.write("""<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>История — Zabbix Junk Triggers Tool {}</title>
<style>
* { box-sizing: border-box; }
body { font-family: Segoe UI, Arial, sans-serif; margin: 20px; background: #f5f5f5; max-width: 100%; }
h1 { color: #333; }
p.sub { color: #555; font-size: 0.95em; }
table { border-collapse: collapse; background: white; box-shadow: 0 1px 3px rgba(0,0,0,.1); width: 100%; min-width: 800px; }
th, td { padding: 8px 10px; text-align: left; border: 1px solid #ddd; }
th { background: #2c3e50; color: white; font-weight: 600; }
td.col-date { width: 9%; min-width: 80px; }
td.col-time { width: 7%; min-width: 70px; }
td.col-action { width: 14%; min-width: 120px; }
td.col-summary { width: 18%; min-width: 140px; word-break: break-word; }
td.col-num { width: 8%; min-width: 70px; text-align: right; }
td.col-details { width: 44%; min-width: 320px; overflow: visible; vertical-align: top; }
tr:nth-child(even) { background: #f9f9f9; }
tr.row-disable { background: #ffebee; }
tr.row-enable { background: #e8f5e9; }
tr:hover { filter: brightness(0.97); }
details { display: block; width: 100%; }
details summary { cursor: pointer; }
pre.inside-details { max-height: 320px; overflow: auto; white-space: pre-wrap; word-break: break-word; margin: 6px 0 0 0; padding: 8px; font-size: 0.9em; width: 100%; min-width: 280px; background: #fafafa; border: 1px solid #eee; border-radius: 4px; }
@media (min-width: 1000px) { table { width: 98%; max-width: 98vw; } }
</style>
</head>
<body>
<h1>История отключений и включений триггеров</h1>
<p class="sub">Журнал событий. Файл обновляется при каждом действии. Исходные данные — CSV (файл не перезаписывается, только дополняется).</p>
<table role="grid" aria-label="Журнал событий">
<caption>Журнал: дата, время, действие, краткое описание, счётчики, список отключённых (последняя колонка — раскрыть)</caption>
<thead><tr>
<th scope="col">Дата</th>
<th scope="col">Время</th>
<th scope="col">Действие</th>
<th scope="col">Краткое описание</th>
<th scope="col">Отключено</th>
<th scope="col">Закрыто проблем</th>
<th scope="col">Список отключённых (раскрыть)</th>
</tr></thead>
<tbody>
""".format(APP_VERSION))
            for row in rows:
                while len(row) < 7:
                    row.append("")
                date_, time_, action, summary, cnt, closed = row[0], row[1], row[2], row[3], row[4], row[5]
                details_raw = row[6] if len(row) > 6 else ""
                action_lower = (action or "").lower()
                if "отключ" in action_lower or "disable" in action_lower:
                    tr_class = ' class="row-disable"'
                elif "включ" in action_lower or "enable" in action_lower:
                    tr_class = ' class="row-enable"'
                else:
                    tr_class = ""
                f.write("<tr" + tr_class + ">")
                f.write('<td class="col-date">' + _html_escape(date_) + "</td>")
                f.write('<td class="col-time">' + _html_escape(time_) + "</td>")
                f.write('<td class="col-action">' + _html_escape(action) + "</td>")
                f.write('<td class="col-summary">' + _html_escape(summary) + "</td>")
                f.write('<td class="col-num">' + _html_escape(cnt) + "</td>")
                f.write('<td class="col-num">' + _html_escape(closed) + "</td>")
                lines = _details_to_lines(details_raw)
                if lines:
                    n = len(lines)
                    summary_text = f"Раскрыть список ({n} шт.)"
                    pre_content = _html_escape("\n".join(lines))
                    f.write('<td class="col-details"><details><summary>' + _html_escape(summary_text) + '</summary><pre class="inside-details">' + pre_content + "</pre></details></td>")
                else:
                    f.write('<td class="col-details"></td>')
                f.write("</tr>\n")
            f.write("</tbody></table></body></html>\n")
    except Exception:
        pass


def _write_history_xlsx():
    """Сгенерировать XLSX-отчёт с фиксированной шириной столбцов (даты и всё отображаются в Excel)."""
    try:
        import openpyxl
        from openpyxl.utils import get_column_letter
    except ImportError:
        return
    rows = _read_history_csv_rows()
    if not rows:
        return
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "История"
        for col, h in enumerate(HISTORY_HEADERS, 1):
            ws.cell(row=1, column=col, value=h)
        for r, row in enumerate(rows, 2):
            padded = (row + [""] * 7)[:7]
            for c, val in enumerate(padded, 1):
                ws.cell(row=r, column=c, value=val or "")
        # Ширина столбцов: дата 12, время 10, действие 22, кратко 35, отключено 10, закрыто 10, детали 55
        for col, width in [(1, 12), (2, 10), (3, 22), (4, 35), (5, 10), (6, 10), (7, 55)]:
            ws.column_dimensions[get_column_letter(col)].width = width
        ws.freeze_panes = "A2"
        wb.save(HISTORY_XLSX_FILE)
    except Exception:
        pass


def _html_escape(s: str) -> str:
    return str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")

# --- Известные «мусорные» триггеры (поиск по подстроке в описании триггера) ---
# ВАЖНО: ключ ищется как подстрока в description. Короткие ключи («Sense», «ose», «VSS»)
# дают ложные совпадения (batterySense, PFSense/OPNsense, Veeam VSS) — не использовать.
# Не добавляем: Interface wlan2(): Link down, W32Time. Список для правки — см. KNOWN_JUNK_SERVICES_LIST.txt.
KNOWN_JUNK_SERVICES = [
    ("sppsvc", "Защита программного обеспечения (Software Protection)"),
    ("camsvc", "Служба диспетчера доступа к возможностям"),
    ("TrustedInstaller", "Установщик модулей Windows"),
    ("wmiApSrv", "Адаптер производительности WMI"),
    ("WaaSMedicSvc", "Служба Medic центра обновления Windows"),
    ("wlidsvc", "Помощник по входу в учетную запись Майкрософт"),
    ("NgcCtnrSvc", "Контейнер службы Microsoft Passport"),
    ("NgcSvc", "Служба Microsoft Passport"),
    ("BITS", "Фоновая интеллектуальная служба передачи (BITS)"),
    ("cbdhsvc", "Пользовательская служба буфера обмена (Clipboard)"),
    ("OneSyncSvc", "Служба синхронизации OneSync"),
    ("MMCSS", "Планировщик классов мультимедиа"),
    ("gupdate", "Служба Google Update"),
    ("gupdatem", "Служба Google Update (gupdatem)"),
    ("GoogleUpdater", "Сервисы Google Updater (все варианты, как при отключении через discovery)"),
    ("edgeupdate", "Служба обновления Microsoft Edge"),
    ("edgeupdatem", "Служба обновления Microsoft Edge (edgeupdatem)"),
    ("wuauserv", "Центр обновления Windows"),
    ("CDPSvc", "Служба платформы подключенных устройств"),
    ("DiagTrack", "Diagnostics Tracking / телеметрия"),
    ("ClickToRunSvc", "Служба Microsoft Office Click-to-Run"),
    ("msiserver", "Установщик Windows (manual)"),
    ("RemoteRegistry", "Удаленный реестр"),
    ("CDPUserSvc", "Служба платформы подключенных устройств (пользовательская)"),
    ("WpnUserService", "Служба push-уведомлений Windows (пользовательская)"),
    ("SysMain", "SysMain / Superfetch"),
    ("UsoSvc", "Служба оркестратора обновлений"),
    ("osrss", "Служба обеспечения обновлений Windows 10"),
    ("PcaSvc", "Служба помощника по совместимости программ"),
    ("StateRepository", "Служба репозитория состояний"),
    ("WSearch", "Служба поиска Windows"),
    ("TabletInputService", "Служба сенсорной клавиатуры"),
    ("WpnService", "Служба push-уведомлений Windows"),
    ("stisvc", "Служба загрузки изображений Windows (WIA)"),
    ("defragsvc", "Оптимизация дисков"),
    ("Fax", "Факс"),
    ("RasMan", "Диспетчер подключений удаленного доступа"),
    ("RemoteAccess", "Маршрутизация и удаленный доступ"),
    ("AppXSvc", "Служба развертывания AppX (AppXSVC)"),
    ("WdiSystemHost", "Узел системы диагностики"),
    ("WdiServiceHost", "Узел службы диагностики"),
    ("gpsvc", "Клиент групповой политики"),
    # Со скриншотов Zabbix (manual/disabled, не критичны для типового ПК/сервера)
    ("BDESVC", "Служба шифрования дисков BitLocker"),
    ("MSiSCSI", "Служба инициатора Microsoft iSCSI"),
    ("XblGameSave", "Сохранение игр на Xbox Live"),
    ("XblAuthManager", "Диспетчер проверки подлинности Xbox Live"),
    ("AxInstSV", "Установщик ActiveX (AxInstSV)"),
    ("MSDTC", "Координатор распределенных транзакций"),
    ("autotimesvc", "Время в сети мобильной связи"),
    ("WwanSvc", "Автонастройка WWAN"),
    ("ssh-agent", "OpenSSH Authentication Agent"),
    ("AssignedAccessManagerSvc", "Служба Assigned Access / киоск"),
    ("MixedRealityOpenXRSvc", "Windows Mixed Reality OpenXR Service"),
    ("aspnet_state", "ASP.NET State Service"),
    ("WPDBusEnum", "Служба перечислителя переносных устройств"),
    ("MicrosoftEdgeElevationService", "Microsoft Edge Elevation Service"),
    ("spectrum", "Служба восприятия Windows"),
    ("WpcMonSvc", "Родительский контроль"),
    ("MapsBroker", "Диспетчер скачанных карт"),
    ("ClipSVC", "Служба лицензий клиента (ClipSVC)"),
    ("WinHttpAutoProxySvc", "Служба автоматического обнаружения веб-прокси WinHTTP"),
    ("WerSvc", "Служба регистрации ошибок Windows"),
    ("Wcmsvc", "Диспетчер подключений Windows"),
    # Ещё со скриншотов (предварительная оценка, мобильная сеть, Lxp, App-V, SNMP, рабочие папки, SMS, готовность приложений)
    ("wisvc", "Служба предварительной оценки Windows"),
    ("Mobile Broadband HL Service", "Mobile Broadband HL Service"),
    ("LxpSvc", "Language Experience Service"),
    ("AppVClient", "Microsoft App-V Client"),
    ("SNMPTRAP", "Ловушка SNMP"),
    ("WorkfoldersSvc", "Рабочие папки"),
    ("SmsRouter", "Служба маршрутизатора SMS Microsoft Windows"),
    ("AppReadiness", "Готовность приложений"),
    # Топология, WMI, управление приложениями, хранилища, общий ПК, SERVIO, профиль, WLAN, ALG
    ("lltdsvc", "Тополог канального уровня (LLTD)"),
    ("WManSvc", "Служба управления Windows"),
    ("AppMgmt", "Управление приложениями"),
    ("smphost", "SMP дисковых пространств (Майкрософт)"),
    ("shpamsvc", "Shared PC Account Manager"),
    ("lk_orgcards", "SERVIO: Личный кабинет"),
    ("wlpcsvc", "Служба помощника по локальному профилю"),
    ("wpcsvc", "Служба помощника по локальному профилю (wpcsvc)"),
    ("WlanSvc", "Служба автонастройки WLAN"),
    ("ALG", "Служба шлюза уровня приложения"),
    ("SharedRealitySvc", "Служба пространственных данных"),
    ("SharedAccess", "Общий доступ к подключению к Интернету (ICS)"),
    ("KtmRm", "KtmRm для координатора распределенных транзакций"),
    ("AJRouter", "Служба маршрутизатора AllJoyn"),
    ("WinRM", "Служба удаленного управления Windows (WS-Management)"),
    # Ещё из панели проблем (manual, не критичны)
    ("SFMgtSvc", "Диспетчер платежей и NFC / защищённых элементов"),
    ("icsvc", "Служба Windows Mobile Hotspot"),
    ("wercplsupport", "Поддержка панели «Отчёты о проблемах»"),
    ("wercpisupport", "Поддержка панели управления «Отчеты о проблемах»"),
    ("HvHost", "Служба узла HV"),
    ("WFPHOSTSVC", "Служба узла поставщика шифрования Windows"),
    ("WebClient", "Веб-клиент"),
    ("GraphicsPerfSvc", "GraphicsPerfSvc"),
    ("SCPolicySvc", "Политика удаления смарт-карт"),
    ("ScDeviceEnum", "Служба перечисления устройств чтения смарт-карт"),
    # Ещё мусорные (manual/disabled): Xbox, пользовательские сессии, Bluetooth, телефония, RDP, хранилище, Hyper-V, офис, 2GIS, Adobe и др.
    ("XboxGipSvc", "Xbox Accessory Management Service"),
    ("XboxNetApiSvc", "Сетевая служба Xbox Live"),
    ("bthserv", "Служба поддержки Bluetooth"),
    ("NcaSvc", "Помощник по подключению к сети"),
    ("TapiSrv", "Телефония"),
    ("TermService", "Службы удаленных рабочих столов"),
    ("TieringEngineService", "Управление уровнями хранилища"),
    ("cloudidsvc", "Служба идентификации облачных удостоверений (Майкрософт)"),
    ("COMSysApp", "Системное приложение COM+"),
    ("Netlogon", "Сетевой вход в систему"),
    ("TroubleshootingSvc", "Рекомендованная служба устранения неполадок"),
    ("tzautoupdate", "Автоматическое обновление часового пояса"),
    ("UevAgentService", "Служба виртуализации взаимодействия с пользователем"),
    ("GoogleChromeElevationService", "Google Chrome Elevation Service"),
    ("DevQueryBroker", "Брокер фонового обнаружения DevQuery"),
    ("diagnosticshub.standardcollector.service", "Стандартная служба сборщика центра диагностики Microsoft"),
    ("diagsvc", "Diagnostic Execution Service"),
    ("icssvc", "Служба Windows Mobile Hotspot (icssvc)"),
    ("SEMgrSvc", "Диспетчер платежей и NFC/защищенных элементов"),
    ("NvStreamSvc", "NVIDIA Streamer Service"),
    ("Office Source Engine", "Office Source Engine (не «ose» — иначе совпадение с PFSense, OPNsense)"),
    ("uhssvc", "Microsoft Update Health Service"),
    ("WEPHOSTSVC", "Служба узла поставщика шифрования Windows (WEPHOSTSVC)"),
    ("workfolderssvc", "Рабочие папки (workfolderssvc)"),
    ("vmictimesync", "Служба синхронизации времени Hyper-V"),
    ("PNRPAutoReg", "Служба публикации имен компьютеров PNRP"),
    ("PNRPsvc", "Протокол PNRP"),
    ("vmicvmsession", "Служба Hyper-V PowerShell Direct"),
    ("vmicvss", "Служба запросов на теневое копирование томов Hyper-V"),
    ("Теневое копирование тома", "VSS — теневое копирование тома Windows (не «VSS» — иначе совпадение с Veeam VSS)"),
    ("embeddedmode", "Встроенный режим"),
    ("EntAppSvc", "Служба управления корпоративными приложениями"),
    ("PrintNotify", "Расширения и уведомления для принтеров"),
    ("PushToInstall", "Служба PushToInstall Windows"),
    ("w3logsvc", "Служба ведения журналов W3C"),
    ("fhsvc", "Служба истории файлов"),
    ("RasAuto", "Диспетчер автоматических подключений удаленного доступа"),
    ("RetailDemo", "Служба демонстрации магазина"),
    ("WalletService", "Служба кошелька"),
    ("WarpJITSvc", "WarpJITSvc"),
    ("FontCache3.0.0.0", "Кэш шрифтов Windows Presentation Foundation"),
    ("FrameServer", "Сервер кадров камеры Windows"),
    ("GameInputSvc", "Game Input Service"),
    ("rpcapd", "Remote Packet Capture Protocol"),
    ("RpcLocator", "Локатор удаленного вызова процедуров (RPC)"),
    ("wbengine", "Служба модуля архивации на уровне блоков"),
    ("Intel(R) Capability Licensing Service TCP IP Interface", "Intel Capability Licensing Service TCP IP Interface"),
    ("IpxlatCfgSvc", "Служба настройки преобразования IP-адресов"),
    ("Advanced Threat Protection", "Служба Advanced Threat Protection в Защитнике (не «Sense» — иначе совпадение с batterySense и др.)"),
    ("SensorDataService", "Служба данных датчиков"),
    ("SensorService", "Служба датчиков"),
    ("WFDSConMgrSvc", "Служба диспетчера подключений Wi-Fi Direct"),
    ("WiaRpc", "События получения неподвижных изображений"),
    ("2GISUpdateService", "2GIS UpdateService"),
    ("AdobeARMservice", "Adobe Acrobat Update Service"),
    ("pla", "Журналы и оповещения производительности (Performance Logs and Alerts)"),
    # Пользовательские службы с суффиксом _5cde6 (и аналоги) — не мониторить по имени шаблона
    ("AarSvc_5cde6", "AarSvc (пользовательская сессия)"),
    ("BcastDVRUserService_5cde6", "BcastDVRUserService (пользовательская сессия)"),
    ("BluetoothUserService_5cde6", "BluetoothUserService (пользовательская сессия)"),
    ("CaptureService_5cde6", "CaptureService (пользовательская сессия)"),
    ("DeviceAssociationBrokerSvc_5cde6", "DeviceAssociationBrokerSvc (пользовательская сессия)"),
    ("DevicePickerUserSvc_5cde6", "DevicePickerUserSvc (пользовательская сессия)"),
    ("DevicesFlowUserSvc_5cde6", "DevicesFlowUserSvc (пользовательская сессия)"),
]

# Подсказка по формату для ручного ввода (как в описании триггера Zabbix)
MANUAL_INPUT_HINT = (
    "Подстрока из описания триггера (имя службы или текст для поиска). "
    "Несколько: с новой строки или через запятую; названия с пробелами — в кавычках.\n"
    "Примеры: BITS, sppsvc | одна строка: BITS, sppsvc, \"Trusted Installer\" | столбиком — по одному на строку."
)


def parse_manual_trigger_input(text: str) -> list:
    """Разобрать ручной ввод: несколько триггеров через новую строку или запятую; в кавычках — одно значение с пробелами. Возвращает список непустых строк."""
    if not text or not text.strip():
        return []
    out = []
    # Разбить по переводам строк и запятым
    for part in re.split(r"[\n,]+", text):
        s = part.strip()
        if not s:
            continue
        if (s.startswith('"') and s.endswith('"') and len(s) >= 2) or (s.startswith("'") and s.endswith("'") and len(s) >= 2):
            s = s[1:-1].replace('""', '"').replace("''", "'")
        out.append(s)
    return out


def api_request(base_url: str, method: str, params: dict, auth_token: str = None) -> dict:
    """Выполнить запрос к Zabbix API. base_url — без пути api_jsonrpc.php."""
    url = urljoin(base_url.rstrip("/") + "/", "api_jsonrpc.php")
    payload = {"jsonrpc": "2.0", "method": method, "params": params, "id": 1}
    if auth_token:
        payload["auth"] = auth_token
    data = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(
        url,
        data=data,
        headers={"Content-Type": "application/json-rpc"},
        method="POST",
    )
    ctx = ssl.create_default_context()
    ctx.check_hostname = False
    ctx.verify_mode = ssl.CERT_NONE
    try:
        with urllib.request.urlopen(req, timeout=30, context=ctx) as resp:
            out = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        body = e.read().decode("utf-8", errors="replace")
        try:
            out = json.loads(body)
        except Exception:
            out = {"error": {"message": f"HTTP {e.code}: {body[:200]}"}}
    except urllib.error.URLError as e:
        out = {"error": {"message": str(e.reason)}}
    except Exception as e:
        out = {"error": {"message": str(e)}}
    return out


def api_login(base_url: str, user: str, password: str) -> str:
    """Получить токен по логину и паролю."""
    r = api_request(base_url, "user.login", {"username": user, "password": password})
    if "result" in r:
        return r["result"]
    return None


def check_connection(base_url: str, auth_token: str = None):
    """Проверить доступность Zabbix и (при наличии токена) валидность авторизации. Возвращает (success: bool, message: str)."""
    if not base_url or not base_url.strip():
        return False, "Укажите URL сервера Zabbix."
    # Проверка доступности API (apiinfo.version не требует токена)
    r = api_request(base_url, "apiinfo.version", {})
    if "error" in r:
        msg = r["error"].get("data", r["error"].get("message", "Не удалось подключиться"))
        return False, f"Сервер недоступен: {msg}"
    version = r.get("result", "").strip() or "?"
    if not auth_token or not auth_token.strip():
        return True, f"Сервер доступен (Zabbix {version}). Токен не указан — укажите токен для работы с триггерами."
    # Проверка токена: запрос с авторизацией
    r = api_request(base_url, "user.get", {"output": ["alias"], "limit": 1}, auth_token=auth_token.strip())
    if "error" in r:
        msg = r["error"].get("data", r["error"].get("message", "Неверный токен или нет прав"))
        return False, f"Ошибка авторизации: {msg}"
    return True, f"Подключено. Zabbix {version}, токен действителен."


def template_list_all(base_url: str, auth: str, search_name: str = None):
    """Список шаблонов. search_name — опциональная подстрока в имени. Возвращает (list of {templateid, name}, error_message)."""
    params = {
        "output": ["templateid", "name"],
        "sortfield": "name",
        "limit": 5000,
    }
    if search_name and search_name.strip():
        params["search"] = {"name": search_name.strip()}
        params["searchByAny"] = True
    r = api_request(base_url, "template.get", params, auth_token=auth)
    if "error" in r:
        msg = r["error"].get("data", r["error"].get("message", "Unknown API error"))
        return [], str(msg)
    return r.get("result", []), None


def trigger_get_by_description(base_url: str, auth: str, search_text: str, with_status: bool = False, templateids: list = None, hostids: list = None):
    """Найти триггеры по подстроке в description. templateids — триггеры шаблона; hostids — триггеры на хостах (для LLD лучше hostids от хостов с шаблоном). Возвращает (list, error_message)."""
    output = ["triggerid", "description"]
    if with_status:
        output.append("status")
    params = {
        "search": {"description": search_text},
        "output": output,
        "limit": 10000,
    }
    if hostids:
        params["hostids"] = hostids
    elif templateids:
        params["templateids"] = templateids
    r = api_request(base_url, "trigger.get", params, auth_token=auth)
    if "error" in r:
        msg = r["error"].get("data", r["error"].get("message", "Unknown API error"))
        return [], str(msg)
    return r.get("result", []), None


def trigger_get_disabled(base_url: str, auth: str, templateids: list = None):
    """Получить все отключённые триггеры. templateids — опционально: только из этих шаблонов. Возвращает (list of {triggerid, description}, error_message)."""
    params = {
        "output": ["triggerid", "description"],
        "filter": {"status": "1"},
        "limit": 10000,
    }
    if templateids:
        params["templateids"] = templateids
    r = api_request(base_url, "trigger.get", params, auth_token=auth)
    if "error" in r:
        msg = r["error"].get("data", r["error"].get("message", "Unknown API error"))
        return [], str(msg)
    return r.get("result", []), None


def trigger_get_all_by_template(base_url: str, auth: str, templateid: str):
    """Все триггеры выбранного шаблона (для подсказки в списке). Возвращает (list of {triggerid, description}, error_message)."""
    r = api_request(
        base_url,
        "trigger.get",
        {
            "output": ["triggerid", "description"],
            "templateids": [templateid],
            "limit": 10000,
        },
        auth_token=auth,
    )
    if "error" in r:
        msg = r["error"].get("data", r["error"].get("message", "Unknown API error"))
        return [], str(msg)
    return r.get("result", []), None


def trigger_update_status(base_url: str, auth: str, trigger_id: str, disabled: bool) -> bool:
    """Включить (disabled=False) или отключить (disabled=True) триггер. status: 0=enabled, 1=disabled."""
    r = api_request(
        base_url,
        "trigger.update",
        {"triggerid": trigger_id, "status": 1 if disabled else 0},
        auth_token=auth,
    )
    return "error" not in r


def problem_get_by_triggerids(base_url: str, auth: str, trigger_ids: list):
    """Получить открытые проблемы по списку triggerid. Возвращает (list of eventid, error_message). Явный limit — иначе API возвращает по умолчанию мало записей и часть проблем не закрывается."""
    if not trigger_ids:
        return [], None
    r = api_request(
        base_url,
        "problem.get",
        {
            "objectids": trigger_ids,
            "output": ["eventid"],
            "limit": 10000,
        },
        auth_token=auth,
    )
    if "error" in r:
        msg = r["error"].get("data", r["error"].get("message", "Unknown API error"))
        return [], str(msg)
    events = r.get("result", [])
    return [e.get("eventid") for e in events if e.get("eventid")], None


def event_acknowledge_close(base_url: str, auth: str, event_ids: list, message: str = None):
    """Закрыть проблемы (отметить как решённые). action=1 — close problem. Батчами по 500, чтобы не упираться в лимиты API. Возвращает (ok, error_message)."""
    if not event_ids:
        return True, None
    batch_size = 500
    for i in range(0, len(event_ids), batch_size):
        batch = event_ids[i : i + batch_size]
        params = {"eventids": batch, "action": 1}
        if message:
            params["message"] = message
            params["action"] = 5  # 1=close + 4=add message
        r = api_request(base_url, "event.acknowledge", params, auth_token=auth)
        if "error" in r:
            msg = r["error"].get("data", r["error"].get("message", "Unknown API error"))
            return False, str(msg)
    return True, None


def problem_get_all(base_url: str, auth: str, limit: int = 500):
    """Получить текущие открытые проблемы. Возвращает (list of {eventid, objectid, name}, error_message)."""
    r = api_request(
        base_url,
        "problem.get",
        {
            "output": ["eventid", "objectid", "name", "clock"],
            "limit": limit,
        },
        auth_token=auth,
    )
    if "error" in r:
        msg = r["error"].get("data", r["error"].get("message", "Unknown API error"))
        return [], str(msg)
    return r.get("result", []), None


def problem_get_recent(base_url: str, auth: str, limit: int = 100):
    """Получить недавние проблемы (ограниченный список, как в веб-интерфейсе Zabbix). Возвращает (list, error_message)."""
    r = api_request(
        base_url,
        "problem.get",
        {
            "output": ["eventid", "objectid", "name", "clock"],
            "limit": limit,
        },
        auth_token=auth,
    )
    if "error" in r:
        msg = r["error"].get("data", r["error"].get("message", "Unknown API error"))
        return [], str(msg)
    return r.get("result", []), None


# --- Исключение мусорных служб из discovery (как для Google Updater) ---
WINDOWS_TEMPLATE_NAME = "Windows by Zabbix agent"
SERVICE_DISCOVERY_KEY = "service.discovery"
# В фильтре LLD: operator 9 = "not matches" (regex). Ограничение Zabbix: поле value до 255 символов.
LLD_OPERATOR_NOT_MATCHES = 9
LLD_VALUE_MAX_LEN = 255


def _build_junk_services_regex_chunks(custom_triggers: list):
    """Собрать список regex-фрагментов для фильтра LLD (каждый ≤255 символов). Каждый фрагмент — имя1|имя2|... (экранировано)."""
    parts = [re.escape(s[0]) for s in KNOWN_JUNK_SERVICES]
    for c in (custom_triggers or []):
        if c and str(c).strip():
            parts.append(re.escape(str(c).strip()))
    if not parts:
        return []
    chunks = []
    current = []
    current_len = 0
    for p in parts:
        need = len(p) + (1 if current else 0)
        if current and current_len + need > LLD_VALUE_MAX_LEN:
            chunks.append("|".join(current))
            current = [p]
            current_len = len(p)
        else:
            current.append(p)
            current_len += need
    if current:
        chunks.append("|".join(current))
    return chunks


def template_get_by_name(base_url: str, auth: str, name: str):
    """Найти шаблон по имени. Возвращает (templateid или None, error_message)."""
    r = api_request(
        base_url,
        "template.get",
        {
            "output": ["templateid", "name"],
            "search": {"name": name},
            "searchByAny": True,
        },
        auth_token=auth,
    )
    if "error" in r:
        return None, r["error"].get("data", r["error"].get("message", "Unknown API error"))
    templates = r.get("result", [])
    if not templates:
        return None, f"Шаблон «{name}» не найден."
    return templates[0].get("templateid"), None


def host_get_by_template(base_url: str, auth: str, templateid: str):
    """Получить hostid всех хостов, к которым привязан шаблон. Триггеры служб (LLD) лежат на хостах — для «Обновить статусы» по шаблону ищем по хостам."""
    r = api_request(
        base_url,
        "host.get",
        {
            "output": ["hostid"],
            "templateids": [templateid],
            "limit": 10000,
        },
        auth_token=auth,
    )
    if "error" in r:
        return [], r["error"].get("data", r["error"].get("message", "Unknown API error"))
    return [h["hostid"] for h in r.get("result", [])], None


def discoveryrule_get_service_discovery(base_url: str, auth: str, templateid: str):
    """Найти правило discovery «Windows services discovery» (service.discovery) в шаблоне. Возвращает (itemid или None, error)."""
    r = api_request(
        base_url,
        "discoveryrule.get",
        {
            "output": ["itemid", "name", "key_"],
            "templateids": [templateid],
            "filter": {"key_": SERVICE_DISCOVERY_KEY},
        },
        auth_token=auth,
    )
    if "error" in r:
        return None, r["error"].get("data", r["error"].get("message", "Unknown API error"))
    rules = r.get("result", [])
    if not rules:
        return None, f"В шаблоне не найдено правило с key_={SERVICE_DISCOVERY_KEY}."
    return rules[0].get("itemid"), None


def discoveryrule_get_status(base_url: str, auth: str, itemid: str):
    """Статус правила discovery: 0=включено, 1=выключено. Возвращает («вкл»|«выкл», error_message)."""
    r = api_request(
        base_url,
        "discoveryrule.get",
        {"itemids": [itemid], "output": ["status"]},
        auth_token=auth,
    )
    if "error" in r:
        return None, r["error"].get("data", r["error"].get("message", "Unknown API error"))
    rules = r.get("result", [])
    if not rules:
        return None, "Правило не найдено."
    return "выкл" if str(rules[0].get("status", "0")) == "1" else "вкл", None


def discoveryrule_get_by_template(base_url: str, auth: str, templateid: str):
    """Все правила LLD в шаблоне (любой шаблон). Возвращает (list of {name, status}, error_message). status: 0=вкл, 1=выкл."""
    r = api_request(
        base_url,
        "discoveryrule.get",
        {
            "output": ["name", "status"],
            "templateids": [templateid],
            "limit": 1000,
        },
        auth_token=auth,
    )
    if "error" in r:
        return [], r["error"].get("data", r["error"].get("message", "Unknown API error"))
    return r.get("result", []), None


def discoveryrule_set_filter(base_url: str, auth: str, itemid: str, regex_chunks: list):
    """Установить фильтр LLD: не обнаруживать службы, имя которых совпадает с любым из regex (несколько условий по 255 симв.). Возвращает (ok, error_message)."""
    if not regex_chunks:
        return False, "Список regex для исключения пуст."
    conditions = []
    for chunk in regex_chunks:
        v = (chunk or "").strip()
        if not v:
            continue
        if len(v) > LLD_VALUE_MAX_LEN:
            return False, f"Фрагмент regex длиннее {LLD_VALUE_MAX_LEN} символов: {len(v)}."
        conditions.append({
            "macro": "{#SERVICE.NAME}",
            "value": v,
            "operator": LLD_OPERATOR_NOT_MATCHES,
        })
    if not conditions:
        return False, "Нет условий для фильтра."
    r = api_request(
        base_url,
        "discoveryrule.update",
        {
            "itemid": itemid,
            "filter": {
                "evaltype": 0,
                "conditions": conditions,
            },
        },
        auth_token=auth,
    )
    if "error" in r:
        msg = r["error"].get("data", r["error"].get("message", "Unknown API error"))
        return False, str(msg)
    return True, None


def lld_exclude_junk_services(base_url: str, auth: str, custom_triggers: list):
    """Исключить мусорные службы из discovery в шаблоне Windows by Zabbix agent. Возвращает (ok, message)."""
    templateid, err = template_get_by_name(base_url, auth, WINDOWS_TEMPLATE_NAME)
    if err:
        return False, err
    itemid, err = discoveryrule_get_service_discovery(base_url, auth, templateid)
    if err:
        return False, err
    chunks = _build_junk_services_regex_chunks(custom_triggers)
    if not chunks:
        return False, "Список мусорных служб пуст."
    ok, err = discoveryrule_set_filter(base_url, auth, itemid, chunks)
    if not ok:
        return False, err
    return True, (
        f"В шаблоне «{WINDOWS_TEMPLATE_NAME}» для правила «Windows services discovery» установлен фильтр: "
        f"{len(chunks)} услови(й/я) (не обнаруживать мусорные службы). "
        "Новые хосты и перезапуск discovery больше не будут создавать триггеры по этим службам."
    )


class ZabbixJunkTriggersApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Zabbix — отключение мусорных триггеров  " + APP_VERSION)
        self.root.minsize(700, 520)
        self.root.geometry("820x640")

        cfg = load_config()
        # URL по умолчанию пустой; при закрытии сохраняем введённый адрес — при следующем запуске он подставится
        self.base_url = tk.StringVar(value=cfg.get("base_url") or "")
        self.port_override = tk.StringVar(value=cfg.get("port_override") or "")
        token_plain = _token_decrypt(cfg.get("token_encrypted") or "")
        self.auth_token = tk.StringVar(value=token_plain)
        self.custom_triggers = list(cfg.get("custom_triggers") or [])
        self.log_lines = []
        self.trigger_status_map = {}  # key -> "выкл" | "вкл" | "частично" | "—" (для отображения в списке)
        # Ограничение по шаблону: только триггеры из выбранного шаблона
        self.template_filter_var = tk.BooleanVar(value=bool(cfg.get("template_filter", False)))
        self.template_id_var = tk.StringVar(value=(cfg.get("template_id") or "").strip())
        self.template_name_var = tk.StringVar(value=(cfg.get("template_name") or "").strip())
        self.templates_list = []  # список из API: [{"templateid": "...", "name": "..."}, ...]
        self.template_extra_triggers = []  # дополнительные триггеры из выбранного шаблона (подсказка)

        self._build_ui()
        self._refresh_known_listbox()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        if token_plain:
            self._log("Токен загружен из настроек.")
        if self.custom_triggers:
            self._log(f"Загружено пользовательских триггеров: {len(self.custom_triggers)}.")
        # Если при запуске уже есть сохранённые URL и токен — сразу проверить подключение, чтобы было видно, работает ли связь
        if (cfg.get("base_url") or "").strip() and token_plain:
            self.root.after(400, self._check_connection)
        if self.template_id_var.get():
            self.root.after(600, self._update_discovery_status_async)

    def _log(self, msg: str):
        self.log_lines.append(msg)
        self.log_widget.insert(tk.END, msg + "\n")
        self.log_widget.see(tk.END)

    def _log_show_menu(self, event):
        self._log_menu.tk_popup(event.x_root, event.y_root)

    def _log_copy(self):
        try:
            sel = self.log_widget.get(tk.SEL_FIRST, tk.SEL_LAST)
        except tk.TclError:
            sel = self.log_widget.get("1.0", tk.END)
        if sel:
            self.root.clipboard_clear()
            self.root.clipboard_append(sel)

    def _log_select_all(self):
        self.log_widget.tag_add(tk.SEL, "1.0", tk.END)
        self.log_widget.mark_set(tk.INSERT, "1.0")
        self.log_widget.see(tk.INSERT)

    def _log_maybe_copy(self, event):
        # Ctrl+C: учитываем латинскую "c" и русскую "с" (одна и та же клавиша при смене раскладки)
        if (event.state & 0x4) and event.keysym and event.keysym.lower() in ("c", "с"):
            self._log_copy()
            return "break"

    def _build_ui(self):
        main = ttk.Frame(self.root, padding=8)
        main.pack(fill=tk.BOTH, expand=True)
        paned = ttk.PanedWindow(main, orient=tk.VERTICAL)
        paned.pack(fill=tk.BOTH, expand=True)
        # Верхняя часть с общей прокруткой
        canvas_container = ttk.Frame(paned)
        canvas = tk.Canvas(canvas_container, highlightthickness=0)
        scrollbar = ttk.Scrollbar(canvas_container)
        content_frame = ttk.Frame(canvas)
        self._canvas_window = canvas.create_window((0, 0), window=content_frame, anchor="nw")

        def _on_frame_configure(e):
            canvas.configure(scrollregion=canvas.bbox("all"))

        def _on_canvas_configure(e):
            canvas.itemconfig(self._canvas_window, width=e.width)

        def _on_mousewheel(event):
            if event.num == 5 or (hasattr(event, "delta") and event.delta < 0):
                canvas.yview_scroll(1, "units")
            elif event.num == 4 or (hasattr(event, "delta") and event.delta > 0):
                canvas.yview_scroll(-1, "units")

        content_frame.bind("<Configure>", _on_frame_configure)
        canvas.bind("<Configure>", _on_canvas_configure)

        def _scroll_canvas(event):
            if hasattr(event, "delta"):
                canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            else:
                _on_mousewheel(event)

        canvas.bind("<MouseWheel>", _scroll_canvas)
        canvas.bind("<Button-4>", _on_mousewheel)
        canvas.bind("<Button-5>", _on_mousewheel)
        content_frame.bind("<MouseWheel>", _scroll_canvas)
        content_frame.bind("<Button-4>", _on_mousewheel)
        content_frame.bind("<Button-5>", _on_mousewheel)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        canvas.config(yscrollcommand=scrollbar.set)
        scrollbar.config(command=canvas.yview)

        # --- Подключение ---
        conn = ttk.LabelFrame(content_frame, text="Подключение к Zabbix", padding=3)
        conn.pack(fill=tk.X, pady=(0, 3))

        ttk.Label(conn, text="URL сервера (сохраняется при закрытии):").grid(row=0, column=0, sticky=tk.W, pady=1)
        ttk.Entry(conn, textvariable=self.base_url, width=50).grid(row=0, column=1, sticky=tk.EW, padx=5, pady=1)
        ttk.Label(conn, text="Порт (пусто = 80/443):").grid(row=1, column=0, sticky=tk.W, pady=1)
        ttk.Entry(conn, textvariable=self.port_override, width=10).grid(row=1, column=1, sticky=tk.W, padx=5, pady=1)
        conn.columnconfigure(1, weight=1)

        # --- Токен / логин ---
        auth_f = ttk.LabelFrame(content_frame, text="Авторизация", padding=3)
        auth_f.pack(fill=tk.X, pady=(0, 3))

        ttk.Label(auth_f, text="Токен API (если есть):").grid(row=0, column=0, sticky=tk.W, pady=2)
        ttk.Entry(auth_f, textvariable=self.auth_token, width=50, show="*").grid(row=0, column=1, sticky=tk.EW, padx=5, pady=2)
        ttk.Button(auth_f, text="Получить токен по логину и паролю", command=self._do_login).grid(row=1, column=1, sticky=tk.W, padx=5, pady=1)
        ttk.Button(auth_f, text="Проверить подключение", command=self._check_connection).grid(row=2, column=1, sticky=tk.W, padx=5, pady=2)
        self.connection_status_var = tk.StringVar(value="Статус: не проверено")
        status_row = ttk.Frame(auth_f)
        status_row.grid(row=3, column=0, columnspan=2, sticky=tk.W, padx=5, pady=1)
        self.connection_status_label = tk.Label(status_row, textvariable=self.connection_status_var, fg="#555")
        self.connection_status_label.pack(side=tk.LEFT)
        auth_f.columnconfigure(1, weight=1)

        # --- Ограничить поиск шаблоном ---
        tpl_f = ttk.LabelFrame(content_frame, text="Ограничить поиск шаблоном", padding=3)
        tpl_f.pack(fill=tk.X, pady=(0, 3))
        ttk.Checkbutton(
            tpl_f,
            text="Только триггеры выбранного шаблона (не трогать сетевые и др.)",
            variable=self.template_filter_var,
            command=self._on_template_filter_toggled,
        ).pack(anchor=tk.W)
        tpl_row = ttk.Frame(tpl_f)
        tpl_row.pack(fill=tk.X, pady=2)
        self.template_combo = ttk.Combobox(tpl_row, width=50, state="readonly")
        self.template_combo.pack(side=tk.LEFT, padx=(0, 5))
        self.template_combo.bind("<<ComboboxSelected>>", self._on_template_selected)
        if self.template_name_var.get():
            self.template_combo.set(self.template_name_var.get())
        ttk.Button(tpl_row, text="Загрузить список шаблонов", command=self._load_templates).pack(side=tk.LEFT, padx=2)
        ttk.Button(tpl_row, text="Обновить статусы (выкл/вкл)", command=self._refresh_trigger_statuses).pack(side=tk.LEFT, padx=2)
        ttk.Label(tpl_f, text="При включении: «Отключить ВСЕ» и поиск только по этому шаблону.", foreground="gray", font=("", 9)).pack(anchor=tk.W)
        self.discovery_status_var = tk.StringVar(value="LLD в шаблоне: —")
        ttk.Label(tpl_f, textvariable=self.discovery_status_var, foreground="#555", font=("", 9)).pack(anchor=tk.W)
        ttk.Label(tpl_f, text="LLD: вкл/выкл — все правила включены/выключены; частично — часть вкл; нет правил — в шаблоне нет LLD.", wraplength=650, foreground="#888", font=("", 8)).pack(anchor=tk.W)

        # --- Известные триггеры ---
        known_f = ttk.LabelFrame(content_frame, text="Известные мусорные триггеры (выберите и нажмите действие)", padding=3)
        known_f.pack(fill=tk.BOTH, expand=True, pady=(0, 3))
        ttk.Label(known_f, text="Отключение выбранных триггеров → уведомления перестают приходить. Новое: скопируйте имя службы в «Ручной ввод» → «Найти и отключить». Чтобы не создавались заново: «Исключить из discovery».", wraplength=680, justify=tk.LEFT, font=("", 9)).pack(anchor=tk.W, pady=(0, 2))
        ttk.Label(known_f, text="Статусы: [вкл]/[выкл]/[частично] — по «Обновить статусы»; [—] — не найдено или не обновлено.", wraplength=680, foreground="#555", font=("", 9)).pack(anchor=tk.W, pady=(0, 1))

        list_frame = ttk.Frame(known_f)
        list_frame.pack(fill=tk.BOTH, expand=True)
        list_scrollbar = ttk.Scrollbar(list_frame)
        list_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.known_listbox = tk.Listbox(list_frame, selectmode=tk.EXTENDED, height=8, yscrollcommand=list_scrollbar.set)
        self.known_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        list_scrollbar.config(command=self.known_listbox.yview)

        btn_row1 = ttk.Frame(known_f)
        btn_row1.pack(fill=tk.X, pady=2)
        ttk.Button(btn_row1, text="Отключить выбранные", command=self._disable_selected).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_row1, text="Включить выбранные", command=self._enable_selected).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_row1, text="Выбрать все", command=self._select_all_known).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_row1, text="Инвертировать выбор", command=self._invert_selection_known).pack(side=tk.LEFT, padx=2)
        btn_row2 = ttk.Frame(known_f)
        btn_row2.pack(fill=tk.X, pady=2)
        ttk.Button(btn_row2, text="Отключить ВСЕ из списка", command=self._disable_all_known).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_row2, text="Проблемы (как в браузере)", command=self._show_problems_like_browser).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_row2, text="Все текущие проблемы (до 500)", command=self._show_current_problems).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_row2, text="Отключённые, не из списка мусорных", command=self._show_disabled_not_in_list).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_row2, text="Исключить из discovery", command=self._lld_exclude_junk).pack(side=tk.LEFT, padx=2)

        # --- Ручной ввод (несколько: столбиком или через запятую, в кавычках — с пробелами) ---
        manual_f = ttk.LabelFrame(content_frame, text="Ручной ввод триггеров", padding=3)
        manual_f.pack(fill=tk.X, pady=(0, 3))

        ttk.Label(manual_f, text=MANUAL_INPUT_HINT, justify=tk.LEFT, font=("", 9), wraplength=680).pack(anchor=tk.W)
        manual_inner = ttk.Frame(manual_f)
        manual_inner.pack(fill=tk.X, pady=2)
        self.manual_text = tk.Text(manual_inner, height=2, width=50, wrap=tk.WORD)
        self.manual_text.pack(side=tk.LEFT, padx=(0, 5))
        btn_frame = ttk.Frame(manual_inner)
        btn_frame.pack(side=tk.LEFT)
        ttk.Button(btn_frame, text="Найти и отключить", command=self._disable_manual).pack(anchor=tk.W, pady=1)
        ttk.Button(btn_frame, text="Найти и включить", command=self._enable_manual).pack(anchor=tk.W, pady=1)
        ttk.Label(btn_frame, text="(несколько — с новой строки\nили через запятую)", foreground="gray", font=("", 8)).pack(anchor=tk.W)

        # --- Верхняя часть с прокруткой + лог (разделитель можно тянуть) ---
        paned.add(canvas_container, weight=4)
        log_f = ttk.LabelFrame(paned, text="Лог сообщений  —  ↕ тяните разделитель вверх/вниз, чтобы изменить высоту", padding=3)
        paned.add(log_f, weight=1)
        ttk.Label(log_f, text="↕ Тяните разделитель выше, чтобы увеличить область лога.", foreground="#666", font=("", 9)).pack(anchor=tk.W)
        self.log_widget = scrolledtext.ScrolledText(log_f, height=5, wrap=tk.WORD, state=tk.NORMAL)
        self.log_widget.pack(fill=tk.BOTH, expand=True)
        # Контекстное меню и Ctrl+C — копирование при любой раскладке
        self._log_menu = tk.Menu(self.log_widget, tearoff=0)
        self._log_menu.add_command(label="Копировать", command=self._log_copy)
        self._log_menu.add_command(label="Выделить всё", command=self._log_select_all)
        self.log_widget.bind("<Button-3>", self._log_show_menu)
        self.log_widget.bind("<Control-KeyPress>", self._log_maybe_copy)

        self._log("Запуск. Заполните URL и токен (или получите токен по логину/паролю). Настройки сохраняются в папке запуска.")
        self._log("История: CSV (для Excel) и цветной HTML — в файлах zabbix_junk_tool_history.csv и .html.")
        self._log("Чтобы выключить уведомления на всех хостах разом: нажмите «Отключить ВСЕ из списка (все хосты)».")
        self._log("Чтобы триггеры не создавались заново: «Исключить из discovery». Если уведомления уже сыпятся: «Отключить ВСЕ из списка» + «Исключить из discovery».")

    def _get_ordered_keys(self):
        """Список (key, подпись для списка) в порядке отображения: сначала известные, потом пользовательские."""
        out = []
        for key, desc in KNOWN_JUNK_SERVICES:
            out.append((key, desc))
        for key in self.custom_triggers:
            if key and str(key).strip():
                out.append((key.strip(), "(пользовательский)"))
        for key in self.template_extra_triggers:
            if key and str(key).strip():
                out.append((key.strip(), "(из выбранного шаблона)"))
        return out

    def _refresh_known_listbox(self, status_map: dict = None):
        """Заполнить список известных + пользовательских триггеров. status_map: key -> «выкл»|«вкл»|«частично»|«—» — показывать справа."""
        self.known_listbox.delete(0, tk.END)
        status_map = status_map or self.trigger_status_map
        for key, desc in self._get_ordered_keys():
            line = f"{key} — {desc}"
            if status_map.get(key):
                line += f"  [{status_map[key]}]"
            self.known_listbox.insert(tk.END, line)

    def _apply_status_map(self, status_map: dict, log_done: bool = False):
        """Применить полученные статусы к списку (вызвать из главного потока)."""
        self.trigger_status_map.update(status_map)
        self._refresh_known_listbox()
        if log_done:
            self._log("Статусы триггеров обновлены.")

    def _refresh_trigger_statuses(self, keys_subset: list = None):
        """Обновить отображение статусов (выкл/вкл) у триггеров. keys_subset=None — обновить все, иначе только перечисленные ключи. Работает в фоне."""
        base = self._get_base_url()
        token = self._get_token()
        if not base or not token:
            return
        ordered = self._get_ordered_keys()
        if keys_subset is not None:
            keys_to_fetch = [k for k, _ in ordered if k in set(keys_subset)]
        else:
            keys_to_fetch = [k for k, _ in ordered]
        if not keys_to_fetch:
            return

        is_full = keys_subset is None
        templateids = self._get_templateids()
        hostids = []
        if templateids:
            hostids, _ = host_get_by_template(base, token, templateids[0])
            if not hostids:
                self.root.after(0, lambda: self._log("По выбранному шаблону нет привязанных хостов — статусы по всем триггерам."))

        def work():
            result = {}
            for key in keys_to_fetch:
                triggers, err = trigger_get_by_description(
                    base, token, key, with_status=True,
                    hostids=hostids if hostids else None,
                    templateids=None,
                )
                if err:
                    result[key] = "?"
                    continue
                if not triggers:
                    result[key] = "—"
                    continue
                statuses = [str(t.get("status", "")) for t in triggers]
                if all(s == "1" for s in statuses):
                    result[key] = "выкл"
                elif all(s == "0" for s in statuses):
                    result[key] = "вкл"
                else:
                    result[key] = "частично"
            self.root.after(0, lambda: self._apply_status_map(result, is_full))

        if is_full:
            self._log("Обновление статусов триггеров (выкл/вкл)...")
        threading.Thread(target=work, daemon=True).start()

    def _save_config(self):
        """Сохранить URL, порт, токен (шифровано), пользовательские триггеры и настройки шаблона."""
        save_config(
            self.base_url.get().strip(),
            self.port_override.get().strip(),
            self.auth_token.get().strip(),
            self.custom_triggers,
            self.template_filter_var.get(),
            self.template_id_var.get().strip(),
            self.template_name_var.get().strip(),
        )

    def _get_base_url(self) -> str:
        url = self.base_url.get().strip()
        port = self.port_override.get().strip()
        if not url:
            return ""
        if port:
            parsed = urlparse(url)
            # подставить порт
            netloc = f"{parsed.hostname}:{port}" if parsed.hostname else parsed.netloc
            url = f"{parsed.scheme}://{netloc}{parsed.path or '/'}".rstrip("/")
        return url.rstrip("/")

    def _get_token(self) -> str:
        t = self.auth_token.get().strip()
        if t:
            return t
        messagebox.showinfo("Токен", "Введите токен API или нажмите «Получить токен по логину и паролю».")
        return ""

    def _get_templateids(self) -> list:
        """Если включён фильтр по шаблону и выбран шаблон — вернуть [templateid], иначе [] (не ограничивать)."""
        if not self.template_filter_var.get():
            return []
        tid = self.template_id_var.get().strip()
        if not tid:
            return []
        return [tid]

    def _load_templates(self):
        """Загрузить список шаблонов из Zabbix и заполнить выпадающий список."""
        base = self._get_base_url()
        token = self._get_token()
        if not base or not token:
            return
        self._log("Загрузка списка шаблонов...")
        self.template_combo.set("")
        self.templates_list = []

        def work():
            templates, err = template_list_all(base, token)
            self.root.after(0, lambda: self._apply_templates_loaded(templates, err))

        threading.Thread(target=work, daemon=True).start()

    def _apply_templates_loaded(self, templates: list, err: str):
        """Вызвать из главного потока после загрузки шаблонов."""
        if err:
            self._log(f"Ошибка загрузки шаблонов: {err}")
            messagebox.showerror("Ошибка", err, parent=self.root)
            return
        self.templates_list = templates
        names = [t.get("name", "") for t in templates]
        self.template_combo["values"] = names
        self.template_combo["state"] = "readonly"
        if names:
            self.template_combo.current(0)
            self._on_template_selected(None)
        self._log(f"Загружено шаблонов: {len(templates)}.")
        if self.template_name_var.get() and self.template_name_var.get() in names:
            self.template_combo.set(self.template_name_var.get())
            self._on_template_selected(None)

    def _on_template_selected(self, event):
        """При выборе шаблона в комбобоксе сохранить templateid и имя, обновить статус discovery."""
        sel = self.template_combo.get().strip()
        if not sel:
            return
        for t in self.templates_list:
            if t.get("name") == sel:
                self.template_id_var.set(t.get("templateid", ""))
                self.template_name_var.set(sel)
                self._save_config()
                self._update_discovery_status_async()
                self._schedule_update_template_extra_triggers()
                return
        self.template_name_var.set(sel)
        self._save_config()
        self._update_discovery_status_async()
        self._schedule_update_template_extra_triggers()

    def _on_template_filter_toggled(self):
        """Обновить сохранённую настройку и список дополнительных триггеров при смене флага ограничения по шаблону."""
        self._save_config()
        self._schedule_update_template_extra_triggers()

    def _schedule_update_template_extra_triggers(self):
        """В фоне загрузить триггеры выбранного шаблона и добавить их в список как подсказку (метка «из выбранного шаблона»)."""
        base = self._get_base_url()
        token = (self.auth_token.get() or "").strip()
        tid = self.template_id_var.get().strip()
        if not self.template_filter_var.get() or not base or not token or not tid:
            # Фильтр по шаблону не используется — дополнительные триггеры не показываем
            self.template_extra_triggers = []
            self._refresh_known_listbox()
            return

        def work():
            triggers, err = trigger_get_all_by_template(base, token, tid)
            if err:
                self.root.after(0, lambda: self._log(f"Ошибка загрузки триггеров шаблона: {err}"))
                return
            seen = set()
            extra = []
            for t in triggers:
                desc = (t.get("description") or "").strip()
                if not desc:
                    continue
                if desc in seen:
                    continue
                seen.add(desc)
                extra.append(desc)
                if len(extra) >= 200:
                    break

            def apply():
                self.template_extra_triggers = extra
                self._refresh_known_listbox()
                if extra:
                    self._log(f"Добавлено из выбранного шаблона в список: {len(extra)} триггеров (метка 'из выбранного шаблона').")

            self.root.after(0, apply)

        self._log("Загрузка триггеров выбранного шаблона для списка...")
        threading.Thread(target=work, daemon=True).start()

    def _update_discovery_status_async(self):
        """В фоне запросить статус правил LLD в выбранном шаблоне (любой шаблон) и обновить подпись."""
        base = self._get_base_url()
        token = (self.auth_token.get() or "").strip()
        tid = self.template_id_var.get().strip()
        if not base or not token or not tid:
            self.discovery_status_var.set("LLD в шаблоне: —")
            return

        def work():
            rules, err = discoveryrule_get_by_template(base, token, tid)
            if err:
                self.root.after(0, lambda: self.discovery_status_var.set("LLD в шаблоне: ?"))
                return
            if not rules:
                self.root.after(0, lambda: self.discovery_status_var.set("LLD в шаблоне: нет правил"))
                return
            disabled = sum(1 for r in rules if str(r.get("status", "0")) == "1")
            n = len(rules)
            if disabled == 0:
                text = f"LLD в шаблоне: вкл ({n} правил)"
            elif disabled == n:
                text = f"LLD в шаблоне: выкл ({n} правил)"
            else:
                text = f"LLD в шаблоне: частично вкл/выкл ({n} правил)"
            self.root.after(0, lambda: self.discovery_status_var.set(text))

        self.discovery_status_var.set("LLD в шаблоне: …")
        threading.Thread(target=work, daemon=True).start()

    def _do_login(self):
        base = self._get_base_url()
        if not base:
            messagebox.showerror("Ошибка", "Укажите URL сервера Zabbix.")
            return
        d = LoginDialog(self.root, base)
        self.root.wait_window(d.dialog)
        if d.token:
            self.auth_token.set(d.token)
            self._save_config()
            self._log("Токен получен и сохранён в настройках (в зашифрованном виде).")
        else:
            self._log("Вход отменён или не удалось получить токен.")

    def _check_connection(self):
        """Проверить подключение к Zabbix и показать результат в статусе и в логе."""
        base = self._get_base_url()
        token = (self.auth_token.get() or "").strip()
        self.connection_status_var.set("Статус: проверка...")
        self.connection_status_label.config(fg="#555")
        self.root.update_idletasks()
        ok, msg = check_connection(base, token if token else None)
        if ok:
            self.connection_status_var.set("Статус: подключено")
            self.connection_status_label.config(fg="#2e7d32")
            self._log(f"Проверка подключения: {msg}")
        else:
            self.connection_status_var.set("Статус: ошибка")
            self.connection_status_label.config(fg="#c62828")
            self._log(f"Проверка подключения — ошибка: {msg}")
        self.root.update_idletasks()

    def _select_all_known(self):
        self.known_listbox.selection_set(0, tk.END)

    def _invert_selection_known(self):
        """Инвертировать выбор в списке известных триггеров."""
        total = self.known_listbox.size()
        if total == 0:
            return
        selected = set(self.known_listbox.curselection())
        self.known_listbox.selection_clear(0, tk.END)
        for i in range(total):
            if i not in selected:
                self.known_listbox.selection_set(i)

    def _disable_all_known(self):
        """Отключить все пункты из списка (встроенные + пользовательские) на всех хостах."""
        keys = [s[0] for s in KNOWN_JUNK_SERVICES] + list(self.custom_triggers)
        keys = [k for k in keys if k and k.strip()]
        if not keys:
            messagebox.showinfo("Список пуст", "Нет триггеров для отключения.")
            return
        templateids = self._get_templateids()
        if self.template_filter_var.get() and not templateids:
            self._log("Внимание: включён фильтр по шаблону, но шаблон не выбран — нажмите «Загрузить список шаблонов» и выберите шаблон. Сейчас поиск по всем шаблонам.")
        scope = " (только в выбранном шаблоне)" if templateids else ""
        if not messagebox.askyesno(
            "Подтверждение",
            f"Отключить все {len(keys)} триггеров{scope} на всех хостах и закрыть открытые проблемы?\n\n"
            "Так уведомления по ним перестанут приходить. Рекомендуется затем нажать «Исключить из discovery», чтобы триггеры не создавались заново.\n\nЭто может занять минуту.",
        ):
            return
        self._log("Запуск отключения всех известных триггеров (и закрытия открытых проблем)...")
        self._apply_to_services(keys, disable=True)

    def _get_selected_service_keys(self) -> list:
        """Вернуть список коротких имён (подстрока до « — ») по выбранным строкам. Учитывает суффикс « [выкл]» и т.п."""
        sel = self.known_listbox.curselection()
        out = []
        for i in sel:
            display = self.known_listbox.get(i)
            if "  [" in display:
                display = display.split("  [")[0].strip()
            if " — " in display:
                out.append(display.split(" — ", 1)[0].strip())
            else:
                out.append(display.strip())
        return out

    def _disable_selected(self):
        keys = self._get_selected_service_keys()
        if not keys:
            messagebox.showinfo("Выбор", "Выберите один или несколько триггеров из списка.")
            return
        self._apply_to_services(keys, disable=True)

    def _enable_selected(self):
        keys = self._get_selected_service_keys()
        if not keys:
            messagebox.showinfo("Выбор", "Выберите один или несколько триггеров из списка.")
            return
        self._apply_to_services(keys, disable=False)

    def _apply_to_services(self, service_keys: list, disable: bool):
        base = self._get_base_url()
        token = self._get_token()
        if not base or not token:
            return
        action = "Отключено" if disable else "Включено"
        total = 0
        problems_closed = 0
        all_trigger_ids = []
        triggers_by_id = {}
        templateids = self._get_templateids()
        hostids = []
        if templateids:
            hostids, _ = host_get_by_template(base, token, templateids[0])

        for key in service_keys:
            triggers, err = trigger_get_by_description(
                base, token, key,
                hostids=hostids if hostids else None,
                templateids=templateids if not hostids else None,
            )
            if err:
                self._log(f"  Ошибка API по «{key}»: {err}")
                continue
            if not triggers:
                self._log(f"  По «{key}» триггеры не найдены.")
                continue
            for t in triggers:
                tid = t.get("triggerid")
                if tid:
                    all_trigger_ids.append(tid)
                    triggers_by_id[tid] = t

        if disable and all_trigger_ids:
            event_ids, err = problem_get_by_triggerids(base, token, all_trigger_ids)
            if err:
                self._log(f"  Не удалось получить открытые проблемы (закрытие пропущено): {err}")
            elif event_ids:
                self._log(f"  Найдено открытых проблем: {len(event_ids)}. Закрываю в веб-интерфейсе...")
                ok_close, err_close = event_acknowledge_close(
                    base, token, event_ids,
                    message="Закрыто утилитой Zabbix Junk Triggers (триггер отключён)."
                )
                if err_close:
                    self._log(f"  Ошибка закрытия проблем: {err_close}")
                    self._log("  Чтобы проблемы исчезали из панели: в Zabbix в настройках триггера включите «Разрешить ручное закрытие» (Allow manual close).")
                else:
                    problems_closed = len(event_ids)
                    self._log(f"  Закрыто проблем: {problems_closed}.")

        for tid in all_trigger_ids:
            t = triggers_by_id.get(tid, {})
            ok = trigger_update_status(base, token, tid, disabled=disable)
            if ok:
                total += 1
                self._log(f"  {action} triggerid={tid} ({t.get('description', '')[:60]}...)")
            else:
                self._log(f"  Ошибка обновления triggerid={tid}")

        self._log(f"Итого: {total} триггеров.")
        append_history(
            "Отключить" if disable else "Включить",
            ", ".join(service_keys[:15]) + ("..." if len(service_keys) > 15 else ""),
            total,
            problems_closed if disable else 0,
            details=", ".join(service_keys),
        )
        self._save_config()
        messagebox.showinfo("Готово", f"{action}: {total} триггеров.")
        self._refresh_trigger_statuses(service_keys)

    def _disable_manual(self):
        text = self.manual_text.get("1.0", tk.END).strip()
        keys = parse_manual_trigger_input(text)
        if not keys:
            messagebox.showinfo("Ввод", "Введите одну или несколько подстрок (с новой строки или через запятую).\n" + MANUAL_INPUT_HINT)
            return
        known_keys = {s[0] for s in KNOWN_JUNK_SERVICES}
        added = []
        for k in keys:
            if k not in known_keys and k not in self.custom_triggers:
                self.custom_triggers.append(k)
                added.append(k)
        if added:
            self._save_config()
            self._refresh_known_listbox()
            self._log(f"Добавлено в список пользовательских: {', '.join(added[:10])}{'...' if len(added) > 10 else ''}.")
        self._apply_to_services(keys, disable=True)

    def _enable_manual(self):
        text = self.manual_text.get("1.0", tk.END).strip()
        keys = parse_manual_trigger_input(text)
        if not keys:
            messagebox.showinfo("Ввод", "Введите одну или несколько подстрок (с новой строки или через запятую).")
            return
        self._apply_to_services(keys, disable=False)

    def _on_close(self):
        self._save_config()
        self.root.destroy()

    def _show_current_problems(self):
        """Открыть окно со всеми текущими проблемами (до 500) для выбора и отключения триггеров."""
        base = self._get_base_url()
        token = self._get_token()
        if not base or not token:
            return
        d = ProblemsDialog(self.root, base, token, self._log, problems=None, title="Текущие проблемы в Zabbix (все)")
        self.root.wait_window(d.top)

    def _show_problems_like_browser(self):
        """Показать в утилите проблемы в том же объёме, что и в браузере Zabbix (ограниченный список, до 100)."""
        base = self._get_base_url()
        token = self._get_token()
        if not base or not token:
            return
        self._log("Загрузка проблем (как в браузере Zabbix, до 100)...")
        problems, err = problem_get_recent(base, token, limit=100)
        if err:
            self._log(f"Ошибка: {err}")
            messagebox.showerror("Ошибка", err, parent=self.root)
            return
        d = ProblemsDialog(
            self.root, base, token, self._log,
            problems=problems,
            title="Проблемы (как в браузере Zabbix)",
        )
        self.root.wait_window(d.top)

    def _show_disabled_not_in_list(self):
        """Показать отключённые триггеры, которых нет в списке мусорных — чтобы включить важные обратно (Mikrotik, Zyxel, HP iLO и т.д.)."""
        base = self._get_base_url()
        token = self._get_token()
        if not base or not token:
            return
        junk_keys = {k for k, _ in self._get_ordered_keys()}
        d = DisabledNotInListDialog(self.root, base, token, junk_keys, self._log, self._refresh_trigger_statuses)
        self.root.wait_window(d.top)

    def _lld_exclude_junk(self):
        """Исключить мусорные службы из discovery в шаблоне Windows — тогда триггеры не будут создаваться заново."""
        base = self._get_base_url()
        token = self._get_token()
        if not base or not token:
            return
        if not messagebox.askyesno(
            "Исключить из discovery",
            "Установить в шаблоне «Windows by Zabbix agent» фильтр discovery так, чтобы перечисленные мусорные службы "
            "(включая Google Updater и др.) больше не обнаруживались?\n\n"
            "После этого новые хосты и перезапуск discovery не будут создавать по ним элементы и триггеры. "
            "Продолжить?",
            parent=self.root,
        ):
            return
        self._log("Настраиваю фильтр discovery в шаблоне Windows...")
        ok, msg = lld_exclude_junk_services(base, token, self.custom_triggers)
        if ok:
            self._log(msg)
            messagebox.showinfo("Готово", msg, parent=self.root)
        else:
            self._log(f"Ошибка: {msg}")
            messagebox.showerror("Ошибка", msg, parent=self.root)

    def run(self):
        self.root.mainloop()


class DisabledNotInListDialog:
    """Окно: отключённые триггеры, которых нет в списке мусорных — чтобы включить важные обратно (Mikrotik, Zyxel, HP iLO и т.д.)."""
    def __init__(self, parent, base_url: str, auth: str, junk_keys: set, log_callback, refresh_statuses_callback=None):
        self.base_url = base_url
        self.auth = auth
        self.junk_keys = junk_keys or set()
        self.log = log_callback
        self.refresh_statuses = refresh_statuses_callback
        self.top = tk.Toplevel(parent)
        self.top.title("Отключённые триггеры, не из списка мусорных — включить обратно")
        self.top.geometry("950x520")
        self.top.transient(parent)

        ttk.Label(
            self.top,
            text="Показаны отключённые триггеры, описание которых не совпадает со списком мусорных. "
            "Если среди них важные (Mikrotik, Zyxel, HP iLO и т.д.) — выберите и нажмите «Включить выбранные».",
            wraplength=900,
            justify=tk.LEFT,
        ).pack(anchor=tk.W, padx=5, pady=5)
        self.status_label = ttk.Label(self.top, text="Загрузка отключённых триггеров...")
        self.status_label.pack(anchor=tk.W, padx=5, pady=2)

        list_frame = ttk.Frame(self.top)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        scrollbar = ttk.Scrollbar(list_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.listbox = tk.Listbox(list_frame, selectmode=tk.EXTENDED, height=18, yscrollcommand=scrollbar.set, font=("Consolas", 9))
        self.listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.listbox.yview)

        btn_f = ttk.Frame(self.top)
        btn_f.pack(fill=tk.X, padx=5, pady=5)
        ttk.Button(btn_f, text="Включить выбранные", command=self._do_enable).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_f, text="Выбрать все", command=lambda: self.listbox.selection_set(0, self.listbox.size() - 1) if self.listbox.size() else None).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_f, text="Инвертировать выбор", command=self._invert_selection).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_f, text="Обновить список", command=self._load_triggers).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_f, text="Закрыть", command=self.top.destroy).pack(side=tk.LEFT, padx=2)

        self.triggers = []
        threading.Thread(target=self._fetch_and_apply, daemon=True).start()

    def _invert_selection(self):
        total = self.listbox.size()
        if total == 0:
            return
        selected = set(self.listbox.curselection())
        self.listbox.selection_clear(0, tk.END)
        for i in range(total):
            if i not in selected:
                self.listbox.selection_set(i)

    def _fetch_and_apply(self):
        triggers, err = trigger_get_disabled(self.base_url, self.auth, templateids=None)
        if err:
            self.top.after(0, lambda: self._show_error(err))
            return
        not_in_junk = [
            t for t in triggers
            if not any((k in (t.get("description") or "")) for k in self.junk_keys if k)
        ]
        self.top.after(0, lambda: self._fill_list(not_in_junk, err=None))

    def _show_error(self, err: str):
        self.status_label.config(text=f"Ошибка: {err}")
        self.log(f"Отключённые (не из списка): {err}")
        messagebox.showerror("Ошибка", err, parent=self.top)

    def _fill_list(self, triggers: list, err: str = None):
        self.triggers = triggers
        self.listbox.delete(0, tk.END)
        for t in triggers:
            desc = (t.get("description") or "")[:150]
            if len(t.get("description") or "") > 150:
                desc += "..."
            self.listbox.insert(tk.END, desc)
        self.status_label.config(
            text=f"Найдено отключённых не из списка мусорных: {len(triggers)}. Выберите те, что нужно включить обратно."
        )
        if err:
            self.log(f"Отключённые (не из списка): {err}")

    def _load_triggers(self):
        self.status_label.config(text="Загрузка...")
        self.listbox.delete(0, tk.END)
        self.triggers = []
        threading.Thread(target=self._fetch_and_apply, daemon=True).start()

    def _do_enable(self):
        sel = self.listbox.curselection()
        if not sel:
            messagebox.showinfo("Выбор", "Выберите один или несколько триггеров для включения.", parent=self.top)
            return
        to_enable = [self.triggers[i] for i in sel]
        total = 0
        for t in to_enable:
            tid = t.get("triggerid")
            if tid and trigger_update_status(self.base_url, self.auth, tid, disabled=False):
                total += 1
                self.log(f"  Включено triggerid={tid} ({(t.get('description') or '')[:60]}...)")
        self.log(f"Включено триггеров (не из списка мусорных): {total}.")
        append_history("Включить (отключённые не из списка)", f"выбрано {len(to_enable)}", total, 0, details=", ".join((t.get("description") or "")[:80] for t in to_enable))
        messagebox.showinfo("Готово", f"Включено триггеров: {total}. По ним снова будут приходить уведомления.", parent=self.top)
        if self.refresh_statuses:
            self.refresh_statuses()
        self._load_triggers()

    def run(self):
        pass


class ProblemsDialog:
    """Окно со списком проблем: выбор и отключение триггеров + закрытие проблем. problems=None — загрузить все (limit 500), иначе использовать переданный список."""
    def __init__(self, parent, base_url: str, auth: str, log_callback, problems=None, title=None):
        self.base_url = base_url
        self.auth = auth
        self.log = log_callback
        self.top = tk.Toplevel(parent)
        self.top.title(title or "Текущие проблемы в Zabbix")
        self.top.geometry("900x500")
        self.top.transient(parent)

        if problems is None:
            ttk.Label(self.top, text="Загрузка...").pack(pady=10)
            self.top.update()
            problems, err = problem_get_all(base_url, auth, limit=500)
            if err:
                ttk.Label(self.top, text=f"Ошибка: {err}").pack(pady=10)
                ttk.Button(self.top, text="Закрыть", command=self.top.destroy).pack(pady=5)
                return
        else:
            if not problems:
                ttk.Label(self.top, text="Нет проблем для отображения.").pack(pady=10)
                ttk.Button(self.top, text="Закрыть", command=self.top.destroy).pack(pady=5)
                return

        for w in self.top.winfo_children():
            w.destroy()

        ttk.Label(
            self.top,
            text="Отображено проблем: %s. Выберите мусорные (для отключения триггера). Либо выделите только важные и нажмите «Инвертировать выбор» — тогда отключится всё остальное."
            % len(problems),
        ).pack(anchor=tk.W, padx=5, pady=5)
        list_frame = ttk.Frame(self.top)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        scrollbar = ttk.Scrollbar(list_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.listbox = tk.Listbox(list_frame, selectmode=tk.EXTENDED, height=20, yscrollcommand=scrollbar.set, font=("Consolas", 9))
        self.listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.listbox.yview)

        self.problems = problems
        for p in problems:
            name = (p.get("name") or "")[:120]
            self.listbox.insert(tk.END, name)

        btn_f = ttk.Frame(self.top)
        btn_f.pack(fill=tk.X, padx=5, pady=5)
        ttk.Button(btn_f, text="Отключить триггеры для выбранных и закрыть проблемы", command=self._do_disable).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_f, text="Выбрать все", command=lambda: self.listbox.selection_set(0, tk.END)).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_f, text="Инвертировать выбор", command=self._invert_problems_selection).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_f, text="Закрыть", command=self.top.destroy).pack(side=tk.LEFT, padx=2)

    def _invert_problems_selection(self):
        """Инвертировать выбор: оставить выбранными только те проблемы, которые не были выбраны (удобно выделить важные и отключить всё остальное)."""
        total = self.listbox.size()
        if total == 0:
            return
        selected = set(self.listbox.curselection())
        self.listbox.selection_clear(0, tk.END)
        for i in range(total):
            if i not in selected:
                self.listbox.selection_set(i)

    def _do_disable(self):
        sel = self.listbox.curselection()
        if not sel:
            messagebox.showinfo("Выбор", "Выберите одну или несколько проблем.", parent=self.top)
            return
        to_process = [self.problems[i] for i in sel]
        event_ids = []
        trigger_ids = []
        for p in to_process:
            eid = p.get("eventid")
            oid = p.get("objectid")
            if eid:
                event_ids.append(eid)
            if oid:
                trigger_ids.append(oid)
        if not trigger_ids:
            messagebox.showerror("Ошибка", "Не удалось определить триггеры.", parent=self.top)
            return
        ok_close, err_close = event_acknowledge_close(
            self.base_url, self.auth, event_ids,
            message="Закрыто утилитой Zabbix Junk Triggers (отключение по списку проблем)."
        )
        closed = len(event_ids) if (ok_close and not err_close) else 0
        if err_close:
            self.log(f"Закрытие проблем не удалось: {err_close}")
        total = 0
        for tid in trigger_ids:
            if trigger_update_status(self.base_url, self.auth, tid, disabled=True):
                total += 1
        self.log(f"По списку проблем: отключено триггеров {total}, закрыто проблем {closed}.")
        details_list = "\n".join((p.get("name") or "").strip() for p in to_process)
        append_history("Отключить (из списка проблем)", f"выбрано {len(to_process)}", total, closed, details=details_list)

        msg = f"Отключено триггеров: {total}, закрыто проблем: {closed}."
        if closed == 0 and event_ids:
            msg += "\n\nПроблемы в Zabbix остались открытыми — при следующем открытии «Проблемы (как в браузере)» они снова появятся. Новые уведомления по ним уже не придут (триггер отключён). Чтобы и закрывать проблемы: в Zabbix в шаблоне «Windows by Zabbix agent» для триггеров служб включите «Разрешить ручное закрытие» (Allow manual close)."
            if err_close:
                msg += f"\n\nОшибка API: {err_close}"
        elif err_close:
            msg += f"\n\nОшибка при закрытии: {err_close}"
        messagebox.showinfo("Готово", msg, parent=self.top)
        self.top.destroy()


class LoginDialog:
    def __init__(self, parent, base_url: str):
        self.token = None
        self.base_url = base_url
        self.dialog = tk.Toplevel(parent)
        self.dialog.title("Получить токен")
        self.dialog.transient(parent)
        self.dialog.grab_set()

        f = ttk.Frame(self.dialog, padding=15)
        f.pack(fill=tk.BOTH, expand=True)
        ttk.Label(f, text="Логин:").grid(row=0, column=0, sticky=tk.W, pady=4)
        self.user_var = tk.StringVar(value="admin")
        ttk.Entry(f, textvariable=self.user_var, width=30).grid(row=0, column=1, padx=8, pady=4)
        ttk.Label(f, text="Пароль:").grid(row=1, column=0, sticky=tk.W, pady=4)
        self.pass_var = tk.StringVar()
        ttk.Entry(f, textvariable=self.pass_var, width=30, show="*").grid(row=1, column=1, padx=8, pady=4)

        btn_f = ttk.Frame(f)
        btn_f.grid(row=2, column=1, sticky=tk.W, pady=10)
        ttk.Button(btn_f, text="Войти", command=self._ok).pack(side=tk.LEFT, padx=4)
        ttk.Button(btn_f, text="Отмена", command=self.dialog.destroy).pack(side=tk.LEFT)

    def _ok(self):
        user = self.user_var.get().strip()
        password = self.pass_var.get()
        if not user or not password:
            messagebox.showerror("Ошибка", "Введите логин и пароль.", parent=self.dialog)
            return
        token = api_login(self.base_url, user, password)
        if token:
            self.token = token
            self.dialog.destroy()
        else:
            messagebox.showerror("Ошибка", "Не удалось получить токен. Проверьте URL, логин и пароль.", parent=self.dialog)


def main():
    app = ZabbixJunkTriggersApp()
    app.run()


if __name__ == "__main__":
    main()
