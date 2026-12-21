#!/usr/bin/env python3
# SPDX-License-Identifier: GPL-3.0-or-later
"""
Build static quiz JSON files and extract embedded images from the two ICT mock exam .docx files.

Inputs (repository root):
  - Mock_ICT_exam_preparation_questions.docx  (50 questions, 3 images)
  - ICT exam mock questions.docx              (100 questions, 15 images)

Outputs:
  - quiz/assets/prep50/*.png
  - quiz/assets/mock100/*.png
  - quiz/data/mock-prep.json
  - quiz/data/mock-exam.json
"""

from __future__ import annotations

import json
import re
import shutil
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from translations_ru import MOCK_RU, PREP_RU

CYRILLIC_RE = re.compile(r"[А-Яа-яЁё]")

ROOT_DIR = Path(__file__).resolve().parent.parent
QUIZ_DIR = ROOT_DIR / "quiz"
DATA_DIR = QUIZ_DIR / "data"
ASSETS_DIR = QUIZ_DIR / "assets"

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}
R_EMBED = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
W_T = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"
W_BR = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}br"
W_TAB = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tab"
A_BLIP = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"

LEADING_NUM_RE = re.compile(r"^\d+\.\s*")
OPTION_PREFIX_RE = re.compile(r"^[a-eA-E]\)\s*")


# ---------------------------------------------------------------------------
# Verified keys, topics, and concise Russian explanations
# Format: q_num (1-based) -> (topic_id, correct_index_0_to_4, explanation_ru)
# ---------------------------------------------------------------------------

MOCK_META: dict[int, tuple[str, int, str]] = {
    # L03: Files, Directories & CLI (Q1-Q10)
    1: ("L03", 4, "Обозначение .. (две точки) в путях Windows и Unix всегда указывает на родительский каталог — на один уровень выше текущего. Одна точка (.) означает текущую папку."),
    2: ("L03", 0, "Из C:\\Users\\student\\Documents переход .. поднимает на уровень выше (C:\\Users\\student), а \\Downloads заходит в подпапку Downloads → C:\\Users\\student\\Downloads."),
    3: ("L03", 2, "В Windows cmd команда mkdir (md) создаёт сразу всю цепочку вложенных каталогов reports\\2026\\Q1 при включённых расширениях команд (по умолчанию)."),
    4: ("L03", 3, "Команда mv в рамках одной папки переименовывает файл. В Windows cmd для переименования файла в той же папке используется ren (или rename)."),
    5: ("L03", 4, "В PowerShell параметр -Tail 5 у командлета Get-Content выводит только последние 5 строк файла (аналог tail -n 5 в Unix/macOS)."),
    6: ("L03", 0, "Команда del удаляет файл напрямую через файловую систему, минуя Корзину (Recycle Bin), поэтому случайно удалённый файл нельзя просто восстановить из неё."),
    7: ("L03", 1, "Флаг /s удаляет каталог вместе со всеми подкаталогами и файлами, а /q (quiet) отключает запрос подтверждения."),
    8: ("L03", 3, "В findstr ключ /s включает рекурсивный поиск по подкаталогам, а /i отключает учёт регистра символов."),
    9: ("L03", 2, "NTFS в Windows использует списки контроля доступа (ACL) для конкретных пользователей и групп (управляется icacls). В Unix/macOS (chmod) применяется модель owner–group–others."),
    10: ("L03", 4, "История команд хранится открытым текстом, поэтому любой пароль, токен или ключ API, переданный аргументом команды, остаётся видимым в файле истории."),

    # L04: Spreadsheets & Data Analysis (Q11-Q22)
    11: ("L04", 3, "Функция SUM автоматически игнорирует текстовые значения (даже если это число с пробелом впереди) и не выводит ошибку, что приводит к незаметно заниженной сумме."),
    12: ("L04", 4, "Пустую ячейку AVERAGE пропускает (не включает в делитель), а в SUM её вклад равен 0 (сумма не увеличивается)."),
    13: ("L04", 0, "C3 — относительная ссылка, поэтому при копировании на 4 строки вниз (из строки 3 в 7) она станет C7. $F$2 — абсолютная ссылка, она фиксирует и столбец, и строку."),
    14: ("L04", 3, "Формула =D4*B1 без знаков $ при копировании вниз превращается в =D5*B2 и =D6*B3. Поскольку ячейки B2 и B3 пустые, Excel трактует их как 0, и в E5, E6 тихо получается 0 без ошибки."),
    15: ("L04", 3, "COUNT считает только числовые ячейки (80), а COUNTA — все непустые ячейки (100). Разница в 20 означает, что 20 цен сохранены как текст."),
    16: ("L04", 1, "Суммируются значения E2:E6 там, где A2:A6 равно \"Phone\": строка 2 (400) и строка 4 (350). Итого: 400 + 350 = 750."),
    17: ("L04", 2, "Суммируется столбец C (Revenue) для строк, где Product = \"Laptop\" И City = \"Almaty\": строка 2 (750) и строка 5 (620). Итого: 750 + 620 = 1370."),
    18: ("L04", 0, "В ячейке F2 записано =IF(E2>500,\"Large\",\"Small\"). При E2 = 500 строгое условие 500 > 500 ложно (FALSE), поэтому возвращается \"Small\"."),
    19: ("L04", 0, "Ошибка #REF! (invalid reference) возникает, когда ссылка в формуле становится недействительной — чаще всего после удаления строки или столбца, на которые она ссылалась."),
    20: ("L04", 1, "Гистограмма (histogram) разбивает числовые значения на интервалы (bins) и показывает распределение — где сосредоточено большинство заказов и каков типичный чек."),
    21: ("L04", 4, "Вертикальная ось Y начинается с 95, а не с 0. Из-за обрезанной оси разница между 107 и 98 визуально кажется огромной, хотя на деле она составляет менее 10%."),
    22: ("L04", 1, "Человеческий глаз точно сравнивает длины (столбчатая диаграмма), но плохо различает близкие углы и площади секторов, поэтому 310, 300 и 290 на круговой диаграмме выглядят почти одинаково."),

    # L05: Databases & SQL (Q23-Q36)
    23: ("L05", 0, "У одного студента может быть несколько номеров — это многозначный атрибут (multi-valued). В реляционной модели он выносится в отдельную таблицу (например, student_phones) со ссылкой FK на students."),
    24: ("L05", 3, "Внешний ключ (FK) ссылается на PK родительской таблицы: его значения могут повторяться (связь 1:N) и могут быть NULL, если связь необязательная."),
    25: ("L05", 3, "Связь «многие-ко-многим» (M:N) реализуется через связующую таблицу (junction/bridge table), содержащую два внешних ключа — к readers и к books."),
    26: ("L05", 0, "В нотации Crow's Foot символ || у Customer означает «ровно один» (exactly one), а символ O< у Order — «ноль или много» (zero or many)."),
    27: ("L05", 4, "GRANT и REVOKE управляют правами доступа пользователей к объектам БД и относятся к группе DCL (Data Control Language)."),
    28: ("L05", 4, "Столбец phone единственный не имеет ограничения NOT NULL (и не является PRIMARY KEY), поэтому при вставке в него можно передать NULL."),
    29: ("L05", 2, "В SQL условие CHECK (price > 0) для значения NULL вычисляется как UNKNOWN, а не FALSE — ограничение считается не нарушенным, поэтому строка (1, 'Pen', NULL) успешно вставляется. Строки с name = NULL нарушают NOT NULL, а price = 0 и -5 нарушают CHECK."),
    30: ("L05", 4, "Составной первичный ключ PRIMARY KEY (student_id, course_id, semester) требует уникальности тройки значений. Строка (5, 4, '2026-fall', 90) дублирует уже существующую запись (5, 4, '2026-fall', 80) и будет отклонена."),
    31: ("L05", 2, "Оператор UPDATE без условия WHERE изменяет указанный столбец во всех строках таблицы enrollments."),
    32: ("L05", 3, "Оператор BETWEEN в SQL включает обе границы [70; 89]. Подходят оценки: 70, 89, 75 и 88 — всего 4 строки."),
    33: ("L05", 2, "Декларативный язык позволяет описать, ЧТО нужно получить (результат), а оптимизатор СУБД сам решает, КАК выполнить запрос."),
    34: ("L05", 1, "Сгруппируем строки по course_id: курс 1 встречается 3 раза, курс 2 — 2 раза, курс 3 — 4 раза. Условию HAVING COUNT(*) >= 3 удовлетворяют курсы 1 и 3."),
    35: ("L05", 1, "Логический порядок выполнения SELECT-запроса: FROM → WHERE → GROUP BY → HAVING → SELECT → ORDER BY → LIMIT."),
    36: ("L05", 2, "LEFT JOIN сохраняет все 3 курса из таблицы courses (включая Physics без записей в enrollments). COUNT(e.student_id) не считает NULL, поэтому для Physics возвращается 0 (итого 3 строки)."),

    # L06: Number Systems (Q37-Q47)
    37: ("L06", 0, "В восьмеричной системе (основание 8) допустимы только цифры от 0 до 7. Число 6185 содержит недопустимую цифру 8."),
    38: ("L06", 1, "Римская система счисления непозиционная: например, символ X всегда означает 10 независимо от позиции (меняется лишь знак в вычитательной записи вроде IX)."),
    39: ("L06", 1, "Развёрнутая форма: 10111010₂ = 128 + 32 + 16 + 8 + 2 = 186₁₀."),
    40: ("L06", 4, "Вычитание степеней двойки: 109 = 64 + 32 + 8 + 4 + 1 = 2⁶ + 2⁵ + 2³ + 2² + 2⁰ = 1101101₂."),
    41: ("L06", 2, "Делим 750 на 16: 750 = 46·16 + 14 (E); 46 = 2·16 + 14 (E); 2 = 0·16 + 2. Читаем остатки снизу вверх: 2EE₁₆."),
    42: ("L06", 0, "Развёрнутая форма: 2C9₁₆ = 2·256 + 12·16 + 9·1 = 512 + 192 + 9 = 713₁₀."),
    43: ("L06", 2, "Для перевода из десятичной системы в любую другую выполняется повторное деление с остатком на новое основание, после чего остатки записываются снизу вверх."),
    44: ("L06", 2, "Группируем биты по 4 справа налево (тетрады): 0011 1011 0101₂ = 3 B 5 → 3B5₁₆."),
    45: ("L06", 1, "Переводим через двоичную: A7₁₆ = 1010 0111₂. Перегруппировываем в триады справа: 010 100 111₂ = 2 4 7 → 247₈."),
    46: ("L06", 4, "Максимальное беззнаковое число для n бит равно 2ⁿ − 1. Для n = 6: 2⁶ − 1 = 64 − 1 = 63."),
    47: ("L06", 3, "Каждую восьмеричную цифру заменяем триадой (3 бита): 6 → 110, 0 → 000, 5 → 101. Получаем 110000101₂."),

    # L07: Number System Arithmetic & Encoding (Q48-Q57)
    48: ("L07", 1, "Base64 группирует входные данные по 3 байта = 24 бита, затем делит их на 4 группы по 6 бит (4 × 6 = 24); каждая группа кодируется одним символом из алфавита в 64 знака."),
    49: ("L07", 1, "11001000₂ (200) + 01100100₂ (100) = 100101100₂ (300). В 8-битном регистре старший бит переноса теряется (переполнение), остаются младшие 8 бит: 00101100₂ (44 = 300 mod 256)."),
    50: ("L07", 0, "Складываем в базе 8: младший разряд 5+7 = 12 = 1·8+4 (пишем 4, перенос 1); следующий 6+2+1 = 9 = 1·8+1 (пишем 1, перенос 1); старший 3+4+1 = 8 = 1·8+0 (пишем 0, перенос 1). Результат: 1014₈."),
    51: ("L07", 2, "Складываем в базе 16: 8+9 = 17 = 1·16+1 (пишем 1, перенос 1); B(11)+C(12)+1 = 24 = 1·16+8 (пишем 8, перенос 1); 4+2+1 = 7. Результат: 781₁₆."),
    52: ("L07", 1, "Стандартный 7-битный ASCII кодирует 2⁷ = 128 различных символов (коды 0–127, или 0x00–0x7F)."),
    53: ("L07", 0, "По таблице ASCII: 0x48 = 'H', 0x45 = 'E', 0x4C = 'L', 0x50 = 'P' → строка \"HELP\"."),
    54: ("L07", 2, "Переключение регистра в ASCII выполняется через XOR 0x20 (установка бита 5): 0x4D + 0x20 = 0x6D ('m')."),
    55: ("L07", 1, "Магическое число (сигнатура) 50 4B 03 04 (\"PK..\") означает ZIP-архив (формат также используется внутри DOCX, XLSX, PPTX и JAR)."),
    56: ("L07", 2, "Склеиваем 24 бита: 01000011 01100001 01110100. Делим по 6 бит: 010000 (16→Q), 110110 (54→2), 000101 (5→F), 110100 (52→0). Получаем Q2F0 без символов заполнения =."),
    57: ("L07", 3, "Base64 — это кодирование (encoding), а не шифрование: декодировать его может любой без ключа. Хеши (например, SHA-256) необратимы и работают без секретного ключа."),

    # L08: Computer Networks, Protocols & IP Addressing (Q58-Q70)
    58: ("L08", 1, "Коммутатор (switch) работает на канальном уровне (L2) и пересылает кадры только в нужный порт по таблице MAC-адресов."),
    59: ("L08", 4, "Маршрутизатор (router) работает на сетевом уровне (Layer 3) и выбирает маршрут на основе IP-адресов назначения."),
    60: ("L08", 2, "Оптоволоконный кабель (optical fiber) передаёт данные световыми импульсами, невосприимчив к электромагнитным помехам и обеспечивает максимальную скорость и дальность."),
    61: ("L08", 0, "WAN (Wide Area Network) объединяет удалённые филиалы в разных городах или странах, часто через арендованные каналы провайдеров связи."),
    62: ("L08", 1, "На рисунке каждый из 5 маршрутизаторов соединён напрямую со всеми остальными — это полносвязная топология (Full Mesh, K₅)."),
    63: ("L08", 4, "В шинной топологии (Bus) все узлы подключены к одному общему кабелю; обрыв этой магистрали выводит из строя всю сеть."),
    64: ("L08", 3, "На сетевом уровне (L3) блок данных (PDU) называется пакетом (Packet). На L2 — кадр (Frame), на L4 — сегмент (Segment), на L1 — биты."),
    65: ("L08", 1, "Уровень представления (Presentation, L6) отвечает за форматирование, кодирование, сжатие и шифрование данных (TLS, JPEG, UTF-8)."),
    66: ("L08", 1, "В модели TCP/IP единый прикладной уровень (Application) объединяет три верхних уровня модели OSI: Application (7), Presentation (6) и Session (5)."),
    67: ("L08", 2, "Маска /27 даёт блок размером 2³²⁻²⁷ = 32 адреса в последнем октете (0, 32, 64, 96, 128, 160…). Адрес 150 попадает в диапазон 128–159: сеть 192.168.20.128, broadcast 192.168.20.159."),
    68: ("L08", 3, "В подсети /29 под хосты остаётся 32 − 29 = 3 бита → 2³ = 8 адресов всего. За вычетом адреса сети и broadcast остаётся 8 − 2 = 6 пригодных для хостов адресов."),
    69: ("L08", 2, "В Windows команда ipconfig выводит IPv4-адрес, маску подсети и основной шлюз (default gateway) для сетевых интерфейсов."),
    70: ("L08", 4, "Левый адрес — локальный (192.168.1.37:52814, эфемерный клиентский порт), правый — удалённый (142.250.74.110:443, HTTPS), состояние ESTABLISHED — активное TCP-соединение."),

    # L09: Cybersecurity & Traffic Analysis (Q71-Q82)
    71: ("L09", 4, "Несанкционированное изменение данных (адреса доставки) при отсутствии утечки и сохранении работоспособности нарушает целостность (Integrity)."),
    72: ("L09", 1, "Доступность (Availability) обеспечивают резервные копии, отказоустойчивость/дублирование (redundancy) и защита от DDoS."),
    73: ("L09", 1, "Формула риска мультипликативна: Threat × Vulnerability × Impact. Если любой множитель равен 0 (угроза не может достичь сервера), итоговый риск равен 0."),
    74: ("L09", 1, "Киберстрахование перекладывает финансовые последствия инцидента на страховщика — это стратегия передачи риска (Transfer)."),
    75: ("L09", 0, "Ботнет (Botnet) — сеть заражённых устройств (ботов/зомби), централизованно управляемых злоумышленником (C2-сервером)."),
    76: ("L09", 3, "Ввод ' OR '1'='1 изменяет логику SQL-запроса на стороне сервера — это классическая SQL-инъекция (SQL injection)."),
    77: ("L09", 4, "ISO/IEC 27001 задаёт обязательные требования к системе менеджмента ИБ (ISMS) и подходит для сертификации; ISO/IEC 27002 — справочник рекомендаций по внедрению мер защиты."),
    78: ("L09", 3, "Коммутатор отправляет кадры только на порт назначения, поэтому анализатор видит лишь свой и широковещательный трафик. Чтобы перехватить весь трафик, нужен порт зеркалирования (SPAN) или сетевой ответвитель (TAP)."),
    79: ("L09", 3, "Флаг RST (Reset) в ответ на SYN означает, что целевой порт (22) закрыт и сервер отклоняет попытку подключения."),
    80: ("L09", 3, "Номер подтверждения ack равен полученному seq + 1 (SYN занимает 1 байт нумерации). Сервер подтверждает SYN клиента (500+1 = 501), а клиент подтверждает SYN сервера (900+1 = 901)."),
    81: ("L09", 3, "В фильтрах отображения (display filters) Wireshark для фильтрации по IP-адресу отправителя используется синтаксис ip.src == 10.1.1.7. Запись src host ... относится к фильтрам захвата (BPF)."),
    82: ("L09", 0, "Синтаксис \"tcp port 80\" (BPF) — это фильтр захвата (capture filter), применяемый до сохранения пакетов. \"tcp.port == 80\" — фильтр отображения (display filter), применяемый после захвата."),

    # L10: Web Technologies, Security & E-mail (Q83-Q100)
    83: ("L10", 4, "HTTP не сохраняет состояние (stateless): каждый запрос независим, сервер по умолчанию не помнит предыдущие запросы клиента (для сессий используются cookies или токены)."),
    84: ("L10", 0, "Пользователь уже аутентифицирован (вошёл), но не имеет прав доступа к разделу администратора — это код 403 Forbidden (401 используется, когда аутентификация отсутствует или неверна)."),
    85: ("L10", 1, "В теле POST-запроса пары ключ=значение формируются из атрибута name (не id!): name=\"user\" и name=\"pass\", а символ @ кодируется в URL как %40 → user=ali%40mail.example&pass=Qw12345678."),
    86: ("L10", 1, "В CSS действует специфичность селекторов: селектор по ID (#intro) сильнее класса (.lead) и тега (p), поэтому текст \"Welcome\" будет фиолетовым (purple)."),
    87: ("L10", 1, "Оператор + со строкой выполняет конкатенацию: \"7\" + 2 → \"72\". Оператор - всегда приводит операнды к числам: \"7\" - 2 → 5."),
    88: ("L10", 3, "Вместо сравнения (===) использовано присваивание (=). Переменной score присваивается 50, а ненулевое число является truthy, поэтому условие истинно и выводится \"Pass\"."),
    89: ("L10", 0, "Клиентскую проверку на JavaScript легко обойти — отключить JS в браузере или отправить HTTP-запрос напрямую (через curl/Burp), поэтому сервер обязан повторно валидировать все входные данные."),
    90: ("L10", 1, "Асимметричная криптография решает задачу безопасного обмена ключом без предварительной договорённости, а симметричная работает на порядки быстрее и используется для шифрования всего потока данных."),
    91: ("L10", 3, "Значок замка (HTTPS) подтверждает только, что соединение зашифровано и сертификат выдан для этого домена. Фишинговый сайт тоже может иметь бесплатный валидный TLS-сертификат."),
    92: ("L10", 2, "Атрибут HttpOnly запрещает доступ к cookie из JavaScript (через document.cookie), защищая идентификатор сессии от кражи при XSS-атаках."),
    93: ("L10", 2, "Декоратор @login_required проверяет только факт входа (аутентификацию), но функция grades(sid) не проверяет, что sid принадлежит текущему пользователю. Это уязвимость IDOR — сервер вернёт 200 OK с оценками студента 43."),
    94: ("L10", 0, "Включённый режим отладки (debug mode) на продакшн-сервере — это неверная конфигурация безопасности: A02 Security Misconfiguration (OWASP Top 10: 2025)."),
    95: ("L10", 0, "Уязвимая устаревшая внешняя зависимость (npm-пакет) относится к новой категории OWASP Top 10 (2025): A03 Software Supply Chain Failures."),
    96: ("L10", 0, "Передача паролей открытым текстом по HTTP без TLS — это сбой защиты криптографических/передаваемых данных: A04 Cryptographic Failures (OWASP Top 10: 2025)."),
    97: ("L10", 0, "Установка обновлений без проверки цифровой подписи нарушает контроль целостности ПО и данных: A08 Software or Data Integrity Failures (OWASP Top 10: 2025)."),
    98: ("L10", 2, "Когда при сбое сервиса авторизации приложение пускает пользователя внутрь («fail open»), это ошибка обработки исключительных ситуаций — новая категория A10 Mishandling of Exceptional Conditions (OWASP Top 10: 2025)."),
    99: ("L10", 1, "IMAP хранит письма и их статусы (прочитано/не прочитано, папки) на сервере и синхронизирует их между всеми устройствами. POP3 обычно скачивает письма локально."),
    100: ("L10", 2, "DMARC — DNS-запись, которая задаёт политику для писем, не прошедших проверку SPF/DKIM (none, quarantine, reject), и адрес для отправки отчётов."),
}

PREP_META: dict[int, tuple[str, int, str]] = {
    # L03: Files, Directories & CLI (Q1-Q6)
    1: ("L03", 2, "В macOS/Linux команда ls -a показывает содержимое каталога вместе со скрытыми файлами и папками (имена которых начинаются с точки)."),
    2: ("L03", 3, "Абсолютный путь в Windows начинается с буквы диска и обратной косой черты, например C:\\Users\\student\\Documents\\notes.txt. Остальные варианты — относительные пути."),
    3: ("L03", 4, "Команда copy копирует все файлы, совпадающие с маской *.txt, в каталог backup\\, при этом оригинальные файлы остаются в текущей папке."),
    4: ("L03", 4, "В Windows cmd команда more выводит длинный текстовый файл постранично, чтобы текст не пролистывался сразу за пределы экрана."),
    5: ("L03", 2, "В macOS/Linux команда du -sh выводит суммарный размер каталога (-s, summary) в удобном для чтения формате (-h, human-readable: KB/MB/GB)."),
    6: ("L03", 3, "В Windows утилита attrib управляет атрибутами файла: +r включает «только чтение» (read-only), а +h делает файл скрытым (hidden)."),

    # L04: Spreadsheets & Data Analysis (Q7-Q12)
    7: ("L04", 1, "Функция TRIM() удаляет лишние ведущие, завершающие и двойные пробелы внутри текстовой строки."),
    8: ("L04", 2, "Считаем последовательно: E2 = 120 × 5 = 600; F2 = 600 × 20% = 120; G2 = 600 − 120 = 480."),
    9: ("L04", 0, "Разное написание одного товара разбивает одну категорию на три отдельные группы при подсчёте и группировке. Унифицировать написание помогает инструмент Find and Replace."),
    10: ("L04", 4, "Легенда нужна только тогда, когда на диаграмме показано более одного ряда данных (series), чтобы различать их. Для одного ряда достаточно заголовка."),
    11: ("L04", 2, "Дубликаты строк не вызывают ошибок Excel, но каждый дубликат повторно учитывается в расчётах — все суммы становятся завышенными без предупреждения."),
    12: ("L04", 4, "Если выделить и отсортировать только один столбец таблицы, переместятся лишь значения в этом столбце, и привязка дат к остальным данным каждой строки нарушится."),

    # L05: Databases & SQL (Q13-Q18)
    13: ("L05", 1, "В реляционной базе данных одна строка (кортеж/запись) представляет один конкретный объект сущности — одного студента."),
    14: ("L05", 1, "При связи 1:N внешний ключ (foreign key) всегда размещается в таблице на стороне «многие» — то есть students.group_id, ссылаясь на groups.group_id."),
    15: ("L05", 2, "Значение 150 нарушает ограничение целостности CHECK (grade BETWEEN 0 AND 100), поэтому СУБД отклонит команду UPDATE и старые оценки не изменятся."),
    16: ("L05", 2, "Ключевое слово DISTINCT оставляет только уникальные значения. В таблице enrollments встречаются значения course_id: 1, 2 и 3 — всего 3 строки."),
    17: ("L05", 3, "Фильтр WHERE course_id = 2 оставляет строки (1, 88), (2, 81), (4, 73), (5, 91). Сортировка ORDER BY grade DESC и LIMIT 2 возвращают две лучшие оценки: (5, 91) и (1, 88)."),
    18: ("L05", 3, "INNER JOIN (или просто JOIN) возвращает только те строки, для которых нашлось совпадение по условию ON в обеих таблицах."),

    # L06: Number Systems (Q19-Q24)
    19: ("L06", 1, "В шестнадцатеричной системе: A = 10, B = 11, C = 12, D = 13, E = 14, F = 15."),
    20: ("L06", 3, "Префикс 0x обозначает шестнадцатеричные (hex) числа (0b — двоичные, 0o — восьмеричные)."),
    21: ("L06", 2, "Одна hex-цифра кодирует 4 бита (тетраду/ниббл), поэтому один байт (8 бит) записывается ровно двумя hex-цифрами."),
    22: ("L06", 4, "Основания 8 и 16 не являются степенями друг друга, но оба — степени двойки: 1 восьмеричная цифра = 3 бита, 1 hex-цифра = 4 бита. Поэтому двоичная система служит удобным мостом."),
    23: ("L06", 0, "13₁₀: 13÷2=6 (ост.1), 6÷2=3 (ост.0), 3÷2=1 (ост.1), 1÷2=0 (ост.1). Снизу вверх получаем 1101₂, а 1011₂ (11₁₀) получается, если прочитать остатки сверху вниз."),
    24: ("L06", 0, "Без указания основания запись 101 неоднозначна: 101₂ = 5₁₀, 101₁₀ = 101₁₀, а 101₁₆ = 257₁₀."),

    # L07: Number System Arithmetic & Encoding (Q25-Q30)
    25: ("L07", 4, "В двоичной системе 1 + 1 + 1 = 3₁₀ = 11₂: в текущий разряд записывается 1 и в старший переносится 1."),
    26: ("L07", 1, "Утилита file определяет реальный формат файла по его магическим числам (сигнатуре в первых байтах), а не по расширению в имени."),
    27: ("L07", 3, "В таблице ASCII коды цифр '0'–'9' находятся в диапазоне 0x30–0x39 (48–57 в десятичной). Заглавные буквы начинаются с 0x41 ('A'), строчные — с 0x61 ('a')."),
    28: ("L07", 3, "Последовательности %3C и %3E — это percent-кодирование (URL encoding) символов '<' и '>'."),
    29: ("L07", 3, "40 hex-символов = 160 бит — это фиксированная длина хеша SHA-1 (MD5 даёт 32 символа / 128 бит, SHA-256 — 64 символа / 256 бит)."),
    30: ("L07", 0, "Без флага -n команда echo добавляет в конец символ перевода строки (0x0A), который тоже попадает в кодируемые байты Base64 и меняет результат (добавляется Cg==)."),

    # L08: Computer Networks, Protocols & IP Addressing (Q31-Q37)
    31: ("L08", 4, "Типичный домашний Wi-Fi-роутер объединяет в одном корпусе маршрутизатор (router), коммутатор (switch) и беспроводную точку доступа (AP), а часто ещё и модем."),
    32: ("L08", 4, "Инкапсуляция (encapsulation) — процесс добавления служебного заголовка на каждом уровне сетевой модели при спуске данных сверху вниз к физической среде передачи."),
    33: ("L08", 0, "Иерархия «ядро → здание → этаж → ПК» — классическая древовидная топология (Tree, или расширенная звезда)."),
    34: ("L08", 0, "Хост 192.168.1.10/24 принадлежит сети 192.168.1.0, а получатель 10.0.0.5 находится в другой сети, поэтому пакет сначала отправляется на шлюз по умолчанию (default gateway / маршрутизатор)."),
    35: ("L08", 0, "Адрес IPv4 имеет длину 32 бита и записывается в виде четырёх десятичных октетов от 0 до 255 через точку (например, 192.168.1.10)."),
    36: ("L08", 3, "TCP ориентирован на надёжность (подтверждения, порядок доставки, контроль ошибок), а UDP жертвует проверками ради минимальных задержек и высокой скорости."),
    37: ("L08", 1, "Разбиение сети на подсети (subnetting) помогает изолировать отделы, повысить безопасность и ограничить размер широковещательных доменов (broadcast traffic)."),

    # L09: Cybersecurity & Traffic Analysis (Q38-Q43)
    38: ("L09", 0, "Политики ИБ, регламенты доступа, обучение персонала и план реагирования на инциденты — это организационные меры защиты."),
    39: ("L09", 1, "Необновлённый (unpatched) RDP-сервер — это уязвимость (Vulnerability). Группировка вымогателей — угроза (Threat), а простой — ущерб (Impact)."),
    40: ("L09", 1, "При ARP-спуфинге злоумышленник рассылает ложные ARP-ответы, привязывая IP-адрес шлюза к своему MAC-адресу, из-за чего трафик жертвы идёт через него (MITM)."),
    41: ("L09", 0, "Шесть функций NIST CSF 2.0: Govern, Identify, Protect, Detect, Respond, Recover (функция Govern добавлена в версии 2.0)."),
    42: ("L09", 4, "Сниффер видит заголовки нижних уровней (MAC, IP, TCP) у обоих запросов, но полезная нагрузка (содержимое) читаема только у незашифрованного HTTP, тогда как HTTPS шифрует данные с помощью TLS."),
    43: ("L09", 3, "Функция Follow → TCP Stream в Wireshark собирает все пакеты выбранного TCP-соединения и отображает переписку клиента и сервера в удобном текстовом виде."),

    # L10: Web Technologies, Security & E-mail (Q44-Q50)
    44: ("L10", 4, "CSS (Cascading Style Sheets) отвечает за визуальное оформление веб-страницы: цвета, шрифты, отступы и макет (layout). HTML задаёт структуру, JavaScript — поведение."),
    45: ("L10", 1, "Ширина экрана 500 px попадает под медиазапрос @media (max-width: 600px), который меняет flex-direction на column — карточки выстраиваются друг под другом."),
    46: ("L10", 1, "Метод document.getElementById() принимает имя id без символа # — нужно писать getElementById(\"menu\"). Символ # используется в querySelector(\"#menu\")."),
    47: ("L10", 2, "DOM (Document Object Model) — программное представление веб-страницы в виде дерева объектов, к которым JavaScript может обращаться и динамически изменять их."),
    48: ("L10", 2, "OWASP Top 10 — общепризнанный список десяти наиболее критических рисков безопасности веб-приложений."),
    49: ("L10", 0, "В редакции OWASP Top 10 (2025) впервые появились две категории: A03 Software Supply Chain Failures и A10 Mishandling of Exceptional Conditions."),
    50: ("L10", 2, "SMTP (Simple Mail Transfer Protocol) используется для отправки почты от клиента к серверу и пересылки писем между почтовыми серверами (IMAP и POP3 — для получения)."),
}


def extract_media_and_parse(docx_path: Path, asset_subdir: str, skip_first: bool, expected_q: int, expected_imgs: int) -> list[dict]:
    out_img_dir = ASSETS_DIR / asset_subdir
    if out_img_dir.exists():
        shutil.rmtree(out_img_dir)
    out_img_dir.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(docx_path) as z:
        # 1. Extract all embedded images
        media_names = sorted(n for n in z.namelist() if n.startswith("word/media/"))
        for name in media_names:
            target = out_img_dir / Path(name).name
            target.write_bytes(z.read(name))

        # 2. Map rId -> media filename
        rels: dict[str, str] = {}
        rels_xml = ET.fromstring(z.read("word/_rels/document.xml.rels"))
        for rel in rels_xml:
            rid = rel.attrib.get("Id")
            tgt = rel.attrib.get("Target")
            if rid and tgt:
                rels[rid] = tgt

        # 3. Parse paragraphs in document order
        doc_xml = ET.fromstring(z.read("word/document.xml"))
        body = doc_xml.find("w:body", NS)
        assert body is not None, f"Missing w:body in {docx_path}"

        paragraphs: list[tuple[str, list[str]]] = []
        for p in body.findall("w:p", NS):
            parts: list[str] = []
            images: list[str] = []
            for elem in p.iter():
                if elem.tag == W_T:
                    parts.append(elem.text or "")
                elif elem.tag == W_BR:
                    parts.append("\n")
                elif elem.tag == W_TAB:
                    parts.append("\t")
                elif elem.tag == A_BLIP:
                    emb = elem.attrib.get(R_EMBED)
                    if emb and emb in rels:
                        images.append(Path(rels[emb]).name)
            text = "".join(parts)
            if text.strip() or images:
                paragraphs.append((text, images))

    if skip_first:
        paragraphs = paragraphs[1:]

    expected_paras = expected_q * 6
    assert len(paragraphs) == expected_paras, (
        f"{docx_path.name}: expected {expected_paras} non-empty paragraphs, got {len(paragraphs)}"
    )

    items: list[dict] = []
    used_images: set[str] = set()
    for i in range(0, len(paragraphs), 6):
        q_raw, q_imgs = paragraphs[i]
        opt_raws = [paragraphs[i + j][0] for j in range(1, 6)]

        # Split prompt vs optional code block on first newline
        if "\n" in q_raw:
            first_line, rest = q_raw.split("\n", 1)
        else:
            first_line, rest = q_raw, ""

        q_text = LEADING_NUM_RE.sub("", first_line.replace("\u00a0", " ").strip())
        code_text = rest.replace("\u00a0", " ").strip("\r\n ")

        options = [OPTION_PREFIX_RE.sub("", o.replace("\u00a0", " ").strip()) for o in opt_raws]
        assert len(q_text) > 0, f"Empty question at block {i // 6 + 1}"
        assert all(len(o) > 0 for o in options), f"Empty option at block {i // 6 + 1}"
        assert len(q_imgs) <= 1, f"Multiple images in block {i // 6 + 1}: {q_imgs}"

        item: dict = {
            "question": q_text,
            "options": options,
        }
        if code_text:
            item["code"] = code_text
        if q_imgs:
            img_name = q_imgs[0]
            used_images.add(img_name)
            item["image"] = f"assets/{asset_subdir}/{img_name}"
        items.append(item)

    assert len(used_images) == expected_imgs, (
        f"{docx_path.name}: expected {expected_imgs} images referenced, got {len(used_images)}"
    )
    return items


def attach_meta(
    items: list[dict],
    meta: dict[int, tuple[str, int, str]],
    ru_map: dict[int, tuple[str, list[str]]],
    id_prefix: str,
) -> list[dict]:
    assert len(items) == len(meta), f"Meta count mismatch: {len(items)} items vs {len(meta)} meta entries"
    assert len(items) == len(ru_map), f"RU translation count mismatch: {len(items)} items vs {len(ru_map)} entries"
    out: list[dict] = []
    for idx, raw in enumerate(items, start=1):
        topic, correct, explanation = meta[idx]
        q_ru, opts_ru = ru_map[idx]
        assert 0 <= correct < len(raw["options"]), f"{id_prefix}{idx}: invalid correct={correct}"
        assert explanation.strip(), f"{id_prefix}{idx}: empty explanation"
        assert len(opts_ru) == len(raw["options"]), f"{id_prefix}{idx}: options_ru length mismatch"
        q_obj: dict = {
            "id": f"{id_prefix}{idx:0{2 if len(items) < 100 else 3}d}",
            "topic": topic,
            "question": raw["question"],
            "question_ru": q_ru,
        }
        if "image" in raw:
            q_obj["image"] = raw["image"]
        if "code" in raw:
            q_obj["code"] = raw["code"]
        q_obj["options"] = raw["options"]
        q_obj["options_ru"] = opts_ru
        q_obj["correct"] = correct
        q_obj["explanation"] = explanation
        out.append(q_obj)
    return out


def validate_output(quiz_json_path: Path, expected_count: int, expected_imgs: int) -> None:
    data = json.loads(quiz_json_path.read_text(encoding="utf-8"))
    qs = data["questions"]
    assert len(qs) == expected_count, f"{quiz_json_path.name}: expected {expected_count} questions, got {len(qs)}"
    seen_ids: set[str] = set()
    referenced_imgs: set[Path] = set()
    for q in qs:
        assert q["id"] not in seen_ids, f"Duplicate id: {q['id']}"
        seen_ids.add(q["id"])
        assert q["topic"] in {f"L{n:02d}" for n in range(3, 11)}, f"Bad topic: {q['topic']}"
        assert isinstance(q["question"], str) and q["question"].strip()
        assert isinstance(q["question_ru"], str) and q["question_ru"].strip(), f"{q['id']}: empty question_ru"
        assert CYRILLIC_RE.search(q["question_ru"]), f"{q['id']}: question_ru has no Cyrillic characters"
        assert isinstance(q["options"], list) and len(q["options"]) == 5
        assert all(isinstance(o, str) and o.strip() for o in q["options"])
        assert isinstance(q["options_ru"], list) and len(q["options_ru"]) == len(q["options"]) == 5, (
            f"{q['id']}: bad options_ru length"
        )
        assert all(isinstance(o, str) and o.strip() for o in q["options_ru"]), f"{q['id']}: empty option_ru"
        assert isinstance(q["correct"], int) and 0 <= q["correct"] <= 4
        assert isinstance(q["explanation"], str) and q["explanation"].strip()
        if "code" in q:
            assert isinstance(q["code"], str) and q["code"].strip()
        if "image" in q:
            img_path = QUIZ_DIR / q["image"]
            assert img_path.is_file() and img_path.stat().st_size > 0, f"Missing/empty image: {img_path}"
            referenced_imgs.add(img_path)
    assert len(referenced_imgs) == expected_imgs, (
        f"{quiz_json_path.name}: expected {expected_imgs} images, found {len(referenced_imgs)}"
    )


def main() -> int:
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    prep_items = extract_media_and_parse(
        ROOT_DIR / "Mock_ICT_exam_preparation_questions.docx",
        asset_subdir="prep50",
        skip_first=True,
        expected_q=50,
        expected_imgs=3,
    )
    prep_questions = attach_meta(prep_items, PREP_META, PREP_RU, "prep-q")
    prep_out = DATA_DIR / "mock-prep.json"
    prep_out.write_text(
        json.dumps(
            {
                "id": "prep50",
                "title": "Mock ICT Exam Preparation Questions",
                "source": "Mock_ICT_exam_preparation_questions.docx",
                "questions": prep_questions,
            },
            ensure_ascii=False,
            indent=2,
        )
        + "\n",
        encoding="utf-8",
    )

    mock_items = extract_media_and_parse(
        ROOT_DIR / "ICT exam mock questions.docx",
        asset_subdir="mock100",
        skip_first=False,
        expected_q=100,
        expected_imgs=15,
    )
    mock_questions = attach_meta(mock_items, MOCK_META, MOCK_RU, "mock-q")
    mock_out = DATA_DIR / "mock-exam.json"
    mock_out.write_text(
        json.dumps(
            {
                "id": "mock100",
                "title": "ICT Exam Mock Questions",
                "source": "ICT exam mock questions.docx",
                "questions": mock_questions,
            },
            ensure_ascii=False,
            indent=2,
        )
        + "\n",
        encoding="utf-8",
    )

    validate_output(prep_out, 50, 3)
    validate_output(mock_out, 100, 15)

    # Confirm no extra unreferenced assets exist
    all_asset_files = {p for p in ASSETS_DIR.rglob("*") if p.is_file()}
    assert len(all_asset_files) == 18, f"Expected 18 total asset files, got {len(all_asset_files)}"

    # Summary by topic
    combined = prep_questions + mock_questions
    counts: dict[str, int] = {}
    for q in combined:
        counts[q["topic"]] = counts.get(q["topic"], 0) + 1
    print("Build & validation OK:")
    print(f"  {prep_out.relative_to(ROOT_DIR)}: {len(prep_questions)} questions, 3 images")
    print(f"  {mock_out.relative_to(ROOT_DIR)}: {len(mock_questions)} questions, 15 images")
    print("  Topics distribution:", dict(sorted(counts.items())))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
