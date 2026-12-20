#!/usr/bin/env python3

import serial
import subprocess
import time
import datetime
import pytz
import os
import logging
import sys
import re
from openpyxl import load_workbook


PORT = "/dev/serial/by-id/usb-SimTech__Incorporated_SimTech__Incorporated_0123456789ABCDEF-if04-port0"
BAUD = 115200

# This error handling solution is temporary due to an unknown USB protocol error
MAX_PORT_ERRORS = 10
port_error_count = 0


SCHEDULE_CHECK_INTERVAL = 120
SMS_CHECK_INTERVAL = 160
HEARTBEAT_INTERVAL = 600

LOCAL_TZ = pytz.timezone("Europe/Warsaw")

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
XLSX_FILE = os.path.join(SCRIPT_DIR, "schedule.xlsx")

PHONE_REGEX = re.compile(r"^(?:\+48)?\d{9}$")


logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    stream=sys.stdout,
)

log = logging.getLogger("gsm-forwarder")


def open_modem():
    try:
        ser = serial.Serial(PORT, BAUD, timeout=2)
        log.info("Polaczono z modemem")
        return ser

    except Exception as e:
        log.error("Nie mozna otworzyc portu: %s", e)
        return None


def send_at(ser, cmd, timeout=10, log_cmd=False):
    try:
        ser.reset_input_buffer()
    except Exception:
        pass

    ser.write((cmd + "\r").encode())

    response = ""
    start = time.time()

    while True:
        chunk = ser.read_all().decode(errors="ignore")

        if chunk:
            response += chunk

        if (
            "\r\nOK\r\n" in response
            or response.strip().endswith("OK")
        ):
            break

        if (
            "ERROR" in response
            or "+CME ERROR" in response
            or "+CMS ERROR" in response
        ):
            break

        if time.time() - start > timeout:
            break

        time.sleep(0.1)

    response = response.strip()

    if log_cmd:
        log.info("AT> %s | %s", cmd, response)

    return response


def enable_forwarding(ser, number):
    log.info("Ustawiam przekierowanie rozmow na %s", number)

    resp = send_at(
        ser,
        f'AT+CCFC=0,3,"{number}",145',
        timeout=15,
        log_cmd=True
    )

    if "OK" not in resp:
        raise RuntimeError(
            f"Nie udalo sie ustawic przekierowania: {repr(resp)}"
        )


def disable_forwarding(ser):
    log.info("Wylaczam przekierowanie rozmow")

    resp = send_at(
        ser,
        "AT+CCFC=0,0",
        timeout=15,
        log_cmd=True
    )

    if "OK" not in resp:
        raise RuntimeError(
            f"Nie udalo sie wylaczyc przekierowania: {repr(resp)}"
        )


def gsm_sanitize(text):
    replacements = {
        "ą": "a",
        "ć": "c",
        "ę": "e",
        "ł": "l",
        "ń": "n",
        "ó": "o",
        "ś": "s",
        "ź": "z",
        "ż": "z",
        "Ą": "A",
        "Ć": "C",
        "Ę": "E",
        "Ł": "L",
        "Ń": "N",
        "Ó": "O",
        "Ś": "S",
        "Ź": "Z",
        "Ż": "Z",
    }

    for pl, ascii_char in replacements.items():
        text = text.replace(pl, ascii_char)

    return text


def is_ucs2_hex(s):
    if len(s) % 4 != 0:
        return False

    return all(
        c in "0123456789ABCDEFabcdef"
        for c in s
    )


def decode_ucs2(hex_string):
    try:
        return bytes.fromhex(hex_string).decode("utf-16-be")

    except Exception:
        return hex_string


def send_sms(ser, number, text):
    try:
        clean = gsm_sanitize(text)

        parts = []
        max_len = 150

        while len(clean) > max_len:
            parts.append(clean[:max_len])
            clean = clean[max_len:]

        parts.append(clean)

        for idx, part in enumerate(parts, start=1):

            if len(parts) > 1:
                part = f"({idx}/{len(parts)}) {part}"

            log.info(
                "Wysylam SMS czesc %d/%d na %s",
                idx,
                len(parts),
                number
            )

            ser.write(
                f'AT+CMGS="{number}"\r'.encode()
            )

            buffer = ""
            start = time.time()

            while ">" not in buffer:
                buffer += ser.read_all().decode(
                    errors="ignore"
                )

                if time.time() - start > 5:
                    log.error(
                        "Timeout oczekiwania na >"
                    )
                    return False

                time.sleep(0.1)

            ser.write(
                part.encode(
                    "ascii",
                    errors="ignore"
                ) + b"\x1A"
            )

            response = ""
            start = time.time()

            while True:
                response += ser.read_all().decode(
                    errors="ignore"
                )

                if "+CMGS:" in response and "OK" in response:
                    break

                if (
                    "ERROR" in response
                    or "+CMS ERROR" in response
                ):
                    log.error(
                        "Blad wysylki SMS: %s",
                        response.strip()
                    )
                    return False

                if time.time() - start > 15:
                    log.error(
                        "Timeout potwierdzenia SMS"
                    )
                    return False

                time.sleep(0.2)

        log.info("SMS wyslany poprawnie")
        return True

    except Exception as e:
        log.error(
            "Wyjatek przy wysylaniu SMS: %s",
            e
        )
        return False


def process_all_sms(ser, forward_number):
    resp = send_at(
        ser,
        'AT+CMGL="ALL"'
    )

    if "+CMGL:" not in resp:
        return

    blocks = resp.split("+CMGL:")

    for block in blocks[1:]:
        lines = [
            line.strip()
            for line in block.splitlines()
            if line.strip()
        ]

        if not lines:
            continue

        header = lines[0]
        body = lines[1] if len(lines) > 1 else ""

        parts = header.split(",")

        index = parts[0].strip()
        status = parts[1].replace('"', '').strip()

        sender_match = re.search(
            r'"([^"]+)"',
            header
        )

        if not sender_match:
            continue

        sender = sender_match.group(1)

        if is_ucs2_hex(sender):
            sender = decode_ucs2(sender)

        if is_ucs2_hex(body):
            body = decode_ucs2(body)

        log.info(
            "SMS idx=%s status=%s od %s: %s",
            index,
            status,
            sender,
            body
        )

        if not forward_number:
            continue

        forward_text = (
            f"FWD from {sender}:\n{body}"
        )

        success = send_sms(
            ser,
            forward_number,
            forward_text
        )

        if success:
            send_at(
                ser,
                f"AT+CMGD={index}"
            )

            log.info(
                "SMS idx=%s usuniety po przekierowaniu",
                index
            )

        else:
            log.warning(
                "Nie udalo sie przekierowac SMS idx=%s - ponowie probe",
                index
            )


def load_schedule():
    MAX_SCHEDULE_ROWS = 5000

    if not os.path.exists(XLSX_FILE):
        log.error("Nie znaleziono pliku harmonogramu: %s", XLSX_FILE)
        return None

    wb = None

    try:
        wb = load_workbook(
            XLSX_FILE,
            data_only=True,
            read_only=False
        )

        if "schedule" not in wb.sheetnames:
            raise ValueError("Brak arkusza 'schedule' w pliku Excel")

        ws = wb["schedule"]

        # Maksymalnie 5000 wierszy danych + nagłówek.
        if ws.max_row > MAX_SCHEDULE_ROWS + 1:
            raise ValueError(
                f"Podejrzany zakres arkusza: {ws.max_row} wierszy. "
                f"Limit: {MAX_SCHEDULE_ROWS + 1}"
            )

        if ws.max_column < 6:
            raise ValueError(
                f"Arkusz ma tylko {ws.max_column} kolumn. "
                "Wymagane są kolumny A-F."
            )

        schedule = []

        for row_number, row in enumerate(
            ws.iter_rows(
                min_row=2,
                max_row=ws.max_row,
                min_col=1,
                max_col=6,
                values_only=True
            ),
            start=2
        ):
            # Całkowicie pusty wiersz pomijamy.
            if not any(value is not None and value != "" for value in row):
                continue

            sd, ed, st, et, _, num = row

            if not all(value is not None and value != ""
                       for value in (sd, ed, st, et, num)):
                raise ValueError(
                    f"Niekompletny wpis w wierszu {row_number}"
                )

            if not isinstance(sd, datetime.date):
                raise ValueError(f"Nieprawidłowa data początkowa w wierszu {row_number}")

            if not isinstance(ed, datetime.date):
                raise ValueError(f"Nieprawidłowa data końcowa w wierszu {row_number}")

            if not isinstance(st, datetime.time):
                raise ValueError(f"Nieprawidłowa godzina początkowa w wierszu {row_number}")

            if not isinstance(et, datetime.time):
                raise ValueError(f"Nieprawidłowa godzina końcowa w wierszu {row_number}")

            number = str(num).strip()

            if not PHONE_REGEX.fullmatch(number):
                raise ValueError(
                    f"Nieprawidłowy numer telefonu w wierszu {row_number}"
                )

            start = LOCAL_TZ.localize(
                datetime.datetime.combine(sd, st)
            )

            end = LOCAL_TZ.localize(
                datetime.datetime.combine(ed, et)
            )

            if end < start:
                raise ValueError(
                    f"Data końcowa jest wcześniejsza od początkowej "
                    f"w wierszu {row_number}"
                )

            schedule.append((start, end, number))

        log.info(
            "Harmonogram wczytany poprawnie: %d wpisów",
            len(schedule)
        )

        return schedule

    except Exception as e:
        log.error("Nie udało się wczytać harmonogramu: %s", e)
        return None

    finally:
        if wb is not None:
            wb.close()


def find_active_forward(schedule):
    now = datetime.datetime.now(LOCAL_TZ)

    for start, end, number in schedule:
        if start <= now <= end:
            return number

    return None


def main():
    global port_error_count

    ser = None
    last_number = None
    last_schedule_check = 0
    last_log_time = 0

    while True:

        # -------------------------------------------------
        # POLACZENIE Z MODEMEM
        # -------------------------------------------------

        if ser is None or not ser.is_open:

            ser = open_modem()
            last_number = None

            if ser:
                port_error_count = 0

                send_at(ser, "AT")
                send_at(ser, "ATE0")
                send_at(ser, "AT+CLIP=1")
                send_at(ser, "AT+CMGF=1")

                send_at(
                    ser,
                    'AT+CSCS="GSM"',
                    log_cmd=True
                )

                send_at(
                    ser,
                    'AT+CPMS="ME","ME","ME"',
                    log_cmd=True
                )

                # -----------------------------------------
                # SYNCHRONIZACJA STANU PRZEKIEROWANIA
                # -----------------------------------------

                schedule = load_schedule()

                if schedule is None:
                    log.error(
                        "START | Nieprawidłowy harmonogram. "
                        "Nie zmieniam stanu przekierowania."
                    )

                else:
                    number = find_active_forward(schedule)

                    if number:
                        enable_forwarding(ser, number)
                        last_number = number

                        log.info(
                            "START | Aktywne przekierowanie: %s",
                            last_number
                        )

                    else:
                        disable_forwarding(ser)
                        last_number = None

                        log.info(
                            "START | Brak aktywnego przekierowania - "
                            "wyłączono poprzednie"
                        )

                last_schedule_check = time.time()

            else:
                port_error_count += 1

                log.error(
                    "Nie można otworzyć portu (%d/%d)",
                    port_error_count,
                    MAX_PORT_ERRORS
                )

                if port_error_count >= MAX_PORT_ERRORS:

                    log.critical(
                        "10 kolejnych błędów portu USB. "
                        "Restartuję Raspberry PI..."
                    )

                    time.sleep(2)

                    subprocess.run(["sudo", "reboot"])

                    while True:
                        time.sleep(60)

                time.sleep(5)
                continue

        # -------------------------------------------------
        # GLOWNA PETLA
        # -------------------------------------------------

        try:

            # ---------------------------------------------
            # SPRAWDZENIE HARMONOGRAMU
            # ---------------------------------------------

            if (
                time.time() - last_schedule_check
                >= SCHEDULE_CHECK_INTERVAL
            ):

                schedule = load_schedule()

                if schedule is None:
                    log.error(
                        "HARMONOGRAM | Błąd odczytu. "
                        "Zachowuję dotychczasowy stan przekierowania."
                    )

                else:
                    number = find_active_forward(schedule)

                    if number and number != last_number:

                        enable_forwarding(ser, number)
                        last_number = number

                        log.info(
                            "ZMIANA | Aktywne przekierowanie: %s",
                            last_number
                        )

                    elif not number and last_number:

                        disable_forwarding(ser)
                        last_number = None

                        log.info(
                            "ZMIANA | Brak aktywnego przekierowania"
                        )

                last_schedule_check = time.time()

            # ---------------------------------------------
            # HEARTBEAT
            # ---------------------------------------------

            now = time.time()

            if now - last_log_time >= HEARTBEAT_INTERVAL:

                if last_number:
                    log.info(
                        "HEARTBEAT | Aktualne przekierowanie: %s",
                        last_number
                    )
                else:
                    log.info(
                        "HEARTBEAT | Brak aktywnego przekierowania"
                    )

                last_log_time = now

            # ---------------------------------------------
            # OBSLUGA SMS
            # ---------------------------------------------

            if last_number:
                process_all_sms(
                    ser,
                    last_number
                )

        except Exception as e:

            log.exception(
                "Błąd pętli głównej: %s",
                e
            )

            try:
                ser.close()
            except Exception:
                pass

            ser = None

        time.sleep(SMS_CHECK_INTERVAL)

if __name__ == "__main__":
    main()
