
# GSM Gateway

Automated GSM call forwarding management system based on a predefined schedule stored in an Excel spreadsheet.

## Overview

GSM Gateway is a Python-based application designed to automate the management of GSM call forwarding using a cellular modem connected to a Raspberry Pi.

The system periodically reads a schedule from an Excel file and determines whether call forwarding should be active. Based on the current date and time, it automatically enables forwarding to the designated phone number or disables it when no active schedule entry exists.

The application consists of two main components:

- **GSM Forwarder** – communicates with the GSM modem through a serial interface using AT commands and manages call forwarding.
- **Web Interface** – a Flask-based application that provides schedule management, file upload/download functionality and real-time forwarding status information.

The schedule can be updated through the web interface without modifying the Python scripts.

## Hardware Compatibility

Developed and tested on the following hardware:

- Raspberry Pi 5 (8 GB RAM), should work fine on x86 cpus aswell
- SIM7600E-H 4G USB Dongle

Other GSM/LTE modems supporting the `AT+CCFC` call forwarding command may be compatible, but have not been tested.

## System Architecture

The system consists of three main elements:

1. **Raspberry Pi** – hosts the application and provides the operating environment.
2. **GSM Modem** – handles incoming GSM calls and executes call forwarding commands.
3. **Excel Schedule** – stores forwarding time windows, contact names and destination phone numbers. This format was chosen by the operators (excel geniuses ;)).

The GSM Forwarder and Web Interface operate independently and share the same `schedule.xlsx` file.

## Project Structure

```text
GSM-Gateway/
│
├── gsm_forwarder_xlsx.py    # GSM forwarding controller
├── app.py                   # Flask web application
├── schedule.xlsx            # Forwarding schedule
│
├── templates/
│   └── index.html           # Web interface
│
└── static/
    ├── app.js               # Frontend logic
    ├── style.css            # Interface styling
    ├── logokp.jpg           # Branding
    └── kplogoicon.jpg       # Browser favicon
```

## Requirements

- Python 3.7+
- Raspberry Pi OS or another compatible Linux distribution (currently running ubuntu server 26.10 arm64)
- GSM modem supporting standard AT commands
- Serial interface access to the modem (usb and such)

### Python Dependencies

```bash
pip install pyserial openpyxl pytz flask
```

## Configuration

The main configuration parameters are located at the beginning of `gsm_forwarder_xlsx.py`.

```python
PORT = "/dev/serial/by-id/usb-SimTech__Incorporated_SimTech__Incorporated_0123456789ABCDEF-if04-port0"
BAUD = 115200
CHECK_INTERVAL = 60
LOCAL_TZ = pytz.timezone("Europe/Warsaw")
```

The serial port uses a persistent device identifier rather than a dynamically assigned `/dev/ttyUSB*` path.

The Excel schedule is loaded from the same directory as the Python script.

## Excel Schedule Structure

The `schedule.xlsx` file contains two worksheets.

### 1. Schedule

The first worksheet contains the forwarding schedule.

The required column structure is:

| Column | Header | Description |
|---|---|---|
| A | start_date | Forwarding start date |
| B | end_date | Forwarding end date |
| C | start_time | Forwarding start time |
| D | end_time | Forwarding end time |
| E | name | Contact name |
| F | number | Destination phone number |

Example:

| start_date | end_date | start_time | end_time | name | number |
|---|---|---|---|---|---|
| 2026-12-20 | 2026-12-20 | 08:00 | 16:00 | Operator 1 | 123456789 |

Dates and times should be stored as Excel date/time values.

### 2. Contacts

The optional `contacts` worksheet provides a contact directory.

| name | number |
|---|---|
| Operator 1 | 123456789 |
| Operator 2 | 987654321 |

If a valid phone number is not provided in the schedule, the application attempts to retrieve it from the `contacts` worksheet using the contact name.

Phone numbers must contain nine digits, optionally prefixed with `+48`.

Invalid schedule entries are skipped.

## GSM Forwarding Logic

The GSM Forwarder executes the following operations in a continuous loop:

1. Establishes a serial connection with the GSM modem.
2. Initializes modem communication using AT commands.
3. Loads the current Excel schedule.
4. Determines whether the current date and time fall within an active forwarding window.
5. Enables, changes or disables call forwarding when necessary.
6. Repeats the process every x seconds.

### AT Commands

The application uses the following AT commands:

| Command | Purpose |
|---|---|
| `AT` | Check modem communication |
| `ATE0` | Disable command echo |
| `AT+CLIP=1` | Enable caller ID presentation |
| `AT+CCFC=0,3,"NUMBER",145` | Register unconditional call forwarding |
| `AT+CCFC=0,0` | Disable unconditional call forwarding |

The application remembers the last configured forwarding number to avoid sending redundant commands.

If serial communication fails, the application closes the connection and attempts to reconnect.

## Web Interface

The Flask application provides a browser-based interface for managing the forwarding schedule.

Available functionality:

- Display the currently active forwarding entry.
- Display the next scheduled forwarding entry.
- Upload a new Excel schedule.
- Download the currently stored schedule.
- Validate the uploaded Excel file structure.

### Starting the Web Interface

```bash
python3 app.py
```

The application listens on:

```text
0.0.0.0:8080
```

The interface can be accessed through a web browser using the Raspberry Pi IP address:

```text
http://<RASPBERRY_PI_IP>:8080
```

### API Endpoints

| Endpoint | Method | Description |
|---|---|---|
| `/` | GET | Web interface |
| `/status` | GET | Current and next forwarding status |
| `/upload` | POST | Upload a new Excel schedule |
| `/download` | GET | Download the current schedule |

The `/status` endpoint returns JSON containing information about the active and next scheduled forwarding entries.

The `/upload` endpoint accepts `.xlsx` files and validates their header structure before replacing the existing schedule.

## Logging

The GSM Forwarder uses Python's built-in logging module.

Log entries include:

- Application startup.
- Serial connection status.
- AT commands and modem responses.
- Active forwarding configuration.
- Schedule processing information.
- Communication errors.

Logs are written to standard output and can be collected by systemd when the application is run as a service.

## Timezone

All schedule entries are interpreted using the `Europe/Warsaw` timezone.

The system uses local timezone-aware datetime objects when evaluating forwarding windows.

## Installation and Execution

Install the required dependencies:

```bash
pip install pyserial openpyxl pytz flask
```

Configure the serial port in `gsm_forwarder_xlsx.py` and prepare the `schedule.xlsx` file.

Start the GSM forwarding controller:

```bash
python3 gsm_forwarder_xlsx.py
```

In a separate terminal, start the web interface:

```bash
python3 app.py
```

Both components must be running for the complete system functionality.

In my case this is all configured using systemd services which automatically start on boot and log everything in journalctl.

## Security Considerations

The Flask application currently does not implement authentication or authorization. Because it is running in a sctrict LAN without internet access. Please be cautious as this server configuration is **NOT** secure.


## License

This project is licensed under the MIT License.

