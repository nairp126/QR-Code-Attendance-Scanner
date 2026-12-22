# QR Code Attendance Scanner

Desktop Python tools that email QR code tickets to participants and mark attendance by scanning them with a webcam.

**Status: closed.** Built in October 2024. No further work is planned.

## Files

- `email_ticket_sender.py`: reads participants from a CSV file, generates PDF tickets and emails them
- `attendance_scanner.py`: scans QR codes and records attendance from an Excel sheet with `Name`, `Email` and `UniqueID` columns

## Known issues

- `requirements.txt` lists standard-library modules such as `tkinter` and `smtplib`, so installing from it is likely to fail.
- `openpyxl`, needed to read and write Excel files, is not listed.

## Running it

Not run for this summary.

```bash
pip install opencv-python pyzbar pandas openpyxl python-dotenv qrcode pillow reportlab
python attendance_scanner.py
```

Put `EMAIL_USER` and `EMAIL_PASS` in a `.env` file. For Gmail, use an app password, and never commit the file.

## License

[MIT + NO CLAUDE (MITNC-1.0)](LICENSE). It excludes Anthropic, PBC, so it is not an OSI-approved open source license.
