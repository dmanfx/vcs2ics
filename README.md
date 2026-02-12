# vcs2ics

A lightweight, zero-dependency Python utility to convert legacy vCalendar (.vcs) files to modern iCalendar (.ics) format with Outlook-friendly formatting and UTC normalization.

## Features

- **Outlook-Friendly Output**: Uses CRLF line endings and 75-octet folding with HTAB, following RFC standards preferred by Microsoft Outlook and other modern clients.
- **Robust Conversion**:
  - `BEGIN:EVENT` -> `BEGIN:VEVENT`
  - `BEGIN:TODO` -> `BEGIN:VTODO`
  - `VERSION:1.0` -> `VERSION:2.0`
  - Normalizes `DCREATED` to `CREATED`.
  - Converts `TZ` and `DAYLIGHT` offsets to UTC "Z" times where possible.
  - Maps `DALARM`, `AALARM`, `MALARM`, and `PALARM` to modern `VALARM` components.
- **Zero Dependencies**: Uses only the Python standard library.
- **Quoted-Printable Support**: Automatically decodes and escapes legacy encodings.

## Installation

No installation required. Just download `vcs2ics.py` and run it with Python 3.

```bash
python vcs2ics.py input.vcs [output.ics]
```

## Usage

If no output path is provided, the script will create a file with the same name but a `.ics` extension.

```bash
# Basic usage
python vcs2ics.py my_appointment.vcs

# Specify output file
python vcs2ics.py legacy_data.vcs converted.ics
```

## Technical Details

The converter performs a best-effort translation of legacy vCalendar 1.0 specific properties. For properties that don't have a direct equivalent in iCalendar 2.0, it prefixes them with `X-VCS-` to preserve metadata during conversion.

Line folding follows the RFC 5545 recommendation (75 octets) and uses `\t` as the continuation character to ensure maximum compatibility with older versions of Outlook.

## License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.
