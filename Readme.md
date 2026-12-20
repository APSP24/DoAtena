## DoAtena (Bulk Japanese Postcard Address Generator)

A lightweight Windows desktop utility for generating printable Japanese postcard (Hagaki) address PDFs in bulk directly from an Excel spreadsheet.
- **App Name:** DoAtena (Bulk Japanese Postcard Address Generator)
- **Developer / Copyright:** APSP24
- **Initial Release:** January 2, 2015
- **Platform:** Windows Desktop Application (.exe)
- **Contact:** https://apsp24.net/sw/mail

> [!NOTE]
> **About Japanese Postcard (Hagaki) Formatting:**
> - Specifically designed for standard Japanese postcards (Hagaki, 100 × 148 mm).
> - Automatically formats addresses in a traditional Japanese vertical layout (Tategaki).
> - Includes dedicated spacing for 7-digit Japanese postal codes.

## System Requirements

- **OS:** Windows 11 or Windows 10
- **Runtime:** Microsoft .NET Framework 4.8
- **Software:** Microsoft Excel (must be installed locally)
- **Hardware:** A configured printer driver that supports Japanese postcard (Hagaki) paper sizes

## Who Is This For?

- Anyone sending New Year's cards (Nengajo), greeting cards, or business mail in Japan who wants a quick, hassle-free way to format and print vertical addresses in bulk.

## Key Features

- Traditional Vertical Layout: Automatically formats Japanese addresses vertically to match standard Hagaki conventions.
- Business & Personal Support: Handles address formatting for both companies (including department/title placement) and individuals.
- Bulk Processing: Generates up to 100 addresses in a single batch.
- Clean & Intuitive: Simple, straightforward interface with zero learning curve.
- Fully Portable: No installation required and leaves no footprint in the Windows Registry—run it straight from a USB flash drive.

## How to Use

1. Launch `DoAtena.exe`.
2. Load your data by entering the file path to the included `Data.xlsx` template:
> [!TIP]
> - Double-click the input field to browse for the file, or simply drag and drop `Data.xlsx` directly into the box.
3. Click the **"Execute"** button.
4. Your generated address PDFs will be saved to an `Output` folder automatically created in the same directory as the app.
5. When finished, click the **"×"** button in the top-right corner to exit.

> [!WARNING]
> - This app relies on your printer's paper size definitions and will not work if your default printer does not support Japanese postcard (Hagaki) dimensions.
> - If you are using a non-Japanese Windows environment or printer driver, ensure that Hagaki (100 × 148 mm) is available in your printer's paper settings, and set that printer as your default Windows printer before running the app.

## Installation

Simply extract and move the `DoAtena` folder anywhere on your PC or USB drive.

## Uninstallation

1. Ensure `DoAtena.exe` is closed.
2. Delete the `DoAtena` folder.

## Changelog


### v2.2 (2026-12-19)

- Updated Excel reference libraries and internal dependencies.

### v2.1 (2023-10-05)

- Improved recipient-type handling and pre-execution validation checks.

### v1.1 (2023-09-13)

- Updated application name, UI layout, target .NET framework, and paper-size detection logic.

### v1.0 (2015-01-02)

- Initial release.

## License

This project is licensed under the MIT License - see the [LICENSE](./LICENSE) file for details.
