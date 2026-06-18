Logical Group Receipt Processor v4

This package was built from your uploaded compile_receipts_excel_not_blank_fix script.

New features:
- Duplicate detection by exact file SHA-256 hash.
- Duplicate detection by receipt identity hash using vendor/date/tax/total/invoice data.
- Local processed receipt database: processed_receipts.db.
- Scan / Review screen before export.
- Include/exclude checkboxes before processing.
- Confidence flags: OK, Review, Duplicate.
- Settings saved in settings.json.
- Backups before every run.
- Run logs saved in logs/.
- Open App Folder and Open Code Editor buttons.
- Cross-platform folder picker:
  - macOS: AppleScript folder picker.
  - Windows: PowerShell folder picker.

macOS install:
1. Unzip this package.
2. Move the folder to a permanent location, for example:
   /Users/gstrench/Documents/Logical Group/Expenses/Receipt Processor App
3. Double-click install_mac.command.
4. If macOS blocks it, right-click install_mac.command, choose Open, then Open.
5. After install, double-click:
   Logical Group Receipt Processor.command

Windows install:
1. Install Python 3.11 or newer from python.org.
   During install, check "Add Python to PATH".
2. Unzip this package.
3. Move the folder to a permanent location, for example:
   C:\Users\YourName\Documents\Receipt Processor App
4. Double-click install_windows.bat.
5. After install, double-click:
   run_windows.bat

How to use:
1. Launch the app.
2. Choose the receipt folder.
3. Choose the export folder.
4. Click Save Settings if you want those folders remembered.
5. Click Scan / Review Receipts.
6. Review the table.
7. Uncheck duplicates or anything you do not want processed.
8. Click Process Selected Receipts.
9. Click Open Output Folder.

Important:
- Duplicate history is stored in processed_receipts.db.
- Do not delete processed_receipts.db unless you intentionally want to clear duplicate history.
- If you want to intentionally process a duplicate, turn off "Skip duplicates by default", save settings, and scan again.


Port fix:
- The app now automatically finds an open port starting at 8765.
- If an old copy is still running, the new copy will start on the next available port.
- On Mac, you can also double-click "Stop Receipt Processor.command" to stop old web server copies.
- On Windows, use "stop_windows.bat".


v5 update:
- Added View / Edit button for every receipt row.
- You can preview the original receipt before export.
- You can manually enter or correct Date, Vendor, Description, Code, Before Tax, PST, GST, Total, Invoice Number, and Notes.
- Saved corrections are stored in processed_receipts.db and reused on future scans of the same file.
- Manual corrections are passed to compile_receipts.py before the Excel workbook is created.
- Scanner now tries stronger text extraction and optional OCR fallback.
- For better scanned PDF/image detection, install Tesseract OCR:
  macOS: brew install tesseract
  Windows: install Tesseract OCR and put tesseract.exe on PATH.

Recommended workflow:
1. Scan / Review Receipts.
2. Open each Review row with View / Edit.
3. Fill missing tax/total/date/vendor data.
4. Save Changes.
5. Process Selected Receipts.


Mac DMG build instructions:

1. Put this folder somewhere permanent.
   Recommended:
   /Users/gstrench/Documents/Logical Group/Expenses/Logical Group Receipt Processor

2. Double-click:
   install_mac.command

3. Optional but recommended for better OCR:
   brew install tesseract

4. Double-click:
   build_mac_app.command

5. When finished, you should see:
   Logical Group Receipt Processor Installer.dmg

6. Open the DMG and drag:
   Logical Group Receipt Processor.app
   into Applications.

7. First launch:
   If macOS blocks the app, right-click it, choose Open, then choose Open again.

Notes:
- This app is unsigned. That is normal for a personal/local build.
- For distribution to other people, Apple Developer code signing and notarization should be added later.
- The app stores its database, logs, settings, and export records inside the app support area it runs from.
- If port 8765 is already busy, it automatically starts on the next available port.


v5.2 smart scan update:
- Adds a multi-pass receipt parser.
- Collects all money amounts with nearby labels before deciding what is subtotal/tax/total.
- Scans bottom-weighted totals such as Balance Due, Amount Paid, Grand Total, Total Prepaid, Paid, Total.
- Adds vendor-specific rules for Uber, Lyft, BC Ferries, Save-On-Foods, and Air Canada.
- Adds math validation: Before Tax + PST + GST must match Total where possible.
- Review notes now show which line was used for the parsed total/tax.
- Manual View/Edit is still the final authority and overrides scanner guesses.


v5.3 tax-scanning fix:
- GST/PST are now only added when GST/PST is explicitly found on the same line as a tax amount.
- The scanner no longer copies the receipt total into GST or PST because nearby text contains a generic tax word.
- Before Tax/Subtotal is now calculated as Total minus explicit GST/PST only.
- If no GST/PST is found, Before Tax/Subtotal is set equal to Total.
- The Mac build script now uses python3 -m PyInstaller so the build works even when the pyinstaller command is not on PATH.


v5.4 update:
- Improves total detection for lines like "Total Prepaid 89 .50" and "Total Prepaid 110.50".
- Adds a fallback parser that extracts totals from explicit same-line total labels.
- Keeps GST/PST strict: taxes are only added when GST/PST labels are explicitly shown with amounts.
- Adds an "Add Individual Receipt" button. It lets you pick one missed receipt file, copies it into the receipt folder, and refreshes the scan.
- Keeps the PyInstaller build fix from v5.3.


v5.5 update:
- Adds a Renamed File column in the review table so you can see the planned cleaned/renamed filename before export.
- Adds the Logical Group logo to the web app header and footer.
- Adds the Logical Group app icon to the package. The Mac build script creates AppIcon.icns and uses it for the .app/DMG.
- Improves OCR by trying grayscale, contrast/sharpened, threshold, and multiple Tesseract page segmentation modes.
- Improves total detection by using explicit total lines plus a largest plausible money fallback for image-only receipts.
- Keeps GST/PST strict: taxes are still only populated when the receipt explicitly shows GST/PST labels with amounts.

Important OCR note:
For scanned/image receipts, install Tesseract on Mac for best extraction:
  brew install tesseract

v5.5.1 build/run fix:
- Fixed app.py startup error: APP_DIR is now defined before the icon/template paths.
- Fixed build_mac_app.command icon step: PROJECT_DIR is now set before creating AppIcon.iconset.
- This prevents: mkdir: /AppIcon.iconset: Read-only file system.


v5.5.2 fix:
- Fixed the web page header so the Logical Group logo actually appears.
- Fixed the web page footer so the Logical Group logo/template branding appears at the bottom.
- Kept the v5.5.1 app.py and DMG icon build fixes.


v5.5.3 update:
- Uses the uploaded Logical Header image exactly across the top of the webpage.
- Uses the uploaded Logical Footer image exactly at the bottom of the webpage.
- Keeps the title/action area below the header so the receipt processor controls remain clear.
- Header/footer images are bundled in assets and included in the Mac app/DMG build.


v5.5.4 update:
- Adds a progress bar when Scan / Review Receipts is clicked.
- Progress shows percent complete, current file count, and current filename.
- The scan runs through an AJAX request so the page can keep updating while the backend scans receipts.


v5.5.5 update:
- Fixes the scan progress bar not appearing while scans are running.
- Scan now starts in a background thread and the page polls progress every 0.5 seconds.
- Progress bar shows current file number, total file count, percent complete, and current filename.
- When the scan finishes, the review table refreshes automatically.


v5.5.6 update:
- Fixes Scan / Review Receipts button not starting the scan.
- The button now starts the background scan using a JavaScript fetch request.
- The progress bar appears immediately and updates while the scan runs.


v5.5.7 update:
- Moves the scan progress bar into the message/status area directly under the buttons.
- The bar starts white and fills green as receipt scanning progresses.
- The status text remains visible above the progress bar.


v5.5.8 update:
- Fixes the View/Edit page header proportions by using the full Logical Group header as a normal full-width banner.
- Restores the missing /save-edit POST route so Save Changes works again.
- Restores the missing /run-selected POST route so Process Selected Receipts works again.
- Manual corrections are saved to the database and reused in future scans.


v5.5.9 update:
- Makes the View/Edit receipt header much narrower.
- Automatically calculates Before Tax / Subtotal as Total minus PST minus GST while editing.
- Also recalculates before tax on save if the field is blank or zero.
- Adds progress updates for Process Selected Receipts using the same green progress bar.


v5.6.0 update:
- Fixes the browser tab icon so it uses the same Logical Group app icon.
- Makes the header compact but tall enough so the logo/header image is not cut off.
- Fixes the ZIP output so it contains one renamed receipt file per logical receipt.
- Stops zipping every intermediate PyMuPDF/pdf2image/cropped render.
- Deduplicates manifest rows before Excel export so the same receipt is not added multiple times.


v5.6.1 update:
- Restores the uploaded Logical Group expense template by bundling EXPENSE Templete.xlsx with the app.
- Searches the export folder, parent export folder, app assets, and receipt folder for the template.
- Prevents fallback/debug Excel layout unless the template is truly missing.
- Deduplicates Excel and ZIP output using file hash/original filename/manual correction data.
- ZIP now contains one renamed receipt file per logical selected receipt, not temporary renders.
- Removes header image cropping so the Logical Group header is not cut off.
- Adds a favicon link and favicon route using the same Logical Group app icon.


v5.6.2 update:
- Replaces the large View/Edit receipt header with a compact title bar.
- Replaces the main oversized image header with a compact Logical Group brand bar.
- Forces web-selected exports to output exactly one Excel row and one ZIP entry per selected receipt.
- Uses the selected receipt list from the review page as the authoritative count.
- ZIP now contains one renamed source receipt per selected receipt, not temporary render/crop files.
- Adds favicon tags pointing to /favicon.ico?v=562 using the app icon.


v5.7.0 update:
- Fixes duplicate ZIP/Excel outputs by making the selected review-table receipts authoritative.
- The app overwrites Renamed_Cleaned_Receipts.zip after export using exactly the selected source receipts.
- The engine builds Excel rows directly from selected receipt overrides, preventing multi-page/temp render duplication.
- The View/Edit screen now uses the same compact brand style as the home screen, not the huge header image.
- Adds a Mileage section on the home screen. Mileage rows are written to the Mileage worksheet in the Excel workbook.


v5.7.1 update:
- Fixes the View / Edit Receipt page header by forcing a compact icon/title header.
- Hides any oversized uploaded logo/header image on the edit page.
- Puts Mileage entry fields on one line: Date, From, To, Distance/KM, Add Mileage.


v5.8.0 update:
- Renamed_Cleaned_Receipts.zip is now PNG-only.
- PDF receipts are rendered into PNGs; multi-page PDFs become page 1, page 2, etc.
- The final ZIP no longer includes both PDF and PNG copies of the same receipt.
- Mileage entries now clear old template mileage rows and write only the current web-entered mileage.
- Mileage is also summarized onto the Expenses tab as a Mileage Reimbursement row at $0.70/km.
- Home screen now includes Current date and Submitted by fields, which update the workbook header.
- View/Edit header image is hard-limited to a small icon so the oversized logo should not reappear.


v5.8.1 update:
- Current date and Submitted by are now on the same row as Receipt folder and Export folder.
- Mileage inputs are now in one compact line: Date, From, To, Distance, Add Mileage.
- Mileage help text is inline with the Mileage heading to reduce vertical space.


v5.8.2 update:
- Forces Current date and Submitted by into one horizontal row.
- Forces Mileage Date, From, To, Distance/KM, and Add Mileage into one horizontal row.
- Adds stronger CSS overrides so the browser cannot fall back to vertical stacking on normal desktop width.


v5.8.3 update:
- The Add One Receipt button now scans only the single selected receipt.
- It no longer rescans the whole receipt folder after adding one receipt.
- The single receipt is copied into the receipt folder, scanned, and appended to the review table.


v5.8.4 update:
- Mimics the compact layout: folder rows stay wide, current date/submitted by sit side by side, mileage is one compact line.
- Adds a red Stop Scanning Receipts button. It stops after the current receipt finishes scanning.
- Keeps Add One Receipt behavior from v5.8.3: scans only the selected receipt.


v5.8.5 update:
- Rebuilt the View / Edit Receipt header so it uses the same compact bar as the home screen.
- Prevents the app icon from rendering huge on the edit screen.
- Forces Current date and Submitted by onto the same line.
- Forces Mileage Date, From, To, Distance/KM, and Add Mileage onto one compact line.


v5.8.6 update:
- Stop Scanning Receipts now becomes clickable while the background scan is active.
- Added Clear Scan Results so you can empty the review table and start fresh.
- If a scan is stopped, the progress bar now says stopped instead of showing scan complete.


v5.8.7 update:
- Fixed NameError: name 'background' is not defined.
- The error was caused by CSS braces inside a Python f-string.
- Keeps Stop Scanning Receipts and Clear Scan Results from v5.8.6.


v5.8.8 update:
- Mileage tab reimbursement cells now use the formula =Drow*0.7.
- The Expenses tab Mileage row now links to the Mileage tab using =SUM('Mileage'!E8:Ex).
- Mileage is no longer hardcoded independently on the Expenses tab.
- Mileage tab adds a visible total row below the entered trips.


v5.8.9 update:
- Added a final mileage post-process inside app.py after Excel export.
- This writes the Mileage tab directly from the web Mileage section.
- Mileage tab reimbursement cells use =Drow*0.7.
- Expenses tab gets one Mileage row linked to the Mileage tab total.
- Existing Mileage rows on Expenses are removed first to prevent duplicates.


v5.8.10 update:
- Mileage tab TOTAL now goes in the bottom total area of the mileage template, around row 46.
- Old total rows directly underneath entered mileage trips are cleared.
- Expenses tab still links to the Mileage tab total formula.


v5.8.11 update:
- Fixes missing staging files caused by macOS filename Unicode/special-space differences.
- Word export now skips a missing intermediate image instead of crashing the whole export.
- Keeps v5.8.10 mileage total placement at the bottom of the mileage template.


v5.8.13 update:
- Stronger duplicate removal before staging/export by date + vendor + total.
- Word document now dedupes logical receipts before building pages.
- Excel/ZIP dedupe no longer treats copy files as unique just because paths differ.
- receipt_expense_manifest.json is treated as an internal file and removed from the final output folder after export.
- Money columns widened to reduce ##### in Excel.
- Formula cells are locked to reduce Excel green triangle "Unprotected Formula" warnings.


v5.8.14 update:
- Removed Open App Folder from the main button row.
- Removed Open Code Editor from the main button row.
- Removed Refresh from the main button row.
- The main screen now only shows workflow buttons that are useful during normal expense processing.


v5.8.15 update:
- Improved Windows/PDF tax parsing for Amazon-style receipts.
- Recognizes Estimated GST/HST and Estimated PST/RST/QST labels.
- Handles tax labels whose dollar amount wraps to the next line.
- Recognizes Total before tax as the subtotal/before-tax amount.
- Keeps the simplified button layout from v5.8.14.


v5.8.16 update:
- Auto-detects Tesseract OCR on Windows from common install paths.
- OCRs PDFs even when embedded text exists but is not useful for dates/taxes/totals.
- Better date parsing for Posted Date / Order Date / DATE-TIME patterns.
- Adds generic "Tax" fallback for invoices that do not say GST/PST.
- If only generic Tax is found, it is put in the PST/Tax field and notes flag it for review.
- Keeps v5.8.15 GST/HST and PST/RST/QST handling.


v5.8.17 update:
- Fixes Windows UnicodeEncodeError / cp1252 crash when printing filenames containing narrow no-break spaces or accented characters.
- Forces UTF-8 output for the receipt engine subprocess.
- Makes parent process log reading UTF-8 safe.
- Keeps v5.8.16 OCR/tax/date improvements.


v5.8.18 update:
- Removes temp_extracted_images from the final output folder after export.
- Removes zip_png_temp from the final output folder after export.
- Keeps receipt_expense_manifest.json as an internal handoff only and removes it after export.
- Checks bundled Tesseract folder before system-installed Tesseract.
- Adds Windows and Mac full-bundle build guides.


v5.8.19 update:
- Removed personal default Receipt folder.
- Removed personal default Export folder.
- Removed personal default Submitted by name.
- New installs open blank so each user chooses their own folders/name.
- Added Inno Setup installer script for Start Menu shortcut installer.
- Installer can optionally create a Desktop shortcut.


v5.8.20 update:
- Added Check for Updates button.
- Reads latest.json from the Logical Group OneDrive update folder.
- Shows Windows installer and Mac DMG download links when a newer version is available.
- Added latest.json template and update system setup notes.


v5.8.21 update:
- Fixed installed Windows permission error writing settings.json under Program Files.
- Settings, database, logs, backups, staging, previews, and manual override files now go to a per-user writable folder:
  Windows: %APPDATA%\Logical Group Receipt Processor
  Mac: ~/Library/Application Support/Logical Group Receipt Processor
- Installed users can now choose folders and scan without running as administrator.


v5.8.22 update:
- Improved vendor detection for DHL eCommerce and Hy's receipts.
- DHL is prioritized before Esso so DHL duty/tax receipts are not mislabelled as Esso.
- Added explicit Liquor Tax / Alcohol Tax detection into the PST/Tax bucket.
- Improved compact tax-line parsing such as GST + PST + LIQUOR TAX on the same receipt block.
- Generic Tax fallback now fills PST/Tax when GST is found but PST/Tax is still blank.
- Rebuild Windows installer with bundled Tesseract after applying this version.


v5.8.23 update:
- Changed default update checker source to https://www.lgreceiptupdate.gplans.ca/latest.json.
- Updated latest.json template to use Cloudflare HTTPS links.
- Kept v5.8.22 OCR tax/vendor fixes.
- Kept v5.8.21 user settings permission fix.


v5.8.24 update:
- Changed default update checker source to https://lgreceiptupdate.gplans.ca/latest.json.
- Added Download and Open Update Installer workflow.
- The updater downloads the correct Windows installer or Mac DMG and opens it for the user.
- This is not silent self-replacement; the user still confirms the normal installer prompts.


v5.8.26 update:
- Robust update fetch against https://lgreceiptupdate.gplans.ca/latest.json.
- Adds urllib TLS fallback, PowerShell fallback on Windows, curl fallback, and clear error details.
