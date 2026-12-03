Trend Web Bot:

This tool can be used to visit and scrape information from multiple Honeywell Trend Controllers webpages, as well as change information in them.
This is intended to facilitate site maintenance and can be quite useful for housekeeping before a front-end upgrade.

Example of use:
-scan a whole site for vCNC conflict when you lose comms	
-scan a whole site to find out if you have any BBMD devices setup	
-scan all of your sites to know where your time masters are 	
-modify time server for time sync in all your time masters at once	
-scan all your sites for failure in alarm destinations	
-modify alarm destination IP address in all your controllers at once	
-scan all your devices for GUID at once to identify conflict and sort it in an excel sheet for easy comparison	
-turn on switch W1 in all your controllers at once	

***********************************
limitations:
Has been tested with IQ3, IQ4 and IQ5 only. 
The login that succeeds for a controller is moved to the front of the login list and tried first for subsequent controllers. If it fails, the remaining logins are tried in their existing order; whichever login succeeds becomes the new priority.

***********************************
Instructions:

Setup:

The tool can read controller lists from CSV or Excel (`.xlsx`/`.xlsm`). On first launch, select the list file; the selected path is remembered for future launches, and you can change it with **Select controller list**. It detects the worksheet and columns for site, LAN, OS/node address, and IP from their headers, so columns may appear in any order and the worksheet does not need the original name. Header spelling can vary. Missing fields are left blank and logged; an IP column is needed to connect to controllers, and rows without an IP are skipped. CSV scan results are written to a new Excel workbook.
If any or your controllers are PIN/password protected (they should) then all the possible login/password/PIN combinations need to be entered in the login sheet for which an empty template is provided. Keep this workbook encrypted with an open password and do not distribute it with the public version of the tool.

If you have a few controllers, then filling the sheet manually once may be the easiest option. Likely, you have a lot of controller and it makes more sense to create a sheet from your front-end. You should be able to export this from IQ Vision/Niagara front-end through clever BQL scripting.


Use: 

Extract somewhere where you can access all your controllers IPs, double click on trend_web_bot.py. Your site and scan-page selections are remembered between runs when possible. If a remembered site is no longer available in the selected controller list, the tool reports it and stops before scanning or opening the Replace interface; update the site selection to continue. An unavailable scan-page selection is reported before scanning. Use **Discover pages** after selecting sites to read their Modules menus. Discovery stores page names only, not controller URLs; the bundled `json_dat/pages.json` is also a name-only catalog. The scanner clicks the selected page in the current controller's Modules menu, so controller-specific URLs are not reused. Newly discovered pages are added to the scan-page selector and remembered for future runs. A discovered page that an older controller does not support is reported on that page's results sheet, and scanning continues for the remaining pages. The selected CSV or Excel controller list is also remembered between runs and can be changed with **Select controller list**. **Scan** reads the selected pages and saves results to an Excel sheet in the same folder. **Replace** is a separate action: open **Replace Interface** to choose the target page, property, and old/new values; the **Replace** button appears only while that interface is open and asks for confirmation before writing to selected controllers.

Select the Excel login workbook on first launch if `OS_logins.xlsx` is not present beside the app. Its path is remembered between runs, and you can change it with **Select logins**. The workbook must have exactly one worksheet containing `user`, `password`, and `pin` columns. For an encrypted workbook, the app prompts for its open password each run; the password is not saved. The workbook is decrypted in memory and is never modified. The other worksheets are not used.

Failed or unreachable controllers are retried once at the end of the scan. Their results are written to the original row, with a recovery or failure status and the available site, LAN, OS, and IP details.

To build the portable Windows executable, run `python -m PyInstaller trend_web_bot.spec` from the project folder. This bundles the page configuration files from `json_dat` and `msedgedriver.exe`; the driver version must match the installed Microsoft Edge version.
