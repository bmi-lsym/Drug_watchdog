# Drug_watchdog
A simple application with a GUI, running in a tray, aimed to daily check a specified database (an excel file) to keep track of expired or limited-validity reagents. In case an expiry or end-of validity is detected within the next 3 days, the app activates and sends an alarm/reminder message to a specified group via WhatsApp-authorized web browser.

Functionality:
- location of the Excel database file, WhatsApp group ID and the daily check time point are configurable via "config.json" file
- The application runs in the system tray
- WhatsApp messages are sent using functions from "pywhatkit" library (https://pypi.org/project/pywhatkit/) that emulates keyboard entry into the Web-based WhatsApp application
- Running application will send alarms daily until the Excel database entries are fixed to have no expiry/end of validity entries
- Every action is logged in the text file "drug_watchdog.log"

Prerequisites:
- The "config.json" configuration file and the Excel file must exist 
- The system´s default web browser must be authorized for WhatsApp web-based application
- If alarm is detected, sending the message takes a few tens of seconds, please leave the keyboard and the mouse untouched when the Drug_watchdog GUI pops up from the tray with a comment about sending the message

Instructions:
- to run the program, one needs certain Python libraries to be installed. Under Anaconda, please use the following prompts to configure a compatible environment (replace "myenv" with a desired name of your new environment):

  conda create -n myenv python=3.11
  conda activate myenv
  pip install -r requirements.txt
  
- to create an executable (.exe) file in Windows (tested in Windows 11), please run the following command under the active conda environment to build the project. The .exe file will appear in the created "dist" subfolder:

  pyinstaller --noconfirm --clean --onefile --windowed --name Lab_drug_watchdog --collect-all pywhatkit --hidden-import=pystray._win32 Lab_drug_watchdog.py

- .exe file can be configured to autostart with Windows by adding the "Lab_drug_watchdog.bat". Please first edit the .bat file in a text editor to specify the correct path to "drug_watchdog.exe" file. Then, press Win+R, type "shell:startup" in the command line, and press enter. Copy a shortcut to the "Lab_drug_watchdog.bat" file to that Startup folder. On the system start, program´s GUI will appear activated, and the initial check of Excel file will be performed. The following checks will be done daily as configured.

Format of the Excel file "drugs_accounting.xlsx":
- The file structure is self-explanatory. Please modify according to your needs using the file from the repository as a template. However do not modify the sheet´s and column´s names.
- The first sheet ("Accounting") lists the compounds located in the laboratory. The fields include the ID ("Drug ID"), the compound name ("Drug"), the expiry date of a vial ("Expiry date"), the date when the vial was open ("Open date") and the date when the compound is written off / disposed off / returned to distributor etc ("Stop/return date"). The compounds with the valid stop/return dates in the past are ignored, and the ones with empty fields are checked for expiry/end of validity.
- The second sheet ("Validity") describes the duration of compound validity (in days) after the vial was opened. The column "Drug" should list compound names as in the sheet "Accounting".
