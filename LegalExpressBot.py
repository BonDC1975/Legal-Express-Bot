import pandas as pd
import os
import time
import PySimpleGUI as sg
import getpass
import win32com.client as win32
import pandas as pd
import getpass
import sys
import math
from datetime import datetime
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.by import By
from selenium import webdriver
from selenium.webdriver import ChromeOptions
from selenium.webdriver.chrome.service import Service as ChromeService
from webdriver_manager.microsoft import EdgeChromiumDriverManager
from selenium.webdriver.edge.service import Service
from selenium.webdriver.edge.options import Options
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

os.environ["SE_DRIVER_MIRROR_URL"] = "https://msedgedriver.microsoft.com"

def CaseTransferData():
    # Case
    def dateselected():
        sg.theme("DarkTeal")
        layout = [[sg.Text('Please provide necessary details.', text_color='White')],
                [sg.HSep()],
                    [sg.Text('Date:          ', text_color='White'), sg.InputText(key="date", size=(28,10))],
                    [sg.HSep()],
                    [sg.Text('Sheetname:', text_color='White'), sg.InputText(key="sh_name", size=(28,10))],
                    [sg.HSep()],
                    [sg.Button("Set", size=(300,1))],
                    [sg.HSep()],
                    [sg.Button("OK", size=(15,1)), sg.Button("Cancel",size=(20,1))]]
        window = sg.Window('Select Date', layout, size=(300,190))

        while True:
            event, value = window.read()
            today = datetime.now()
            strToday = today.strftime("%d/%m/%Y")
            month = today.strftime("%b")
            year =  today.strftime("%Y")
            sh_name = year + " " + month + " " +"WK1"
            window["sh_name"].update(sh_name)
            window["date"].update(strToday)
            # if Cancel or Close is selected, the tool will stop/end
            
            if event == "Cancel" or event == sg.WIN_CLOSED:
                print("Cancel/Exit button was selected. Closing the tool ...")
                
                quit()
                break 
            elif event == "OK":
                DateSel = value["date"]
                Sh_Sel = value["sh_name"]
                strToday = value["date"]
                sh_name = value["sh_name"]
                break 
        window.close()
        return DateSel, Sh_Sel, strToday, sh_name

    DateSel, Sh_Sel, strToday, sh_name = dateselected()

    def standardize_date(date_str):
        if pd.isna(date_str) or str(date_str).strip() == '':
            return None

        date_str = str(date_str).strip()

        try:
            # 1. Try explicit common formats
            for fmt in ['%m/%d/%Y', '%m/%d/%y', '%Y-%m-%d', '%d-%m-%Y', '%d/%m/%Y']:
                full_date = pd.to_datetime(date_str, format=fmt, errors='coerce')
                if not pd.isna(full_date):
                    return full_date.to_pydatetime().strftime('%d/%m/%Y')  # Ensures 2-digit MM/DD

            # 2. Try '05-Sep' style with current year
            try:
                partial_date = pd.to_datetime(f"{date_str}-{datetime.now().year}", errors='coerce')
                if not pd.isna(partial_date):
                    return partial_date.to_pydatetime().strftime('%d/%m/%Y')
            except Exception as e:
                print(f"Partial parse failed for {repr(date_str)}: {e}")

            # 3. Fallback (let pandas infer format)
            fallback_date = pd.to_datetime(date_str, errors='coerce')
            if not pd.isna(fallback_date):
                return fallback_date.to_pydatetime().strftime('%d/%m/%Y')

        except Exception as e:
            print(f"Error parsing {repr(date_str)}: {e}")

        print("Failed to parse:", repr(date_str))
        return None





    xls = pd.ExcelFile(FilePath)
    if sh_name in xls.sheet_names:
        DFCaseListOrig = pd.read_excel(FilePath, sheet_name=sh_name)

        MNC = []
        LEGALEDITOR = []
        JUDGMENTDATE = []
        DATE_ASSIGNED = []
        DATE_SEND = []

        mnc = "NONE"
        legalEditor = "NONE"
        judgmentDate = "NONE"

        for index, row in DFCaseListOrig.iterrows():
                
                row_Date = standardize_date(row['Date Allocated'])
                print(row_Date)
                #row_Date = pd.to_datetime(row_Date, format='%Y-%m-%d %H:%M:%S', errors='coerce')
                #print(row_Date)
                if pd.isna(row_Date):
                        continue
                
                # Format the date if it is valid
                # row_Date = row_Date.strftime('%m/%d/%Y')

                onDate = strToday

                

                if row_Date == onDate: # HCA, FCAFC, NSWCA, NSWCCA, QCA, VSCA, WASCA

                        if row['Jur'] in ('HCA', 'FCAFC', 'NSWCA', 'NSWCCA', 'QCA', 'VSCA', 'WASCA'):


                                current_year = datetime.now().strftime('%y')    
                                mnc = row["MNC"]
                                legalEditor = row['Legal Editor']

                                # judgmentDate = row['Judgment Date']
                                judgmentDate = standardize_date(row['Judgment Date'])
                                print(judgmentDate)
                                if isinstance(judgmentDate, str):
                                        try:
                                                judgmentDate = judgmentDate
                                                # Parse the date string into a datetime object
                                                judgmentDate = datetime.strptime(judgmentDate, "%Y-%m-%d %H:%M:%S")
                                                
                                                # Format the datetime object as a string
                                                judgmentDate = judgmentDate.strftime("%d-%b-%y")
                                                
                                                print(judgmentDate)
                                        except ValueError:
                                                # Handle the case where date parsing fails
                                                try:
                                                    judgmentDate = datetime.strptime(judgmentDate, "%d-%b")
                                                    judgmentDate = judgmentDate.strftime("%d-%b-%y")
                                                    print(judgmentDate)
                                                except ValueError:
                                                    print(mnc, judgmentDate + " Judgment Date format is incorrect.")

                                else:
                                    if isinstance(judgmentDate, datetime):
                                        judgmentDate = judgmentDate.strftime("%d-%b-%y")
                                    
                                    elif isinstance(judgmentDate, float):
                                    # Check if judgmentDate is NaN
                                        if math.isnan(judgmentDate):
                                            judgmentDate = " - "
                                            print(mnc, "Invalid judgmentDate: NaN. Digest Due format is incorrect.")
                                        else:
                                            pass
                                            # # If it's a valid float, attempt to parse it as a date (assuming it can be converted to a string format like "dd-mmm")
                                            # try:
                                            #     judgmentDate_str = f"{int(judgmentDate):02d}-Jan"  # Replace 'Jan' with your expected month or logic to get the month
                                            #     judgmentDate = datetime.strptime(judgmentDate_str, "%d-%b")
                                            #     judgmentDate = judgmentDate.strftime("%d-%b-%y")
                                            # except ValueError:
                                            #     print(mnc, f"Float value {judgmentDate} cannot be parsed into a valid date. Digest Due format is incorrect.")
                                    elif isinstance(judgmentDate, int):
                                        # Convert the integer date to a string format
                                        judgmentDate = str(judgmentDate)
                                        
                                        # Convert the string into a datetime object
                                        judgmentDate = datetime.strptime(judgmentDate, "%Y%m%d")
                                        
                                        # Format the datetime object to the desired string format
                                        judgmentDate = judgmentDate.strftime("%d-%b-%y")
                                    else:
                                        print(mnc, judgmentDate + " Digest Due is not a string or datetime.")
                                        # Attempt to parse it as dd-mmm format if it's a string
                                        try:
                                            judgmentDate = datetime.strptime(judgmentDate, "%d-%b")
                                            judgmentDate = judgmentDate.strftime("%d-%b-%y")
                                        except ValueError:
                                            #print(mnc, judgmentDate + " Digest Due format is incorrect.")
                                            pass


                                # date_assigned = row['Date Allocated']
                                date_assigned = standardize_date(row['Date Allocated'])

                                print(date_assigned)
                                if isinstance(date_assigned, str):
                                    try:
                                        # Parse the date string into a datetime object
                                        date_assigned = date_assigned
                                        date_assigned = datetime.strptime(date_assigned, "%Y-%m-%d %H:%M:%S")
                                        date_assigned = date_assigned.strftime("%d-%b-%y")
                                        
                                        # Check for specific date to convert
                                        if date_assigned == row['Date Allocated']:
                                            date_assigned = datetime.strptime(date_assigned, "%m/%d/%Y").strftime("%d-%b-%y")
                                        
                                        print(date_assigned)
                                    except ValueError:
                                        # Attempt to parse as dd-mmm format if the first parsing fails
                                        try:
                                            date_assigned = datetime.strptime(date_assigned, "%d-%b")
                                            date_assigned = date_assigned.strftime("%d-%b-%y")
                                            print(date_assigned)
                                        except ValueError:
                                                
                                            print(mnc, date_assigned + " Judgment Date format is incorrect.")
                                            
                                else:
                                    if isinstance(date_assigned, datetime):
                                        date_assigned = date_assigned.strftime("%d-%b-%y")
                                    else:
                                        print(mnc, date_assigned + " Digest Due is not a string or datetime.")
                                        # Attempt to parse it as dd-mmm format if it's a string
                                        try:
                                            date_assigned = datetime.strptime(date_assigned, "%d-%b")
                                            date_assigned = date_assigned.strftime("%d-%b-%y")
                                        except ValueError:
                                            print(mnc, date_assigned + " Digest Due format is incorrect.")

                                # date_send = row['Digest Due']
                                date_send = standardize_date(row['Digest Due'])
                                print(date_send)
                                if isinstance(date_send, str):
                                    try:
                                        date_send = date_send
                                        date_send = datetime.strptime(date_send, "%Y-%m-%d %H:%M:%S")
                                        date_send = date_send.strftime("%d-%b-%y")
                                        
                                        # Check for specific date to convert
                                        if date_send == row['Digest Due']:
                                            date_send = datetime.strptime(date_send, "%m/%d/%Y").strftime("%d-%b-%y")
                                        
                                        print(date_send)
                                    except ValueError:
                                        # Attempt to parse as dd-mmm format if the first parsing fails
                                        try:
                                            date_send = datetime.strptime(date_send, "%d-%b")
                                            date_send = date_send.strftime("%d-%b-%y")
                                            print(date_send)
                                        except ValueError:
                                            print(mnc, date_send + " Digest Due format is incorrect.")
                                else:
                                    if isinstance(date_send, datetime):
                                        date_send = date_send.strftime("%d-%b-%y")
                                    else:
                                        print(mnc, date_send + " Digest Due is not a string or datetime.")
                                        # Attempt to parse it as dd-mmm format if it's a string
                                        try:
                                            date_send = datetime.strptime(date_send, "%d-%b")
                                            date_send = date_send.strftime("%d-%b-%y")
                                        except ValueError:
                                            print(mnc, date_send + " Digest Due format is incorrect.")

                        else:
                                mnc = "NONE"
                                legalEditor = "NONE"
                                judgmentDate = "NONE"
                                date_assigned = "NONE"
                                date_send = "NONE"

                else:
                        mnc = "NONE"
                        legalEditor = "NONE"
                        judgmentDate = "NONE"
                        date_assigned = "NONE"
                        date_send = "NONE"

                MNC.append(mnc)
                LEGALEDITOR.append(legalEditor)
                JUDGMENTDATE.append(judgmentDate)
                DATE_ASSIGNED.append(date_assigned)
                DATE_SEND.append(date_send)

                #print(mnc, legalEditor, judgmentDate, date_assigned, date_send)

        CitationList = {
                'MNC':MNC,
                'JUDGMENT DATE': JUDGMENTDATE,
                'LEGAL EDITOR':LEGALEDITOR,
                'DATE ASSIGNED': DATE_ASSIGNED,
                'DATE SEND TO CA':DATE_SEND,
                }

        DT = pd.DataFrame(CitationList)
        DT = DT.drop(DT[(DT == 'NONE').any(axis=1)].index)
        #DT['JUDGMENT DATE'] = pd.to_datetime(DT['JUDGMENT DATE'], errors='coerce')
        #DT['JUDGMENT DATE'] = DT['JUDGMENT DATE'].dt.strftime('%d-%b-%y')
        #LETracker_DF['Date Assigned'] = pd.to_datetime(LETracker_DF['Date Assigned'], errors='coerce')
        #LETracker_DF['Date Assigned'] = LETracker_DF['Date Assigned'].dt.strftime('%d-%b-%y')
        #DT['DATE ASSIGNED'] = pd.to_datetime(DT['DATE ASSIGNED']).dt.strftime('%d-%b-%y')
        #DT['DATE ASSIGNED'] = pd.to_datetime(DT['DATE ASSIGNED'], errors='coerce')
        #DT['DATE ASSIGNED'] = DT['DATE ASSIGNED'].dt.strftime('%d-%b-%y')
        #DT['DATE SEND TO CA'] = pd.to_datetime(DT['DATE SEND TO CA']).dt.strftime('%d-%b-%y') #30-Aug
        #DT['DATE SEND TO CA'] = pd.to_datetime(DT['DATE SEND TO CA'], errors='coerce')
        #DT['DATE SEND TO CA'] = DT['DATE SEND TO CA'].dt.strftime('%d-%b-%y')
        # DT['DATE SEND TO CA'] = pd.to_datetime(DT['DATE SEND TO CA']).dt.strftime('%d-%b-%y')
        DT = DT.sort_values(by='DATE SEND TO CA', ascending=True)
        DT = DT.reset_index(drop=True)
        DT.index = DT.index + 1

        if DT.empty:
            sg.popup_annoying("NO UPDATED ENTRY...")
        else:
            with pd.ExcelWriter(Filepath_Temp,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
                    DT.to_excel(writer, sheet_name="Daily Allocated Cases")

        for index, row in DFCaseListOrig.iterrows():
                row_Date =  row['Date Allocated']
                row_Des =  str(row['Digest Due'])
                row_Date = pd.to_datetime(row_Date, format='%Y-%m-%d %H:%M:%S', errors='coerce')
                #print(row_Date)
                if pd.isna(row_Date):
                        continue
                
                # Format the date if it is valid
                row_Date = row_Date.strftime('%m/%d/%Y')
                onDate = "07/09/2024"
                current_year = datetime.now().strftime('%y')  
                if row_Date == strToday:
                        if "Articles - Catchwords, Abstract and Annots only" in row_Des:
                                
                                mnc = row["MNC"]
                                legalEditor = row['Legal Editor']
                                judgmentDate = " - "
                                date_assigned = row['Date Allocated']
                                date_send = row['Annots Due']

                                if isinstance(date_assigned, datetime):
                                        date_assigned = date_assigned.strftime("%d-%b-%y")
                                else:
                                    print(mnc, date_assigned + " Digest Due is not a string or datetime.")
                                    # Attempt to parse it as dd-mmm format if it's a string
                                    try:
                                        date_assigned = datetime.strptime(date_assigned, "%Y-%m-%d %H:%M:%S")
                                        date_assigned = date_assigned.strftime("%d-%b-%y")
                                    except ValueError:
                                        date_assigned = date_assigned + "-" + date_assigned
                                        date_assigned = datetime.strptime(date_assigned, "%d-%b-%y")
                                        date_assigned = date_assigned.strftime("%d-%b-%y")
                                        print(mnc, date_assigned, " Digest Due format is incorrect.")
                                
                                if isinstance(date_send, datetime):
                                        date_send = date_send.strftime("%d-%b-%y")
                                else:
                                    print(mnc, date_send + " Digest Due is not a string or datetime.")
                                    # Attempt to parse it as dd-mmm format if it's a string
                                    try:
                                        date_send = datetime.strptime(date_send, "%Y-%m-%d %H:%M:%S")
                                        date_send = date_send.strftime("%d-%b-%y")
                                    except ValueError:
                                        date_send = date_send + "-" + current_year
                                        date_send = datetime.strptime(date_send, "%d-%b-%y")
                                        date_send = date_send.strftime("%d-%b-%y")
                                        print(mnc, date_send , " Digest Due format is incorrect.")

                        else:
                                mnc = "NONE"
                                legalEditor = "NONE"
                                judgmentDate = "NONE"
                                date_assigned = "NONE"
                                date_send = "NONE"

                else:
                        mnc = "NONE"
                        legalEditor = "NONE"
                        judgmentDate = "NONE"
                        date_assigned = "NONE"
                        date_send = "NONE"

                MNC.append(mnc)
                LEGALEDITOR.append(legalEditor)
                JUDGMENTDATE.append(judgmentDate)
                DATE_ASSIGNED.append(date_assigned)
                DATE_SEND.append(date_send)
        CitationList_J = {
                        'MNC':MNC,
                        'JUDGMENT DATE': JUDGMENTDATE,
                        'LEGAL EDITOR':LEGALEDITOR,
                        'DATE ASSIGNED': DATE_ASSIGNED,
                        'DATE SEND TO CA':DATE_SEND,
                        }

        DT1 = pd.DataFrame(CitationList_J)
        DT1 = DT1.drop(DT1[(DT1 == 'NONE').any(axis=1)].index)
        #DT1['DATE ASSIGNED'] = pd.to_datetime(DT1['DATE ASSIGNED'], errors='coerce')
        #DT1['DATE ASSIGNED'] = DT1['DATE ASSIGNED'].dt.strftime('%d-%b-%y')
        #DT1['DATE SEND TO CA'] = pd.to_datetime(DT1['DATE SEND TO CA'], errors='coerce').dt.strftime('%d-%b-%y')
        #DT1['DATE SEND TO CA'] = pd.to_datetime(DT1['DATE SEND TO CA'], errors='coerce')
        #DT1['DATE SEND TO CA'] = DT1['DATE SEND TO CA'].dt.strftime('%d-%b-%y')
        # DT1 = DT1.sort_values(by='DATE SEND TO CA')
        DT1 = DT1.reset_index(drop=True)
        DT1.index = DT1.index + 1

        if DT1.empty:
                sg.popup_annoying("NO UPDATED ENTRY...")

        DTF = pd.concat([DT, DT1], ignore_index=True)
        DTF.drop_duplicates(subset=['MNC'], inplace=True)
        DTF = DTF.sort_values(by='DATE SEND TO CA', ascending=True)
        DTF = DTF.reset_index(drop=True)
        DTF.index = DTF.index + 1
        print(DTF)
        with pd.ExcelWriter(Filepath_Temp,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
            DTF.to_excel(writer, sheet_name="Daily Allocated Cases")
        
    else:
        sg.popup_annoying(f"Sheetname {sh_name} does not exist",title="Error!")

def UpdateOutlookFile():
    #currentFileLocation = os.getcwd()
    LegalID = getpass.getuser().upper()
    #pathDrive = f"C:\\Users\\{LegalID}\\Reed Elsevier Group ICO Reed Elsevier Inc\\OG-CaseBase shared folders - Allocation documents\\Daily Case Allocation Macro\\Daily Case Allocation 2024.xlsm" 
    #pathDrive = f"C:\\Users\\{LegalID}\\Reed Elsevier Group ICO Reed Elsevier Inc\\OG-CaseBase shared folders - Legal Express\\Legal Express Tracker_Test.xlsx"
    pathDriveOutlookScrape = f"C:\\Users\\{LegalID}\\Reed Elsevier Group ICO Reed Elsevier Inc\\OG-delcamlcTest - LegalExpress_Test\\LegalExpress_Outlook.xlsx"

    #FilePath_TempOulook = currentFileLocation + "\\Temp\\" + "Temp.xlsx"
    FilePath_TempOulook = Filepath_Temp

    DATE = []
    MNC = []

    #RunDate = datetime.now().strftime('%m/%d/%Y')

    MNC_OutlookScrape = pd.read_excel(pathDriveOutlookScrape)  # Outlook Scrape
    MNC_OutlookScrape = MNC_OutlookScrape[MNC_OutlookScrape['Outlook Scrape'].str.startswith(('[', '(','2'))]
    MNC_OutlookScrape = MNC_OutlookScrape.reset_index(drop=True)
    MNC_OutlookScrape = MNC_OutlookScrape[['Date','Outlook Scrape']]
    MNC_OutlookScrape.columns = ['DATE', 'MNC']

    #print(MNC_OutlookScrape)

    MNC_TempOutlook = pd.read_excel(FilePath_TempOulook, sheet_name="Temp_Outlook")
    MNC_TempOutlook = MNC_TempOutlook[['DATE','MNC']]

    if MNC_OutlookScrape.equals(MNC_TempOutlook):
        print("No New Data")
    else:
        print("New Data Added")
        for index, row in MNC_OutlookScrape.iterrows():
            date = row['DATE']
            date = date.strftime('%d-%b-%y')
            mnc = row['MNC']

            DATE.append(date)
            MNC.append(mnc)

        OutScrape = {
                        'DATE':DATE,
                        'MNC':MNC
                    }

        DT_OS = pd.DataFrame(OutScrape)

        print(DT_OS) # OutlookData

        MNC_Overall = pd.read_excel(FilePath_TempOulook, sheet_name="OutlookData")

        MNC_Overall = pd.concat([MNC_Overall, DT_OS], ignore_index=True)
        MNC_Overall.drop_duplicates(subset=['MNC'], inplace=True)
        MNC_Overall = MNC_Overall.reset_index(drop=True)
        MNC_Overall.index = MNC_Overall.index + 1
        print(MNC_Overall)

        with pd.ExcelWriter(Filepath_Temp,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
            DT_OS.to_excel(writer, sheet_name="Temp_Outlook", index=False)
        
        with pd.ExcelWriter(Filepath_Temp,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
            MNC_Overall.to_excel(writer, sheet_name="OutlookData", index=False)

def CompareEmailAlert():
    def dateselected():
        sg.theme("DarkTeal")
        layout = [[sg.Text('Please provide necessary details.', text_color='White')],
                [sg.HSep()],
                    [sg.Text('Date:          ', text_color='White'), sg.InputText(key="date", size=(28,10))],
                    [sg.HSep()],
                    [sg.Text('Sheetname:', text_color='White'), sg.InputText(key="sh_name", size=(28,10))],
                    [sg.HSep()],
                    [sg.Button("Set", size=(300,1))],
                    [sg.HSep()],
                    [sg.Button("OK", size=(15,1)), sg.Button("Cancel",size=(20,1))]]
        window = sg.Window('Select Date', layout, size=(300,190))

        while True:
            event, value = window.read()
            today = datetime.now()
            strToday = today.strftime("%m/%d/%Y")
            year =  today.strftime("%Y")
            sh_name = year + " " + "LE Tracker"   #  2024 LE Tracker
            window["sh_name"].update(sh_name)
            window["date"].update(strToday)
            # if Cancel or Close is selected, the tool will stop/end
            
            if event == "Cancel" or event == sg.WIN_CLOSED:
                print("Cancel/Exit button was selected. Closing the tool ...")
                
                quit()
                break 
            elif event == "OK":
                DateSel = value["date"]
                Sh_Sel = value["sh_name"]
                strToday = value["date"]
                sh_name = value["sh_name"]
                break 
        window.close()
        return DateSel, Sh_Sel, strToday, sh_name

    DateSel, Sh_Sel, strToday, sh_name = dateselected()

    pathDrive = f"C:\\Users\\{LegalID}\\Reed Elsevier Group ICO Reed Elsevier Inc\\OG-CaseBase shared folders - Legal Express\\Legal Express Tracker_Test.xlsx"
    #FilePath_TempOulook = currentFileLocation + "\\Temp\\" + "Temp.xlsx" # Filepath_Temp
    FilePath_TempOulook = Filepath_Temp

    DFCaseListOrig = pd.read_excel(pathDrive, sheet_name=sh_name)

    MNC_TempOutlook = pd.read_excel(FilePath_TempOulook, sheet_name="Temp_Outlook")

    strToday = pd.to_datetime(strToday)

    # Filter the DataFrame
    CasesToAppear = DFCaseListOrig[DFCaseListOrig['Date to appear in LE Email Alert'] == strToday]

    # Select only the 'Citation' column
    CasesToAppear = CasesToAppear[['Citation', 'Editor']]

    CasesToAppear.columns = ['MNC', 'EDITOR']

    print(CasesToAppear)

    #CasesToAppear = CasesToAppear.to_string(index=False)

    # CasesToAppear = CasesToAppear.strip().split('\n')

   # CasesToAppear = [line.split() for line in CasesToAppear]

    #CasesToAppear = pd.DataFrame(CasesToAppear, columns=['MNC', 'EDITOR'])

    MNC = []
    STATUS = []
    LEGAL_EDITOR = []

    for index, row in CasesToAppear.iterrows():
        rowVal = row['MNC'].strip()
        Editor = row['EDITOR']
        found = False
        
        # Check if rowVal is in any of the entries in MNC_TempOutlook["MNC"]
        for y in MNC_TempOutlook["MNC"]:
            if rowVal == y.strip():
                found = True
                break
        
        # Append the results to the lists
        MNC.append(rowVal)
        LEGAL_EDITOR.append(Editor)
        STATUS.append("Y" if found else "N")

    # Create a DataFrame from the results
    CASE_DF = {
        'MNC': MNC,
        'EDITOR': LEGAL_EDITOR,
        'STATUS': STATUS
    }
    DTF = pd.DataFrame(CASE_DF)
    DTF = DTF.reset_index(drop=True)
    DTF.index = DTF.index + 1
    print(DTF)
    filtered_DTF = DTF[DTF['STATUS'] == 'N']
    filtered_DTF.reset_index(drop=True, inplace=True)

    # Print the resulting DataFrame
    
    print(filtered_DTF)

    with pd.ExcelWriter(Filepath_Temp,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
            DTF.to_excel(writer, sheet_name="CasesToAppear", index=False)

    with pd.ExcelWriter(Filepath_Temp,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
            filtered_DTF.to_excel(writer, sheet_name="CasesDidNotAppear", index=False)

    MNC = []
    STATUS = []

    for index, row in MNC_TempOutlook.iterrows():
        rowVal = row['MNC'].strip()
        found = False
        
        # Check if rowVal is in any of the entries in MNC_TempOutlook["MNC"]
        for y in CasesToAppear["MNC"]:
            if rowVal in y.strip():
                found = True
                break
        
        # Append the results to the lists
        MNC.append(rowVal)
        STATUS.append("Y" if found else "N")

    # Create a DataFrame from the results
    CASE_DF = {
        'MNC': MNC,
        'STATUS': STATUS
    }
    DTF1 = pd.DataFrame(CASE_DF)
    #DTF = DTF.drop(0).reset_index(drop=True)
    DTF1.index = DTF1.index + 1

    filtered_DTF1 = DTF1[DTF1['STATUS'] == 'N']
    filtered_DTF1 = filtered_DTF1.drop_duplicates(subset='MNC')


    with pd.ExcelWriter(Filepath_Temp,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
            filtered_DTF1.to_excel(writer, sheet_name="CasesNOTSchedInEmailAlert", index=False)
    # Print the resulting DataFrame
    print(filtered_DTF1)

def CheckCiteLA():
    #driver = webdriver.Edge(service=service, options=options)
    driver = webdriver.Chrome(options=options)
    # driver = webdriver.Edge()
    def LoginCred():
            sg.theme("DarkTeal")
            layout = [[sg.Text('Please Enter Lexis Advance Credentials.', text_color='White')],
                        [sg.Text('LX Username: ', text_color='White'), sg.InputText(key="userName", size=(200,200))], 
                        [sg.Text('LX Password:  ', text_color='White'), sg.InputText(key="passWord", size=(200,200), password_char="*")],
                        [sg.Button("OK"), sg.Button("Cancel")]]
            window = sg.Window('Lexis Advance Credentials', layout, size=(400,130))

            while True:
                event, value = window.read()
                # if Cancel or Close is selected, the tool will stop/end
                if event == "Cancel" or event == sg.WIN_CLOSED:
                    print("Cancel/Exit button was selected. Closing the tool ...")
                    driver.close()
                    exit()
                elif event == "OK":
                    userName = value["userName"]
                    passwrd = value["passWord"]
                    break 
            window.close()
            return userName, passwrd

    def InitialLogin(userName, passwrd): #userCat, passwrd
        MAX_RETRIES = 5
        wait = WebDriverWait(driver, 20)
        driver.get("https://advance.lexis.com/firsttime?crid=0db442f2-1ba9-45a7-90fe-dc0ac2c74beb&cbc=0")  # #sitesBody [role] [role='presentation']:nth-of-type(3) .LinkedItem---richtext_link

        time.sleep(3)
        # driver.find_element(By.CSS_SELECTOR, "#userid").send_keys(userName, Keys.ENTER)
        for i in range(MAX_RETRIES):
            try:
                userid = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#userid")))
                # driver.execute_script("arguments[0].click();", idSIButton9)
                userid.send_keys(userName, Keys.ENTER)
                break
            except Exception as e:
                if i == MAX_RETRIES - 1:
                    raise
                sg.popup_notify(f"Stale element caught. Retrying (#password) {i+1}/{MAX_RETRIES}...", title="❌❌❌❌")

        # driver.implicitly_wait(20)
        # driver.find_element(By.XPATH, '//*[@id="password"]').send_keys(passwrd, Keys.ENTER)
        for i in range(MAX_RETRIES):
            try:
                password = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="password"]')))
                # driver.execute_script("arguments[0].click();", idSIButton9)
                password.send_keys(passwrd, Keys.ENTER)
                break
            except Exception as e:
                if i == MAX_RETRIES - 1:
                    raise
                sg.popup_notify(f"Stale element caught. Retrying (#password) {i+1}/{MAX_RETRIES}...", title="❌❌❌❌")

    userName, passwrd = LoginCred()
    InitialLogin(userName, passwrd)

    FilePath_TempOulook = Filepath_Temp
    DFCaseListOrig = pd.read_excel(FilePath_TempOulook, sheet_name="CasesToAppear")
    found = False
    MNC = []
    EDITOR = []
    STATUS = []
    for index, row in DFCaseListOrig.iterrows():
        SearchItem = row['MNC']
        Editor = row['EDITOR']
        time.sleep(5)
        # driver.find_element(By.CSS_SELECTOR, "#button#btt").click()
        driver.refresh()
        driver.implicitly_wait(15)
        SearchBar = driver.find_element(By.CSS_SELECTOR, "#searchTerms")  #button#btt'   .SS_Catchwords
        SearchBar.click()
        SearchBar.send_keys(Keys.CONTROL + "a", Keys.DELETE)  
        SearchBar.send_keys(SearchItem, Keys.ENTER)

        if SearchItem.startswith("("):
            # li:nth-child(4) > button > span > span:nth-child(1)
            driver.implicitly_wait(10)
            # div.splitacrosscontenttypemessage.inform
            Banner = driver.find_elements(By.CSS_SELECTOR, ".inform.splitacrosscontenttypemessage > div > span")
            if Banner:
                if 'AU Secondary Materials' in Banner[0].text:
                    pass
                
                else:
                    driver.find_element(By.CSS_SELECTOR, "li:nth-child(4) > button > span > span:nth-child(1)").click()

                driver.implicitly_wait(5)
                driver.execute_script(f"window.scrollBy(0, 300);")
                driver.implicitly_wait(5)
                SearchResult = driver.find_elements(By.CSS_SELECTOR, "[data-id='sr0'] [data-action='title']")[0]
                driver.implicitly_wait(5)
                if SearchResult:
                    if SearchItem in SearchResult.text:
                        found = True
                        rowVal = SearchItem
                else:
                    found = False
                    rowVal = SearchItem
            elif SearchItem in driver.find_element(By.XPATH, '//*[@id="content"]/div[2]/form/div[2]/ol/li[2]/div/h2/a').text:
                driver.implicitly_wait(5)
                found = True
                rowVal = SearchItem
            
            else:
                found = False
                rowVal = SearchItem

            driver.implicitly_wait(5)
            driver.execute_script(f"window.scrollBy(400, 0);")
            
        

        else:
            driver.implicitly_wait(5) # [data-id] .onecase .hit:nth-of-type(2)   [data-id='sr0'] [data-action='title'][href]
            InstanceOne = driver.find_elements(By.CSS_SELECTOR, "[data-id] .onecase .hit:nth-of-type(2)")
            Catchword = driver.find_elements(By.CSS_SELECTOR, ".SS_Catchwords") # div > p:nth-of-type(1)
            Des_Catchword = driver.find_elements(By.CSS_SELECTOR, "div > p:nth-of-type(1)")
            if InstanceOne:
                if SearchItem in InstanceOne[0].text:
                    driver.find_element(By.CSS_SELECTOR, "[data-id='sr0'] [data-action='title'][href]").click()
                    driver.execute_script(f"window.scrollBy(0, 600);")
                    driver.implicitly_wait(5)
                    
                    if Catchword:
                        if Des_Catchword:
                            found = True
                            rowVal = SearchItem
                        else:
                            found = False
                            rowVal = SearchItem
    
                    else:
                        found = False
                        rowVal = SearchItem
                 
            else:  # #document > section > div > header > p.SS_DocumentInfo > a
                driver.execute_script(f"window.scrollBy(0, 600);")
                driver.implicitly_wait(5)
                Catchword = driver.find_elements(By.CSS_SELECTOR, ".SS_Catchwords")
                if Catchword:
                    if Des_Catchword:
                            found = True
                            rowVal = SearchItem
                    else:
                        found = False
                        rowVal = SearchItem
                else:
                    found = False
                    rowVal = SearchItem
                
        driver.execute_script("window.scrollBy(0, -800);")
        print(rowVal,found)          
        MNC.append(rowVal)
        EDITOR.append(Editor)
        STATUS.append("Y" if found else "N")         
        time.sleep(2.75)
    CASE_DF = {
        'MNC': MNC,
        'EDITOR': EDITOR,
        'STATUS': STATUS
    }
    DTF1 = pd.DataFrame(CASE_DF)
    #DTF = DTF.drop(0).reset_index(drop=True)
    DTF1.index = DTF1.index + 1  

    print(DTF1)  #  CasesSchedInLA

    with pd.ExcelWriter(Filepath_Temp,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
            DTF1.to_excel(writer, sheet_name="CasesSchedInLA", index=False)

    driver.quit()   

def EmailGenerate():

    pathDrive = f"C:\\Users\\{LegalID}\\Reed Elsevier Group ICO Reed Elsevier Inc\\OG-CaseBase shared folders - Legal Express\\Legal Express Tracker_Test.xlsx"
    
    LETracker = pd.read_excel(pathDrive, sheet_name="2025 LE Tracker")
    File_Temp1 = pd.read_excel(Filepath_Temp, sheet_name="CasesToAppear")
    File_Temp = pd.read_excel(Filepath_Temp, sheet_name="CasesDidNotAppear")

    mnc_values = File_Temp['MNC'].tolist()
    mnc_values2 = File_Temp1['MNC'].tolist()
    LETracker_DF = LETracker[LETracker['Citation'].isin(mnc_values)]
    LETracker_DF2 = LETracker[LETracker['Citation'].isin(mnc_values2)]


    LETracker_DF = LETracker_DF[['Citation', 'Editor','Date Assigned', 'Date of "Send to CA"', 'Date to appear in LE Email Alert', 'If N, reasons and/or actions taken']]
    LETracker_DF.columns = ['Citation', 'Editor', 'Date Assigned', 'Date of Sending to CA', 'Date to appear in Legal Express', 'Remarks']
    # LETracker_DF['Date Assigned'] = pd.to_datetime(LETracker_DF['Date Assigned'], errors='coerce').dt.strftime('%m/%d/%Y')
    # LETracker_DF['Date of Sending to CA'] = pd.to_datetime(LETracker_DF['Date of Sending to CA'], errors='coerce').dt.strftime('%m/%d/%Y')
    # LETracker_DF['Date to appear in Legal Express'] = pd.to_datetime(LETracker_DF['Date to appear in Legal Express'], errors='coerce').dt.strftime('%m/%d/%Y')
    LETracker_DF['Date Assigned'] = pd.to_datetime(LETracker_DF['Date Assigned'], errors='coerce')
    LETracker_DF['Date Assigned'] = LETracker_DF['Date Assigned'].dt.strftime('%d-%b-%y')
    LETracker_DF['Date of Sending to CA'] = pd.to_datetime(LETracker_DF['Date of Sending to CA'], errors='coerce')
    LETracker_DF['Date of Sending to CA'] = LETracker_DF['Date of Sending to CA'].dt.strftime('%d-%b-%y')
    LETracker_DF['Date to appear in Legal Express'] = pd.to_datetime(LETracker_DF['Date to appear in Legal Express'], errors='coerce')
    LETracker_DF['Date to appear in Legal Express'] = LETracker_DF['Date to appear in Legal Express'].dt.strftime('%d-%b-%y')
    LETracker_DF = LETracker_DF.reset_index(drop=True)
    LETracker_DF.index = LETracker_DF.index + 1

    LETracker_DF2 = LETracker_DF2[['Citation', 'Editor', 'Date Assigned', 'Date of "Send to CA"', 'Date to appear in LE Email Alert', 'If N, reasons and/or actions taken']]
    LETracker_DF2.columns = ['Citation', 'Editor', 'Date Assigned', 'Date of Sending to CA', 'Date to appear in Legal Express', 'Remarks']
    #print(LETracker_DF2)
    # LETracker_DF2['Date Assigned'] = pd.to_datetime(LETracker_DF2['Date Assigned']).dt.strftime('%m/%d/%Y')
    # LETracker_DF2['Date of Sending to CA'] = pd.to_datetime(LETracker_DF2['Date of Sending to CA']).dt.strftime('%m/%d/%Y')
    # LETracker_DF2['Date to appear in Legal Express'] = pd.to_datetime(LETracker_DF2['Date to appear in Legal Express']).dt.strftime('%m/%d/%Y')
    LETracker_DF2['Date Assigned'] = pd.to_datetime(LETracker_DF2['Date Assigned'], errors='coerce')
    LETracker_DF2['Date Assigned'] = LETracker_DF2['Date Assigned'].dt.strftime('%d-%b-%y')
    LETracker_DF2['Date of Sending to CA'] = pd.to_datetime(LETracker_DF2['Date of Sending to CA'], errors='coerce')
    LETracker_DF2['Date of Sending to CA'] = LETracker_DF2['Date of Sending to CA'].dt.strftime('%d-%b-%y')
    LETracker_DF2['Date to appear in Legal Express'] = pd.to_datetime(LETracker_DF2['Date to appear in Legal Express'], errors='coerce')
    LETracker_DF2['Date to appear in Legal Express'] = LETracker_DF2['Date to appear in Legal Express'].dt.strftime('%d-%b-%y')
    LETracker_DF2 = LETracker_DF2.reset_index(drop=True)
    LETracker_DF2.index = LETracker_DF2.index + 1

    # with pd.ExcelWriter(Filepath_Temp,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
    #     LETracker_DF.to_excel(writer, sheet_name="EmailAttach1")  

    with pd.ExcelWriter(Filepath_Temp,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
        LETracker_DF2.to_excel(writer, sheet_name="EmailPrevWorkingDay")

    #PrevWorkingDay = LETracker_DF2['Date of Sending to CA'].iloc[0]  #1 08/26/2024 Name: Date of Sending to CA, dtype: object,
    CurrDayValue =LETracker_DF2['Date to appear in Legal Express'].iloc[0]
    current_year = datetime.now().year
    complete_date_string = f"{CurrDayValue}"
    curr_date = pd.to_datetime(complete_date_string, format='%d-%b-%y')
    CurrDayValue = curr_date.strftime('%m/%d/%Y')

    print(CurrDayValue)
    #CurrDayValue = CurrDayValue.strftime('%m/%d/%Y')

    LETracker['Date to appear in LE Email Alert'] = pd.to_datetime(
        LETracker['Date to appear in LE Email Alert'], 
        format='%m/%d/%Y', 
        errors='coerce'
    )

    LETracker = LETracker.dropna(subset=['Date to appear in LE Email Alert'])

    filtered_LETracker = LETracker[LETracker['Date to appear in LE Email Alert'] > CurrDayValue]

    filtered_LETracker['Date to appear in LE Email Alert'] = filtered_LETracker['Date to appear in LE Email Alert'].dt.strftime('%m/%d/%Y')

    NextDayLETrackerValue = filtered_LETracker['Date to appear in LE Email Alert'].iloc[0]

    NextDay_LETracker = LETracker[LETracker['Date to appear in LE Email Alert'] == NextDayLETrackerValue]

    columns_to_show = ['Citation', 'Judgment date/Date Recorded', 'Editor', 'Date of "Send to CA"', 'Date to appear in LE Email Alert']
    NextDay_LETracker = NextDay_LETracker[columns_to_show]
    NextDay_LETracker.columns = ['Citation', 'Date of Judgment', 'Editor', 'Date of Sending to CA', 'Date to appear in Legal Express']
    # NextDay_LETracker['Date of Judgment'] = pd.to_datetime(NextDay_LETracker['Date of Judgment']).dt.strftime('%d-%b-%y')
    # NextDay_LETracker['Date of Sending to CA'] = pd.to_datetime(NextDay_LETracker['Date of Sending to CA']).dt.strftime('%d-%b-%y')
    # NextDay_LETracker['Date to appear in Legal Express'] = pd.to_datetime(NextDay_LETracker['Date to appear in Legal Express']).dt.strftime('%d-%b-%y')
    NextDay_LETracker['Date of Judgment'] = pd.to_datetime(NextDay_LETracker['Date of Judgment'], errors='coerce')
    NextDay_LETracker['Date of Judgment'] = NextDay_LETracker['Date of Judgment'].dt.strftime('%d-%b-%y')
    NextDay_LETracker['Date of Sending to CA'] = pd.to_datetime(NextDay_LETracker['Date of Sending to CA'], errors='coerce')
    NextDay_LETracker['Date of Sending to CA'] = NextDay_LETracker['Date of Sending to CA'].dt.strftime('%d-%b-%y')
    NextDay_LETracker['Date to appear in Legal Express'] = pd.to_datetime(NextDay_LETracker['Date to appear in Legal Express'], errors='coerce')
    NextDay_LETracker['Date to appear in Legal Express'] = NextDay_LETracker['Date to appear in Legal Express'].dt.strftime('%d-%b-%y')
    NextDay_LETracker = NextDay_LETracker.reset_index(drop=True)
    NextDay_LETracker.index = NextDay_LETracker.index + 1 


    # with pd.ExcelWriter(Filepath_Temp,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
    #         NextDay_LETracker.to_excel(writer, sheet_name="EmailAttach2")
    print(NextDay_LETracker)
    #os.startfile(currentFileLocation)
# ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

LegalID = getpass.getuser().upper()
#currentFileLocation = f"C:\\Users\\{LegalID}\\Reed Elsevier Group ICO Reed Elsevier Inc\\OG-CaseBase shared folders - Legal Express\\LE Monitoring BOT"   # os.getcwd()
currentFileLocation = os.getcwd()   # os.getcwd()


pathDrive = f"C:\\Users\\{LegalID}\\Reed Elsevier Group ICO Reed Elsevier Inc\\OG-CaseBase shared folders - Allocation documents\\Daily Case Allocation Macro\\Daily Case Allocation 2025.xlsm" 
FilePath = pathDrive
# Filepath_Temp = currentFileLocation + "\\Temp\\" + "Temp.xlsx" # C:\Users\DELCAMLC\Reed Elsevier Group ICO Reed Elsevier Inc\OG-CaseBase shared folders - Legal Express\LE Monitoring BOT
Filepath_Temp = f"C:\\Users\\{LegalID}\\Reed Elsevier Group ICO Reed Elsevier Inc\\OG-CaseBase shared folders - Legal Express\\LE Monitoring BOT" + "\\Temp\\" + "Temp.xlsx"
Filepath_Temp = Filepath_Temp
#Filepath_Temp = os.getcwd()
#Filepath_Temp = Filepath_Temp + "\\Temp\\" + "Temp.xlsx"
FileTempOpen = f"C:\\Users\\{LegalID}\\Reed Elsevier Group ICO Reed Elsevier Inc\\OG-CaseBase shared folders - Legal Express\\LE Monitoring BOT"

chrome_service = ChromeService()
options = ChromeOptions()
#options = Options()
options.add_argument("--force-device-scale-factor=0.65")
options.add_argument("--start-maximized")
#service = Service(EdgeChromiumDriverManager().install())

#options.add_argument("--headless")
#options.add_argument("--window-position=-4000,-4000")

layout = [
    [sg.HSep()],
    [sg.Button('Collect Daily Allocated Citations/Journals', size=(34, 2))],
    [sg.HSep()],
    [sg.Button('Check in Email Alert', size=(34, 2))],
    [sg.HSep()],
    [sg.Button('Check in Lexis Advance', size=(34, 2))],
    [sg.HSep()]
    # [sg.Button('Exit', size=(15, 2))]
]

window = sg.Window('Legal Express Tracker Bot', layout, size=(310,190))

event, values = window.read()

while True:   
    event, values = window.read()
    if event == sg.WIN_CLOSED or event == 'Exit':
        sys.exit()
        #window.close()
        
    elif event.startswith('Collect Daily Allocated Citations/Journals'):
        CaseTransferData()
        UpdateOutlookFile()
        sg.popup_notify("Done.", title="Done!")
    elif event.startswith('Check in Email Alert'):
        CompareEmailAlert()
        sg.popup_notify("Done checking Email Alert.", title="Done...")

    elif event.startswith('Check in Lexis Advance'):
        CheckCiteLA()
        EmailGenerate()
        sg.popup_notify("Done checking in Lexis Advance.", title="Done...")
        os.startfile(FileTempOpen)

