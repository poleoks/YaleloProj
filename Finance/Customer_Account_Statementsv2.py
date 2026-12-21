import os
import sys
import random
import glob


save_dir = "C:/Users/Administrator/Documents/Python_Automations/"
# save_dir = "D:/YU/ScriptCodez/"

sys.path.append(f'{save_dir}')
from credentials import *   

from powerbi_sign_in_file import *
from datetime import datetime#, timedelta
from selenium.common.exceptions import TimeoutException


date_today=datetime.today().day
month_num=datetime.today().month
year=datetime.today().year
# Format the date as "mm/dd/yyyy" using strftime()
formatted_date = datetime.today().strftime('%m/%d/%Y')
end_date= datetime.today()

start_date= datetime.today() - timedelta(days=60)
start_date= start_date.strftime('%Y-%m-%d')
print(formatted_date)

download_path="C:/Users/Administrator/Downloads/"
download_address = os.path.join(download_path, "Customer account statement*.pdf")
from gmail_sender import gmail_function
# for d in glob.glob(download_address):
#     if os.path.exists(d):
#         os.remove(d)
#         print(f"Deleted file: {d}")
#     else:
#         print(f"File not found: {d}")




customer_list = [
    {"customer": "YUCS007697", "name": "Kampala Serena ", "email": "poleoks@gmail.com"},#jeanne.ahairwe@serenahotels.com"},
    {"customer": "YUCS004247", "name": "D A Fish and More Freshness Uganda", "email": "poleoks@gmail.com"},#kiyingirichard32@gmail.com"},
    {"customer": "YUCS002280", "name": "Rhino Restaurant ", "email": "poleoks@gmail.com"},#Info@comforthotel.co.ug"},
    {"customer": "YUCS002701", "name": "Hotel la Vena ", "email": "poleoks@gmail.com"},#lavenahotel81@gmail.com"},
    {"customer": "YUCS002169", "name": "Kalanoga resort ", "email": "poleoks@gmail.com"},#reservations@kalanoga.com"},
    {"customer": "YUCS002260", "name": "Forest Park resort ", "email": "poleoks@gmail.com"},#forestparkresort@gmail.com"},
    {"customer": "YUCS002289", "name": "Natures green resort ", "email": "poleoks@gmail.com"},#ybirigwa@yahoo.com"},
    {"customer": "YUCS003081", "name": "Zal Psalms resort ", "email": "poleoks@gmail.com"},#zalpalms@gmail.com"},
    {"customer": "YUCS002925", "name": "Caramel café ", "email": "poleoks@gmail.com"},#caramelacc2018@gmail.com"},
    {"customer": "YUCS002185", "name": "Fresh Kyenyanja ", "email": "poleoks@gmail.com"},#benardnsengiyunva@gmail.com"},
    {"customer": "YUCS002095", "name": "Jinja Sailing Club ", "email": "poleoks@gmail.com"},#accounts@jinjasailingclub.com"},
    {"customer": "YUCS007125", "name": "MADA HOLDINGS ( JINJA NILE RESORT", "email": "poleoks@gmail.com"},#fcug@madahotels.com"},
    {"customer": "YUCS001610", "name": "Bertha's Kitchen", "email": "poleoks@gmail.com"},#berthamusinguzi@gmail.com"},
    {"customer": "YUCS002155", "name": "Oakridge catering  and hospitality ", "email": "poleoks@gmail.com"},#oaksridge.hosp@gmail.com"},
    {"customer": "YUCS001951", "name": "Latitude Zero Degrees Limited", "email": "poleoks@gmail.com"},#0accounts2@thelatitudehotels.com"},
    {"customer": "YUCS002244", "name": "Sokony Africa Limited", "email": "poleoks@gmail.com"},#accounts@qualityhill.biz,eowora@lepetitvillage.net,pnamususwa@lepetitvillage.net"},
    {"customer": "YUCS001733", "name": "Mapenzi Grill", "email": "poleoks@gmail.com"},#Jeraldoboth14@gmail.com"},
    {"customer": "YUCS001911", "name": "Extreme park Busiika", "email": "poleoks@gmail.com"},#Accounts@extremeadventures.co.ug"},
    {"customer": "YUCS002175", "name": "Villa Kololo", "email": "poleoks@gmail.com"},#finance.villakololo@gmail.com"},
    {"customer": "YUCS004127", "name": "Great Habib ", "email": "poleoks@gmail.com"}#minahnabs@gmail.com"}
    ]
for customer, name_, gmail_ac in [(x['customer'], x['name'], x['email']) for x in customer_list]:
    print(customer, name_, gmail_ac)

    time.sleep(3)
    browser.get('https://fw-d365-prod.operations.dynamics.com/?cmp=yu&mi=CustTableListPage')

    time.sleep(3)
    Customer_filt=WebDriverWait(browser, 20).until(
         EC.presence_of_element_located((By.XPATH, '//*[@Name="QuickFilterControl_Input"]'))
    )
    Customer_filt.click()
    time.sleep(1)
    Customer_filt.clear()
    time.sleep(1)
    Customer_filt.send_keys(customer)
    print(f"Searching for {name_}...")
    time.sleep(3)
    xpath = '//*[@id="custtablelistpage_1_QuickFilterControl_listbox_item0"]'

    option = WebDriverWait(browser, 20).until(
        EC.visibility_of_element_located((By.XPATH, xpath))
        )
    time.sleep(1)

    browser.execute_script(
        "arguments[0].scrollIntoView({block: 'center'});", option
    )
    time.sleep(1)
    ActionChains(browser).move_to_element(option).click().perform()
    time.sleep(3)

    WebDriverWait(browser, 15).until(
            EC.presence_of_element_located((By.XPATH, '(//*[@focusable="false"])[1]'))
            ).click()
    time.sleep(5)
    #open account details

    xpath = '//*[@name="mibCustAccountStatementExt"]'
    element = WebDriverWait(browser, 15).until(
        EC.element_to_be_clickable((By.XPATH, xpath))
    )
    # ActionChains(browser).double_click(element).perform()
    element.click()
    try:
        WebDriverWait(browser, 15).until(
            EC.presence_of_element_located((By.XPATH, '//*[@aria-expanded="true" and @aria-label="Parameters"]'))
        )
        pass
    except TimeoutException:
        WebDriverWait(browser, 15).until(
            EC.presence_of_element_located((By.XPATH, '//*[@aria-expanded="false" and @aria-label="Parameters"]'))
        ).click()
    
    optionx=WebDriverWait(browser, 15).until(
        EC.element_to_be_clickable((By.XPATH, '//input[@name="Fld2_1"]'))
    )
    optionx.click()
    time.sleep(1)
    optionx.clear()
    time.sleep(1)
    optionx.send_keys("CP")
    time.sleep(1)
    
    

    WebDriverWait(browser, 15).until(
        EC.presence_of_element_located((By.XPATH, "//*[@class='button-label' and text()='OK']"))
    ).click()
    print(f"Clicked on account details for {name_}...")
    time.sleep(5)


    max_attempts = 5

    for attempt in range(1, max_attempts + 1):
        # try:        
        #     for d in download_address:
        #         os.remove(d)
        #         print(f"Deleted file: {d}")
        #     else:
        #         print(f"File not found: {d}")
        # except Exception as e:
        #     print(f"Error deleting file: {e}")   
        import os

        download_path = r"C:/Users/Administrator/Downloads"
        base_pattern = "Customer account statement*"
        extensions = (".pdf", ".crdownload", ".tmp")

        matched_files = []
        for ext in extensions:
            pattern = os.path.join(download_path, f"{base_pattern}{ext}")
            matched_files.extend(glob.glob(pattern))

        for file_path in matched_files:
            try:
                os.remove(file_path)
                print(f"Removed: {file_path}")
            except OSError as e:
                print(f"Could not remove {file_path}: {e}")        
        
         
        number = random.randint(1, 10)
        numbere = random.randint(1, 10)
        start_date = (datetime.today() - timedelta(days=attempt+60+number)).strftime('%m/%d/%Y')
        end_date = (datetime.today() + timedelta(days=attempt+numbere)).strftime('%m/%d/%Y')
        try:
            time.sleep(attempt * 10)
            print(f"Attempt {attempt} for {name_}...")

            # Click on the "Account Statement" button
            try:
                stmt  =WebDriverWait(browser, 15).until(
                    EC.presence_of_element_located((By.XPATH, '//*[@name="mibCustAccountStatementExt"]'))
                    )
                try:
                    stmt.click()
                    print(f"Clicked on account statement button for {name_}...")
                except Exception as e:
                    print(f"Error clicking on account statement button for {name_}: {e}")
            except TimeoutException:
                print(f"Attempt {attempt} unsuccessful for {name_}")
          
            print(f"Generating account statement for {name_}...")

            # Select the date range for the statement
            sd= WebDriverWait(browser, 15).until(
                EC.presence_of_element_located((By.XPATH, '(//*[@aria-controls="ui-datepicker-div"])[1]'))
                )
            sd.click()
            time.sleep(1)
            sd.send_keys(Keys.CONTROL, "a")
            sd.send_keys(start_date)
            time.sleep(1)
            sd.send_keys(Keys.TAB)

            print(f"Selecting start date for {name_}...")
            time.sleep(2)
            # Select the end date for the statement
            ed= WebDriverWait(browser, 5).until(
                EC.presence_of_element_located((By.XPATH, '(//*[@aria-controls="ui-datepicker-div"])[2]'))
                )
            ed.click()
            time.sleep(1)
            ed.send_keys(Keys.CONTROL, "a")
            ed.send_keys(end_date)
            time.sleep(1)
            ed.send_keys(Keys.TAB)
            
            print(f"Selecting end date for {name_}...")
            time.sleep(2)

            # Click the "OK" button to generate the statement
            WebDriverWait(browser, 5).until(
                EC.presence_of_element_located((By.XPATH, '//*[contains(text(),"OK")]'))
                ).click()
            print(f"Account statement generation for {name_} has started.")
            time.sleep(5)  # Wait for the statement to be generated 
            #Click on the "Export" button to export the statement to Excel
            # Confirm processing operation
            WebDriverWait(browser, 15).until(
                 EC.presence_of_element_located(
                      (By.XPATH, '(//*[contains(text(),"Processing operation - Customer account statement")])[1]'))
                      )

            print(f"SUCCESS: Statement generation started for {name_}")
            break

        except TimeoutException:
            print(f"Attempt {attempt} unsuccessful for {name_}")

    WebDriverWait(browser, 215).until(
         EC.presence_of_element_located((By.XPATH, '//*[@class="button-label button-label-dropDown" and contains(@id,"PdfViewerExportMenuButton_label")]'))
         ).click()
    
    print(f"Clicking export button for {name_}...")

    #choose pdf option
    WebDriverWait(browser, 15).until(
         EC.presence_of_element_located((By.XPATH, '//*[@data-dyn-controlname="PdfViewerExportToPdfButton"]'))
         ).click()
    print(f"Exporting account statement to pdf for {name_}...")

    # WebDriverWait(browser, 15).until(
    #      EC.presence_of_element_located((By.XPATH, '//*[@data-dyn-controlname="SystemDefinedCloseButton"]'))
    #      ).click()
    download_address = glob.glob(
        os.path.join(download_path, "Customer account statement*.pdf")
    )

    # Wait for the file to download (this might need adjustments based on download time)
    download_path = r"C:/Users/Administrator/Downloads"
    base_pattern = "Customer account statement*"


    def download_finished(driver):
        pdf_files = glob.glob(os.path.join(download_path, f"{base_pattern}.pdf"))
        temp_files = (
            glob.glob(os.path.join(download_path, f"{base_pattern}.cr*"))
            + glob.glob(os.path.join(download_path, f"{base_pattern}.temp*"))
            + glob.glob(os.path.join(download_path, f"{base_pattern}.tmp*"))
        )

        # Wait until at least one PDF exists, no temp files remain, and file size is non-zero and stable
        if not pdf_files or temp_files:
            return False

        latest_pdf = max(pdf_files, key=os.path.getmtime)
        size_1 = os.path.getsize(latest_pdf)
        if size_1 == 0:
            return False

        time.sleep(0.5)
        size_2 = os.path.getsize(latest_pdf)
        return size_1 == size_2


    WebDriverWait(browser, 120).until(download_finished)
    
    


    # name the email subject
    subject = f"{name_} Accounts Statement - {formatted_date}"

    # Define the email function (dont call it email!)
    body = f"Greetings {name_},\nI trust this email finds you well.\nPlease find attached your statement for your reconciliation and subsequent payment upon completion.\nKindly ensure that this amount is settled promptly.\n\nYour cooperation will be greatly appreciated."
    # Define the file to attach

    # from YaleloProj.gmail_sender import gmail_function   
   

    # if download_address:
    attachment_path = "C:/Users/Administrator/Downloads/Customer account statement.pdf"
   
    gmail_function(
        f'{gmail_ac}', #, vguzman@yalelo.ug, btumwebaze@yalelo.ug, areasaleslead@yalelo.ug',
        subject_line=subject,
        email_body=body,
        attachment_path=attachment_path
    )
    print(f"Email sent to {name_} with attachment {attachment_path}")
    time.sleep(3)
    

    print(f"{name_} file deleted")
    time.sleep(2)
    # else:
    #     print("No customer account statement PDF found.")
   
time.sleep(10)
kill_browser("chrome")