import sys
# dir_path = "D:/YU/ScriptCodez/"
dir_path = "C:/Users/Administrator/Documents/Python_Automations/"
sys.path.append(dir_path)
from credentials import  *
from whatsapp_configuration import *


def whatsapp_sign_in(whatsapp_owner):
    def kill_browser(process_name="chrome"):

        """Kill all browser and driver processes."""
        for proc in psutil.process_iter(['pid', 'name']):
            try:
                if process_name.lower() in proc.info['name'].lower():
                    os.kill(proc.info['pid'], signal.SIGTERM)
            except Exception:
                pass

    try:
        kill_browser("chrome")
        print("Running browser killed")
    except:
        print("No Running browser, proceed")
        pass
    #whatsapp
    Options=webdriver.ChromeOptions()
    Options.add_experimental_option("detach", True)
    Options.add_argument(whatsapp_owner)
    # Options.headless = True  # Enable headless mode

    chrome_install = ChromeDriverManager().install()

    folder = os.path.dirname(chrome_install)
    chromedriver_path = os.path.join(folder, "chromedriver.exe")

    Service = webdriver.ChromeService(chromedriver_path)

    browser=webdriver.Chrome(service=Service, options = Options)
    
    browser.get('https://web.whatsapp.com/')
   
    return browser


MIN_FILE_SIZE_BYTES = 60 * 1024
def whatsapp_share(recipient_group, wsp_message, wsp_file, directory, profile_owner):
    browser = whatsapp_sign_in(profile_owner)
    group_data = {}

    for group, message, file in zip(recipient_group, wsp_message, wsp_file):
        file_path = os.path.join(directory, file)
        if not os.path.exists(file_path):
            print(f"⏭️ Skipping '{file}' for '{group}': file not found.")
            continue

        file_size = os.path.getsize(file_path)
        if file_size <= MIN_FILE_SIZE_BYTES:
            print(f"⏭️ Skipping '{file}' for '{group}': size ({file_size} bytes) is not > {MIN_FILE_SIZE_BYTES} bytes.")
            continue

        if group not in group_data:
            group_data[group] = []
        group_data[group].append((message, file_path))

    if not group_data:
        print("No files met the size requirement (> 60 KB). Nothing sent.")
        return

    for group_name, messages_and_files in group_data.items():
        # --- 1. SEARCH & SELECT GROUP (Done once per group) ---
        print(f"Searching for group: {group_name}")
        search_xpath = '//*[@aria-label="Search or start a new chat"]'
        search_box = WebDriverWait(browser, 500).until(
            EC.presence_of_element_located((By.XPATH, search_xpath))
        )
        search_box.clear()
        time.sleep(3)

        pyperclip.copy(group_name)
        search_box.send_keys(Keys.SHIFT, Keys.INSERT)
        time.sleep(2)

        group_xpath = f'//*[@title="{group_name}"]'
        group_title = WebDriverWait(browser, 500).until(
            EC.presence_of_element_located((By.XPATH, group_xpath))
        )

        browser.execute_script("arguments[0].scrollIntoView();", group_title)
        group_title.click()
        time.sleep(5)

        # --- 2. INNER LOOP: SEND ALL FILES AND MESSAGES ---
        for msg, file_path in messages_and_files:
            print(f"Sending file '{os.path.basename(file_path)}' and message to {group_name}...")

            txt_xpath = '//*[@aria-placeholder="Type a message"]'
            txt_box = WebDriverWait(browser, 35).until(
                EC.presence_of_element_located((By.XPATH, txt_xpath))
            )

            img = Image.open(file_path)
            copy_img_to_clipboard(img)

            time.sleep(1)
            txt_box.send_keys(Keys.CONTROL, 'v')
            time.sleep(3)

            wait = WebDriverWait(browser, 25)

            # 1. Wait until visible & clickable (not just present in the DOM)
            msg_box = wait.until(
                EC.element_to_be_clickable((By.XPATH, '(//*[@aria-label="Add a caption"])[1]'))
            )

            # 2. Focus the box explicitly
            msg_box.click()
            time.sleep(1)  # Optional: small delay to ensure focus
            msg_box.clear()  # Optional: clear any pre-existing text
            time.sleep(1)  # Optional: small delay after clearing

            # 3. Copy text cleanly
            pyperclip.copy(str(msg))

            # 4. Paste (use Keys.CONTROL, "v" if SHIFT+INSERT is inconsistent in your browser/app)
            msg_box.send_keys(Keys.SHIFT, Keys.INSERT)

            # 5. Wait until the box actually contains text before sending
            wait.until(lambda d: len((msg_box.get_attribute("value") or msg_box.text or "").strip()) > 0)

            # 6. Send (if this app sends via Enter)
            msg_box.send_keys(Keys.RETURN)
            print(f"Message sent to {group_name}: {msg}")


            # send_button = WebDriverWait(browser, 25).until(
            #     EC.element_to_be_clickable(
            #         (By.XPATH, '//*[@aria-label="Send 1 selected"]')
            #     )
            # )
            # send_button.click()
            # print(f"File sent to {group_name}")
            # 7. Wait until the latest outgoing message shows a single or double tick via aria-label
            time.sleep(10)  # Optional: small delay to allow message to be sent

    print("Image sent via WhatsApp. Browser exiting (or proceeding with next steps)...")