#%%
import sys
dir_path = 'C:/Users/Administrator/Documents/Python_Automations/'
# dir_path = 'D:/YU/ScriptCodez/'
sys.path.append(f'{dir_path}')
from powerbi_sign_in_file import *
from whatsapp_file_sign_in import *
#%%
my_date=datetime.datetime.today() 
yesterday= datetime.datetime.today() - timedelta(days=1)
print(yesterday)

day_of_the_week=calendar.day_name[my_date.weekday()]
day_of_the_week_num=datetime.datetime.today().weekday() #0 for Monday, 1 for Tuesday
month_start_date =my_date.replace(day=1).strftime('%m/%d/%Y')
month_end_date = my_date.strftime('%m/%d/%Y')
yesterday_date = yesterday.strftime('%m/%d/%Y')


print(yesterday_date)
week_start_date=my_date - timedelta(days=my_date.weekday())
week_end_date=week_start_date+timedelta(days=6)
sd_date=week_start_date-timedelta(days=7)
ed_date=week_end_date- timedelta(days=7)

sd_date=sd_date.strftime('%m/%d/%Y')
ed_date=ed_date.strftime('%m/%d/%Y')

week_start_date=week_start_date.strftime('%m/%d/%Y')
week_end_date=week_end_date.strftime('%m/%d/%Y')


print(f"Month start date: {sd_date}")
print(f"Month end date: {ed_date}")

print(f"week start date: {week_start_date}")
print(f"week end date: {week_end_date}")

current_time = str(datetime.datetime.now().time())

#%%
current_dir= f"{dir_path}"

# ss_name ='Feed.png'
ss_path=current_dir#+ss_name

# yesterday report
# report_url = "https://app.powerbi.com/groups/6514fc4d-2ddc-4df0-8cd7-1a6a5f7deed8/reports/e33a4d76-14e2-475d-b035-62fb4a47e444/dcb0352f39e3d11a9aba"
# today
report_url="https://app.powerbi.com/groups/6514fc4d-2ddc-4df0-8cd7-1a6a5f7deed8/reports/e33a4d76-14e2-475d-b035-62fb4a47e444/50e17e2aa4e3c53a2f4c"

# wait for report load
#%%

# Login and load Power BI report
pbi_sign_in(repo_url=report_url)

os.makedirs(dir_path, exist_ok=True)

jj_items = [
    'BS', 'GA', 'GB', 'GC', 'GD', 'GE', 'GF',
    'GG', 'GH', 'GI', 'NA', 'NB', 'NC', 'ND'
]

successful_screenshots = []

for jj in jj_items:
    try:
        elements = browser.find_elements(By.XPATH, f"//*[@title='{jj}']")

        if not elements:
            print(f"Skipping {jj}: Item not available.")
            continue

        elements[0].click()
        time.sleep(7)

        filename = f"{jj}_Feed.png"
        screenshot_path = os.path.join(dir_path, filename)

        if browser.save_screenshot(screenshot_path):
            successful_screenshots.append(filename)
            print(f"{jj} screenshot taken!")
        else:
            print(f"Failed to save screenshot for {jj}")

        time.sleep(2)

    except Exception as e:
        print(f"Error processing {jj}: {e}")
        continue

print(f"\nSuccessfully captured {len(successful_screenshots)} screenshots.")
print("Missing screenshots:", set(f"{jj}_Feed.png" for jj in jj_items) - set(successful_screenshots))

time.sleep(5)


# ==========================================
# WHATSAPP MESSAGES
# ==========================================

groups_t = [
    'Grow Out feeding'
] * 9 + [
    'Nursery YU'
] * 5 + [
    'FEED LOGISTICS'
] * 14 + [
    'Pole D&A'
]

messages_t = [
    'Platform: GA_Feed', 'Platform: GB_Feed',
    'Platform: GC_Feed', 'Platform: GD_Feed',
    'Platform: GE_Feed', 'Platform: GF_Feed',
    'Platform: GG_Feed', 'Platform: GH_Feed',
    'Platform: GI_Feed',

    'Platform: NA_Feed', 'Platform: NB_Feed',
    'Platform: NC_Feed', 'Platform: ND_Feed',
    'Platform: BS_Feed',

    'Platform: GA_Feed', 'Platform: GB_Feed',
    'Platform: GC_Feed', 'Platform: GD_Feed',
    'Platform: GE_Feed', 'Platform: GF_Feed',
    'Platform: GG_Feed', 'Platform: GH_Feed',
    'Platform: GI_Feed', 'Platform: NA_Feed',
    'Platform: NB_Feed', 'Platform: NC_Feed',
    'Platform: ND_Feed', 'Platform: BS_Feed',

    'Platform: GA_Feed'
]

files_t = [
    f"{jj}_Feed.png" for jj in [
        'GA', 'GB', 'GC', 'GD', 'GE', 'GF', 'GG',
        'GH', 'GI', 'NA', 'NB', 'NC', 'ND', 'BS',
        'GA', 'GB', 'GC', 'GD', 'GE', 'GF', 'GG',
        'GH', 'GI', 'NA', 'NB', 'NC', 'ND', 'BS',
        'GA'
    ]
]


# Check that lists are aligned
assert len(groups_t) == len(messages_t) == len(files_t), "WhatsApp lists have different lengths!"


# Only include messages whose screenshot exists
valid_messages = [
    (group, message, filename)
    for group, message, filename in zip(groups_t, messages_t, files_t)
    if filename in successful_screenshots
    and os.path.isfile(os.path.join(dir_path, filename))
]

if valid_messages:

    groups_valid, messages_valid, files_valid = zip(*valid_messages)

    print(f"\nSending {len(files_valid)} WhatsApp messages.")

    whatsapp_share(
        list(groups_valid),
        list(messages_valid),
        list(files_valid),
        dir_path,
        Yvone
    )

else:
    print("No screenshots available. WhatsApp messages not sent.")

print("\nProcess completed!")

browser.quit()
#%%
import os
import glob
dir_path_ = 'C:/Users/Administrator/Documents/Python_Automations/Production/'

for i in glob.glob(f"{dir_path_}*Feed.png"):
    os.remove(i)
    print(f"{i} removed successfully!")
print("All temp files removed successfully!")