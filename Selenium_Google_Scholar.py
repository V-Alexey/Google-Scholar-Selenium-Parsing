from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from bs4 import BeautifulSoup
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.options import Options
import time # To skow down not to get banned
import xlsxwriter

#Getting links that appear on the webpage in chrome 
def get_links (driver):
    links_list = []
    text_list = []
    el = driver.find_elements(By.CLASS_NAME,"gs_ri") 
    for i in range (len(el)):
        time.sleep(1)
        variable = el[i].find_element(By.CSS_SELECTOR, 'a').get_attribute('href')
        Text = el[i].find_element(By.CSS_SELECTOR, 'a').text
        text_list.append(Text)
        links_list.append(variable)
    return(links_list,text_list)

#Getting links to all pages
def get_all_pages(driver):
    page_driv = driver.find_elements(By.CLASS_NAME, 'gs_nma')
    all_pages = []
    for i in range(len(page_driv)):
        next_page = page_driv[i].get_attribute('href')
        all_pages.append(next_page)
    return(all_pages)


# Refer to the browser (aka driver). In brackets put the directory to your chrome or browser + options for browser to follow
service = Service()
options = webdriver.ChromeOptions()
options.add_experimental_option("detach", True)
options.add_argument('--ignore-certificate-errors-spki-list')
options.add_argument('log-level=3') #Ignore all the warnings that are useless
search_obj = 'how to Achieve SDG 11 by urban planning'               # What we are searching for


work_name = search_obj+'.xlsx'    # Declaring the excel file name
workbook = xlsxwriter.Workbook(work_name) # Create excel file
worksheet = workbook.add_worksheet('Links & Names') # Name sheet in excel file
headers = ['Name', 'Link'] 
worksheet.write_row(0, 0, headers) # Fill in the first row of excel file with the declared headers
col = 0
row = 1




# Searching 
driver = webdriver.Chrome(ChromeDriverManager().install())
driver.get('https://scholar.google.com/')
SearchBar = driver.find_element(By.ID, "gs_hdr_tsi")
time.sleep(1)
SearchBar.send_keys(search_obj,Keys.ENTER)
time.sleep(3)

fpage_links = get_links(driver)
save_list = []
for i in fpage_links:
    save_list.append(i)


print(f'THESE ARE THE 1 PAGE LINKS: {save_list[0]}')
print(f'THESE ARE THE 1 PAGE TEXTS: {save_list[1]}')

for elem in save_list[1]:
    col = 0
    worksheet.write(row, col, elem)
    row += 1
row = 1
for txt in save_list[0]:
    col = 1
    worksheet.write(row, col, txt)
    row += 1

page_list = get_all_pages(driver)
for i in range (len(page_list)):
    if str(page_list[i]) == 'None':
        continue
    else:
        page_links = get_links(driver)
        driver.get(page_list[i])
        to_list = []
        for o in page_links:
            to_list.append(o)
        print(f'THESE ARE THE {i+1} PAGE LINKS: {to_list[0]}')
        print(f'THESE ARE THE {i+1} PAGE TEXTS: {to_list[1]}')

        save_row = row
        for elem in to_list[1]:
            col = 0
            worksheet.write(row, col, elem)
            row += 1
        row = save_row
        for elem in to_list[0]:
            col = 1
            worksheet.write(row, col, elem)
            row += 1

workbook.close()
        