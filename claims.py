import requests
import urllib.request
import ssl
import os
import openpyxl
import pandas as pd
import numpy as np
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
import time
import os
from selenium.webdriver.chrome.options import Options
from datetime import datetime

#driver options
op = Options()
op.add_argument("--headless")
op.add_argument("--disable-gpu")

#ssl context
ssl._create_default_https_context = ssl._create_stdlib_context
service = Service('C:/chromedriver/chromedriver.exe')

def download(url, name):
    driver = webdriver.Chrome(service=service, options=op)
    driver.get(url)
    html = driver.page_source
    driver.quit()
    idx = html.find("XlsxExport")
    if idx != -1:
        startmarker = 'href="'
        endmarker = '">Экспорт'
        hrefstart = html.find(startmarker, idx)
        hrefend = html.find(endmarker, hrefstart)
        if hrefstart!=-1 and hrefend!=-1:
            value = html[hrefstart+len(startmarker):hrefend]
            value = value.replace('amp;', '')
            urllib.request.urlretrieve("https://abit.s-vfu.ru"+value, name+".xlsx")
    else:
        print('404?')

bach_masks = [['Математика. Фундаментальные исследования и цифровая экономика','01.03.01'],
         ['Прикладная математика и информатика. Искусственный интеллект и анализ данных','01.03.02'],
         ['Прикладная математика и информатика. Математическое моделирование и вычислительная математика','01.03.02'],
         ['Прикладная математика и информатика. Искусственный интеллект и анализ данных ЦО ТОФСГС','01.03.02'],
         ['Прикладная математика и информатика. Математическое моделирование и вычислительная математика ЦО ТОФСГС','01.03.02'],
         ['Фундаментальная информатика и информационные технологии. Программная инженерия в искусственном интеллекте','02.03.02'],
         ['Информатика и вычислительная техника. Технологии разработки программного обеспечения','09.03.01'],
         ['Прикладная информатика. Прикладная информатика в государственном и муниципальном управлении','09.03.03'],
         ['Прикладная информатика. Прикладная информатика в экономике','09.03.03'],
         ['Инфокоммуникационные технологии и системы связи. Многоканальные телекоммуникационные системы ЦО МининновацийРСЯ','11.03.02'],
         ['Инфокоммуникационные технологии и системы связи. Многоканальные телекоммуникационные системы','11.03.02'],
         ['Педагогическое образование. Математика','44.03.01'],
         ['Педагогическое образование. Математика ЦО МОНРСЯ','44.03.01'],
         ['Педагогическое образование (с двумя профилями подготовки). Информатика и Математика','44.03.05'],
         ['Педагогическое образование (с двумя профилями подготовки). Информатика и Математика ЦО МОНРСЯ','44.03.05'],
         ['Информационная безопасность автоматизированных систем. Безопасность открытых информационных систем','10.05.03']]

mag_masks = [['Прикладная математика и информатика. Вычислительные технологии','01.04.02'],
           ['Прикладная математика и информатика. Перспективные методы искусственного интеллекта в сетях передачи и обработки данных','01.04.02'],
           ['Фундаментальная информатика и информационные технологии. Управление проектами в области информационных технологий','02.04.02'],
           ['Информатика и вычислительная техника. Управление разработкой программных продуктов','09.04.01'],
           ['Прикладная информатика. Прикладная информатика в экономике и управлении','09.04.03'],
           ['Прикладная информатика. Прикладная информатика в юриспруденции','09.04.03'],
           ['Педагогическое образование. Инновационные процессы и технологии в обучении математике','44.04.01'],
           ['Инноватика. Управление инновациями в условиях цифровой экономики','27.04.05']]

# позиции в таблице, тк в таблице нет названий в текстовом формате
mag_ids = [8, 10, 11, 22, 23, 24, 44, 10]

def claimsengine(boo='screen_boo', moo='screen_moo', mzo='screen_mzo', bachs='imi_bachs', mags='imi_mags', claimsname='claims', changes=False):
    #reading xlsx
    df_boo = pd.read_excel(boo+".xlsx")
    df_moo = pd.read_excel(moo+".xlsx")
    df_mzo = pd.read_excel(mzo+".xlsx")
    #proper format
    a = df_boo.to_numpy(dtype=object)
    b = df_moo.to_numpy(dtype=object)
    c = df_mzo.to_numpy(dtype=object)
    a[a=='nan'] = np.nan
    b[b=='nan'] = np.nan
    c[c=='nan'] = np.nan
    def cleansedf_before(a):
        for i in range(a.shape[0]):
            for j in range(a.shape[1]):
                x = a[i, j]
                if isinstance(x, str):
                    try:
                        a[i, j] = int(x)
                    except:
                        a[i, j] = x
                if isinstance(x, float) and np.isnan(x):
                    a[i, j] = 0
        return a
    a = cleansedf_before(a)
    b = cleansedf_before(b)
    c = cleansedf_before(c)

    #catch datetime.now()
    now = datetime.now().strftime('%d.%m.%Y %H:%M:%S')

    #declare bachelors and masters table
    bachs_sheet = np.zeros((len(bach_masks)+2, 26), dtype=object)
    bachs_sheet[0] = ['',now,'Плановый набор','','','','','','Подано зявлений','','','','','','Высший приоритет с учетом оригинала','','','','','','Оригиналы (по 1-му приоритету)','','','','','']
    bachs_sheet[1] = ['Код','Наименование','ОО','ОП','ОК','ЦП','СВК','ДОПОУ','ОО','ОП','ОК','ЦП','СВК','ДОПОУ','ОО','ОП','ОК','ЦП','СВК','ДОПОУ','ОО','ОП','ОК','ЦП','СВК','ДОПОУ']
    mags_sheet = np.zeros((len(mag_masks)+2, 14), dtype=object)
    mags_sheet[0] = ['',now,'Плановый набор','','','Подано зявлений','','','Высший приоритет с учетом оригинала','','','Оригиналы (по 1-му приоритету)','','']
    mags_sheet[1] = ['Код','Наименование','ОО','ДОПОУ','ЦП','ОО','ДОПОУ','ЦП','ОО','ДОПОУ','ЦП','ОО','ДОПОУ','ЦП']


    ### bachs and specialists segment ###

    N = 2
    for j in bach_masks:
        mask = np.any(a == j[0], axis=1)
        res = a[mask]
        idx = np.argmax(res[:, 14].astype(int))
        res = res[idx, np.newaxis, :]
        bachs_sheet[N] = [j[1], j[0], res[:, 8],res[:, 9],res[:, 10],res[:, 11],res[:, 12],res[:, 13],res[:, 14],res[:, 15],res[:, 16],res[:, 17],res[:, 18],res[:, 19],res[:, 20],res[:, 21],res[:, 22],res[:, 23],res[:, 24],res[:, 25],res[:, 26],res[:, 28],res[:, 29],res[:, 30],res[:, 31],res[:, 32]]
        N+=1
    colsum_bachs = np.zeros((24), dtype=object)
    for i in range(2, bachs_sheet.shape[0]):
        for j in range(2, bachs_sheet.shape[1]):
            try:
                colsum_bachs[j-2] += int(bachs_sheet[i, j])
            except:
                df = pd.DataFrame(bachs_sheet)
                df.to_excel('problem.xlsx', index=False, header=False)
                quit()

    ### bachelors and specialists segment ###

    ### masters segment ###

    N = 2
    for u, j in zip(mag_ids, mag_masks):
        if j==mag_masks[-1]:
            res = c[u]
        else:
            res = b[u]
        mags_sheet[N, :] = [j[1], j[0], res[6],res[7],res[8],res[9],res[10],res[11],res[12],res[13],res[14],res[15],res[17],res[18]]
        N+=1
    colsum_mags = np.zeros((12), dtype=object)
    for i in range(2, mags_sheet.shape[0]):
        for j in range(2, mags_sheet.shape[1]):
            try:
                colsum_mags[j-2] += int(mags_sheet[i, j])
            except:
                df = pd.DataFrame(mags_sheet)
                df.to_excel('problem.xlsx', index=False, header=False)
                quit()

    ### masters segment ###

    #add column sums for both sheets
    bachs_sheet = np.vstack([bachs_sheet, np.hstack([['', 'Итого'], colsum_bachs])])
    mags_sheet = np.vstack([mags_sheet, np.hstack([['', 'Итого'], colsum_mags])])

    #proper format
    def cleansedf_after(a):
        for i in range(a.shape[0]):
            for j in range(a.shape[1]):
                x = a[i, j]
                if isinstance(x, (list, np.ndarray)) and len(x)==1:
                    a[i, j] = x[0]
        return a
    
    today_date = datetime.now().strftime('%d_%m_%Y')

    #saving bachelors and masters tables in xlsx file
    bachs_sheet = cleansedf_after(bachs_sheet)
    mags_sheet = cleansedf_after(mags_sheet)
    
    if changes:
        df = pd.DataFrame(bachs_sheet)
        with pd.ExcelWriter(bachs+'_'+str(today_date)+'.xlsx', engine="xlsxwriter") as writer:
            df.to_excel(writer, index=False, header=False, sheet_name="Бакалавры и специалисты")
            workbook  = writer.book
            wrap_format = workbook.add_format({'text_wrap': True, 'valign': 'top'})
            center_format = workbook.add_format({'align': 'center', 'valign': 'vcenter'})
            worksheet = writer.sheets["Бакалавры и специалисты"]
            worksheet.set_column(1, 1, 60, wrap_format)
            for row in range(2, 19):
                for col in range(2, 26):
                    value = df.iat[row, col]
                    worksheet.write(row, col, value, center_format)
        df = pd.DataFrame(mags_sheet)
        with pd.ExcelWriter(mags+'_'+str(today_date)+'.xlsx', engine="xlsxwriter") as writer:
            df.to_excel(writer, index=False, header=False, sheet_name="Магистранты")
            workbook  = writer.book
            wrap_format = workbook.add_format({'text_wrap': True, 'valign': 'top'})
            center_format = workbook.add_format({'align': 'center', 'valign': 'vcenter'})
            worksheet = writer.sheets["Магистранты"]
            worksheet.set_column(1, 1, 60, wrap_format)
            for row in range(2, 11):
                for col in range(2, 13):
                    value = df.iat[row, col]
                    worksheet.write(row, col, value, center_format)


    #making claims only table
    claims = np.zeros((bachs_sheet.shape[0]+mags_sheet.shape[0]-2, 3), dtype=object)
    b1 = bachs_sheet[:-1, 0]
    b2 = bachs_sheet[:-1, 1]
    b3 = bachs_sheet[2:-1, 8] + bachs_sheet[2:-1, 9] + bachs_sheet[2:-1, 10] + bachs_sheet[2:-1, 11] + bachs_sheet[2:-1, 12] + bachs_sheet[2:-1, 13]
    print(b3.shape, bachs_sheet[:2, 8].shape)
    b3 = np.hstack([bachs_sheet[:2, 8], b3])
    m1 = mags_sheet[2:-1, 0]
    m2 = mags_sheet[2:-1, 1]
    m3 = mags_sheet[2:-1, 5] + mags_sheet[2:-1, 6] + mags_sheet[2:-1, 7]
    bach_sel = np.column_stack([b1, b2, b3])
    ans_bach = 0
    for i in range(2, bach_sel.shape[0]):
        ans_bach+=int(bach_sel[i, 2])
    bach_sel = np.vstack([bach_sel, ['', 'Итого БС', int(ans_bach)]])
    mags_sel = np.column_stack([m1, m2, m3])
    ans_mags = 0
    for i in range(0, mags_sel.shape[0]):
        ans_mags+=int(mags_sel[i, 2])
    mags_sel = np.vstack([mags_sel, ['', 'Итого МАГ', int(ans_mags)]])
    claims = np.vstack([bach_sel, mags_sel, ['', 'Итого', int(ans_bach+ans_mags)]])
    claims[1, 2] = ''
    if changes:
        df = pd.DataFrame(claims)
        with pd.ExcelWriter(claimsname+'_'+str(today_date)+'.xlsx', engine="xlsxwriter") as writer:
            df.to_excel(writer, index=False, header=False, sheet_name="Все заявления")
            workbook  = writer.book
            wrap_format = workbook.add_format({'text_wrap': True, 'valign': 'top'})
            center_format = workbook.add_format({'align': 'center', 'valign': 'vcenter'})
            worksheet = writer.sheets["Все заявления"]
            worksheet.set_column(1, 1, 60, wrap_format)
            worksheet.set_column(2, 2, 20, center_format)
    
    #always return total claims quantity
    ans = ans_bach+ans_mags

    return ans

download('https://abit.s-vfu.ru/screen#filial=1&form=1&level=1', 'screen_boo')
time.sleep(5)
download('https://abit.s-vfu.ru/screen#filial=1&form=1&level=3', 'screen_moo')
time.sleep(5)
download('https://abit.s-vfu.ru/screen#filial=1&form=2&level=3', 'screen_mzo')

claimsengine(changes=True)
