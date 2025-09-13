import pandas as pd
import win32com.client as win32
import os
EXCEL_FILE="alisteler.xlsx"
EK_DOSYASI=r"C:\project\oto_mail_gonder\Ekler"


# Excelden Okuma
df_firmalar = pd.read_excel(EXCEL_FILE, sheet_name="Firmalar")
df_cc= pd.read_excel(EXCEL_FILE, sheet_name="CC")
df_konu=pd.read_excel(EXCEL_FILE, sheet_name="Konu")
df_metin  = pd.read_excel(EXCEL_FILE, sheet_name="Metin")

#Firma Adresleri

firma_mailleri=df_firmalar["FirmaMail"].dropna().tolist()

#CC adresleri

cc_listesi=df_cc["CC"].dropna().tolist()


#Konu

konu=df_konu["KonuBaşlığı"].dropna().iloc[0]

#Metin

metin_listeli=df_metin["AtılacakMail"].dropna().tolist()

body="\n".join(str(line) for line in metin_listeli)


# Outlook Başlat

outlook = win32.Dispatch("Outlook.Application")

# Her Firmaya Ayrı mail aç
for firma_mail in firma_mailleri:
    mail = outlook.CreateItem(0) # Yeni mail
    mail.To = firma_mail
    mail.CC="; ".join(cc_listesi)
    mail.Subject= konu
    mail.Body=body # Plain text. istenirse html de yapılabilir.

    if os.path.exists(EK_DOSYASI):
        for filename in os.listdir(EK_DOSYASI):
            filepath = os.path.join(EK_DOSYASI, filename)
            if os.path.isfile(filepath):
                mail.Attachments.Add(filepath)
    
    mail.Display()
