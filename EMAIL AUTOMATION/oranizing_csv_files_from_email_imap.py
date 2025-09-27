import imaplib
import os
from dotenv import load_dotenv
import email
import pandas as pd
from win10toast import ToastNotifier
from plyer import notification

#LOADING ENV FILE TO ACCESS THE PASSWORD
load_dotenv()

#SERVER AND USER CREDENTIALS
IMAP_SERVER = 'imap.gmail.com'
USER_EMAIL = 'parthcompiler@gmail.com'
USER_PASSWORD = os.getenv('EMAIL_PASSWORD')


#CONNECTING TO GMAIL VIA SSL
mail = imaplib.IMAP4_SSL(IMAP_SERVER)
mail.login(USER_EMAIL,USER_PASSWORD)
mail.select('inbox')

#Searching for mails
status,message = mail.search(None,'(FROM "sales@gmail.com" SUBJECT "sales report")')

#Fetching each Emails
for num in message[0].split():
    status,msg_data = mail.fetch(num,'(RFC822)')
    msg = email.message_from_bytes(msg_data[0][1])
    
    #Loopinf through elemets to get Attachment
    for part in msg.walk():
        if part.get_content_type() == 'text/csv' or part.get_filename().endswith('.csv'):
            with open(part.get_filename(),'wb') as f:
                f.write(part.get_payload(decode=True))


#Path to the donloaded CSV
csv_file = 'salses_report_2025-09-28.csv'

#Path to the master Excel File
master_file = "master_sales.xlsx"


#Reading the csv
df_new = pd.read_csv(csv_file)
print(df_new.head()) #viewing the csv file sample


if (os.path.exists(master_file)):
    #Reading the master Excel file
    df_master = pd.read_excel(master_file)

    #Appending new data
    df_master = pd.concat([df_master,df_new] ,ignore_index=True)
    
else:
    #If master file does not exist,use new CSV as master
    df_master = df_new
    

#Saving the updated file
df_master.to_excel(df_master,index=False)



#Sending the notification 

toaster = ToastNotifier()
toaster.show_toast(
    "Sales Report Update",
    "Master excel File Updated✔️",
    duration=5
)

notification.notify(
    title = "Sales Report Update",
    message = "Master Excel file has been updated!✔️",
    timeout = 5
)

print("master file updated successfully")