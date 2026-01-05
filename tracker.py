import openpyxl
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import os
from dotenv import load_dotenv

load_dotenv()

EMAIL_ID = os.environ.get("EMAIL_ID")
PASSWORD = os.environ.get("PASSWORD")
EMAIL_ID2 = os.environ.get("EMAIL_ID2")


book = openpyxl.load_workbook('./attendance.xlsx') # loads the Excel sheet
sheet = book['Sheet1'] # Choose the sheet

r = sheet.max_row # counting number of rows / students
c = sheet.max_column # counting number of columns / subjects

resp = 1 # variable for looping for input
l1 = [] # list of students to remind
l2 = "" # to concatenate list of roll numbers with lack of attendance
l3 = [] # list of roll numbers with lack of attendance

staff_mails = [EMAIL_ID2, EMAIL_ID2,EMAIL_ID2 ] # staff mail ids
# Warning messages
m1 = "warning!!! you can take only one more day leave for CI class"
m2 = "warning!!! you can take only one more day leave for python class"
m3 = "warning!!! you can take only one more day leave for DM class"

def savefile():
    book.save('./attendance.xlsx')
    print("saved!")

def check(no_of_days, row_num, b):
    # to use the globally declared lists and strings
    global staff_mails
    global l2
    global l3

    l1.clear()
    l3.clear()
    l2 = ""


# Here no_of_days is No of absents for each student
    for student in range(0, len(row_num)):
        # if total no.of.leaves equals threshold
        if no_of_days[student] == 2:
            if b == 1:

                # mail_id appending
                l1.append(sheet.cell(row=row_num[student], column=2).value)
                mailstu(l1, m1)  # sending mail
            elif b == 2:
                l1.append(sheet.cell(row=row_num[student], column=2).value)
                mailstu(l1, m2)
            else:
                l1.append(sheet.cell(row=row_num[student], column=2).value)
                mailstu(l1, m3)

        # if total.no.of.leaves > threshold
        elif no_of_days[student] > 2:
            if b == 1:

                # adding roll no
                l2 = l2 + str(sheet.cell(row=row_num[student], column=1).value)
                # student mail_id appending
                l3.append(sheet.cell(row=row_num[student], column=2).value)
                subject = "CI"  # subject based on the code number

            elif b == 2:
                l2 = l2 + str(sheet.cell(row=row_num[student], column=1).value)
                l3.append(sheet.cell(row=row_num[student], column=2).value)
                subject = "Python"

            else:
                l2 = l2 + str(sheet.cell(row=row_num[student], column=1).value)
                l3.append(sheet.cell(row=row_num[student], column=2).value)
                subject = "Data Mining"

        # If threshold crossed, modify the message
        if l2 != "" and len(l3) != 0:
            # message for student
            msg1 = "you have lack of attendance in " + subject + " !!!"
            # message for staff
            msg2 = "the following students have lack of attendance in your subject : " + l2

            mailstu(l3, msg1)  # mail to students
            staff_id = staff_mails[b - 1]  # pick respective staff's mail_id
            mailstaff(staff_id, msg2)  # mail to staff

def mailstu(li, msg):
    from_id = EMAIL_ID
    pwd = PASSWORD
    s = smtplib.SMTP('smtp.gmail.com', 587, timeout=120)
    s.starttls()
    s.login(from_id, pwd)

    # for each student to warn send mail
    for i in range(0, len(li)):
        to_id = li[i]
        message = MIMEMultipart()
        message['Subject'] = 'Attendance report'
        message.attach(MIMEText(msg, 'plain'))
        content = message.as_string()
        s.sendmail(from_id, to_id, content)
    s.quit()
    print("mail sent to students")

def mailstaff(mail_id, msg):
    from_id = EMAIL_ID
    pwd = PASSWORD
    to_id = mail_id
    message = MIMEMultipart()
    message['Subject'] = 'Lack of attendance report'
    message.attach(MIMEText(msg, 'plain'))
    s = smtplib.SMTP('smtp.gmail.com', 587, timeout=120)
    s.starttls()
    s.login(from_id, pwd)
    content = message.as_string()
    s.sendmail(from_id, to_id, content)
    s.quit()
    print('Mail Sent to staff')

while resp == 1:
    print("1--->CI\n2--->Python\n3--->DM")

    # enter the corresponding number
    y = int(input("Enter subject :"))

    # no.of.absentees for that subject
    no_of_absentees = int(input('No.of.absentees :'))

    if no_of_absentees > 1:
        x = list(map(int, (input('roll nos :').split(' '))))
    else:
        x = [int(input('roll no :'))]

    # list to hold row of the student in Excel sheet
    row_num = []

    # list to hold total no.of leaves
    # taken by ith student
    no_of_days = []

    for student in x:

        for i in range(2, r + 1):

            if y == 1:
                if sheet.cell(row=i, column=1).value == student:
                    m = sheet.cell(row=i, column=3).value
                    m = m + 1
                    sheet.cell(row=i, column=3).value = m
                    savefile()
                    no_of_days.append(m)
                    row_num.append(i)

            elif y == 2:
                if sheet.cell(row=i, column=1).value == student:
                    m = sheet.cell(row=i, column=4).value
                    m = m + 1
                    sheet.cell(row=i, column=4).value = m
                    no_of_days.append(m)
                    row_num.append(i)

            elif y == 3:
                if sheet.cell(row=i, column=1).value == student:
                    m = sheet.cell(row=i, column=5).value
                    m = m + 1
                    sheet.cell(row=i, column=5).value = m
                    row_num.append(i)
                    no_of_days.append(m)

    check(no_of_days, row_num, y)
    print('Another subject ? \n1---->yes \n0--->no')
    resp = int(input('Enter your Choice : '))