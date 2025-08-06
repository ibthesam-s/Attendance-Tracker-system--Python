import openpyxl
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText

book = openpyxl.load_workbook('attendance.xlsx')
sheet = book['Sheet1']
r= sheet.max_row
c = sheet.max_column
resp = 1
l1 =[]
l2 =""
l3 =[]
staff_mails = ['teacher1@gmail.com','teacher2@gmail.com]
m1 = "warning!!! you can take only one more day leave for CI class"
m2 = "warning!!! you can take only one more day leave for python class"
m3 = "warning!!! you can take only one more day leave for DM class"

def savefile():
    book.save(r'attendance.xlsx')
    print("saved!")

def check(no_of_days, row_num, b):
    print(">>> check() called")
    global staff_mails
    global l2
    global l3
    l1.clear()
    l2 = ""
    l3.clear()
    
    for student in range(0, len(row_num)):
        if no_of_days[student] == 2:
            if b == 1:
              l1.append(sheet.cell(row=row_num[student], column=2).value)
              mailstu(l1, m1) 
            elif b == 2:
              l1.append(sheet.cell(row=row_num[student], column=2).value)
              mailstu(l1, m2)
            else:
              l1.append(sheet.cell(row=row_num[student], column=2).value)
              mailstu(l1, m3)
        elif no_of_days[student] > 2:
            if b == 1:
               l2 = l2+str(sheet.cell(row=row_num[student], column=1).value)
               l3.append(sheet.cell(row=row_num[student], column=2).value)
               subject = "Python"
            elif b == 2:
                l2 = l2+str(sheet.cell(row=row_num[student], column=1).value)
                l3.append(sheet.cell(row=row_num[student], column=2).value)
                subject = "DS"
            else:
                l2 = l2+str(sheet.cell(row=row_num[student], column=1).value)
                l3.append(sheet.cell(row=row_num[student], column=2).value)
                subject = "IOT"
        if l2 != "" and len(l3) != 0:
           msg1 = "you have lack of attendance in " + subject + " !!!"
           msg2 = "the following students have lack of attendance in your subject : "+l2
           print("Calling mailstu with:", l1 or l3)
           mailstu(l1, m1)  # or mailstu(l3, msg1)
 
           mailstu(l3, msg1)
           staff_id = staff_mails[b-1]  
           mailstaff(staff_id, msg2)

def mailstu(li, msg):
    from_id = 'xxxxxxxxx'
    pwd = 'xxxxxxxxxx'
    print("Connecting to SMTP...")
    s = smtplib.SMTP('smtp.gmail.com', 587, timeout=120)
    s.starttls()
    s.login(from_id, pwd)
    print("Logged in!")
    for i in range(0, len(li)):
        to_id = li[i]
        print(f"Sending email to: {to_id}")
        message = MIMEMultipart()
        message['Subject'] = 'Attendance report'
        message.attach(MIMEText(msg, 'plain'))
        content = message.as_string()
        s.sendmail(from_id, to_id, content)
    s.quit()
    print("Mail sent to students")

def mailstaff(mail_id, msg):
    from_id = 'xxxxxxxxxx'
    pwd = 'xxxxxxxxxxxx'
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
    print("1--->Python\n2--->DS\n3--->IOT")

    y = int(input("enter subject :"))

    no_of_absentees = int(input('no.of.absentees :'))

    if(no_of_absentees > 1):
        x = list(map(int, (input('roll nos :').split(' '))))
    else:
        x = [int(input('roll no :'))]

    row_num = []
    no_of_days = []

    for student in x:

        for i in range(2, r+1):

            if y == 1:
                if sheet.cell(row=i, column=1).value ==  student:
                    m = sheet.cell(row=i, column=3).value
                    m = m+1
                    sheet.cell(row=i, column=3).value = m
                    savefile()
                    no_of_days.append(m)
                    row_num.append(i)

            elif y == 2:
                if sheet.cell(row=i, column=1).value == student:
                    m = sheet.cell(row=i, column=4).value
                    if m is None:
                        m = 1
                    else:
                        m += 1
                    sheet.cell(row=i, column=4).value = m
                    no_of_days.append(m)
                    row_num.append(i)

            elif y == 3:
                if sheet.cell(row=i, column=1).value == student:
                    m = sheet.cell(row=i, column=5).value
                    if m is None:
                        m = 1
                    else:
                        m += 1
                    sheet.cell(row=i, column=5).value = m
                    row_num.append(i)
                    no_of_days.append(m)
    print(f"Updated attendance for: {x}")
    print(f"Calling check with: no_of_days={no_of_days}, row_num={row_num}, subject={y}")

    print(f"Calling check with: {no_of_days}, {row_num}, {y}")
    check(no_of_days, row_num, y)
    resp = int(input('another subject ? 1---->yes 0--->no'))


