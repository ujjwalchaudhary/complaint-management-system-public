import win32com.client

outlook = win32com.client.GetActiveObject("Outlook.Application")
mail = outlook.CreateItem(0)

mail.To = "ujjwal@angindia.in"
mail.Subject = "IDFC_42161 DVR not working"
mail.Body = """Dear Sir,
Kindly arrange the engineer on priority over the following site of IDFC Bank, in this branch is DVR not working issue found.

SOL ID | BRANCH NAME | Address | STATE
42161 | IDFC_42161_NADIAD_GUJARAT | GROUND FLOOR, UNIT NO.2, COLLEGE ROAD, NADIAD, GUJARAT - 387001 | GUJARAT
"""

mail.Send()
print("Test email sent: IDFC_42161 DVR not working")
