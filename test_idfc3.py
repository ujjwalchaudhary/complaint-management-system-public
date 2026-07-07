import win32com.client
import time

outlook = win32com.client.GetActiveObject("Outlook.Application")
mail = outlook.CreateItem(0)

mail.To = "ujjwal@angindia.in"
mail.Subject = "IDFC_42161 HDD not working test"
mail.Body = """Dear Sir,
Kindly arrange the engineer on priority over the following site of IDFC Bank, in this branch is HDD not working issue found.

SOL ID | BRANCH NAME | Address | STATE
42161 | IDFC_42161_NADIAD_GUJARAT | GROUND FLOOR, COLLEGE ROAD, NADIAD, GUJARAT - 387001 | GUJARAT
"""

mail.Send()
print("Test email sent: IDFC_42161 HDD not working test")
