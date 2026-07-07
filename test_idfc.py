import win32com.client
import time

outlook = win32com.client.GetActiveObject("Outlook.Application")
ns = outlook.GetNamespace("MAPI")
mail = outlook.CreateItem(0)

mail.To = "ujjwal@angindia.in"
mail.Subject = "IDFC_1234 Camera not working"
mail.Body = """Dear Sir,
Kindly arrange the engineer on priority over the following site of IDFC Bank, in this branch is camera not working issue found.

SOL ID | BRANCH NAME | Address | STATE
1234 | IDFC_1234_ANDHERI_MAHARASHTRA | Shop No 5, Andheri West, Mumbai, Maharashtra - 400058 | MAHARASHTRA
"""

mail.Send()
print("Test email sent: IDFC_1234 Camera not working")
