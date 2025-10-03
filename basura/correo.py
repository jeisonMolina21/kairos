import win32com.client as win32

outlook = win32.Dispatch('outlook.application')
mail = outlook.CreateItem(0)
mail.To = "andreyyeisonmg@gmail.com"
mail.Subject = "Autoevaluación Horizonte"
mail.HTMLBody = open("index.html", "r", encoding="utf-8").read()
mail.Send()
