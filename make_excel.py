from openpyxl import Workbook
from pathlib import Path

Path("data").mkdir(exist_ok=True)

wb = Workbook()
ws = wb.active
ws.title = "login"

ws.append(["tc_id", "username", "password", "expected"])

# 1) Позитивный кейс — заполни реальными данными своего ТЕСТ-аккаунта
ws.append(["TC01_valid_login", "PUT_TEST_EMAIL_HERE", "PUT_TEST_PASSWORD_HERE", "LOGIN_SUCCESS"])

# 2) Негативный кейс — неправильный пароль
ws.append(["TC02_wrong_password", "PUT_TEST_EMAIL_HERE", "wrong_password_123", "LOGIN_FAIL"])

# 3) Негативный кейс — несуществующий логин
ws.append(["TC03_unknown_user", "unknown_user_123@example.com", "some_password", "LOGIN_FAIL"])

wb.save("data/testdata.xlsx")
print("Created: data/testdata.xlsx")
