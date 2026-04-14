import sys
sys.stdout.reconfigure(encoding="utf-8")

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from webdriver_manager.chrome import ChromeDriverManager
import time, subprocess, os

fecha_inicio_sms = os.environ.get("FECHA_INICIO_SMS", "01032026")
fecha_fin_sms    = os.environ.get("FECHA_FIN_SMS",    "31032026")

print(f"Procesando SMS: {fecha_inicio_sms} a {fecha_fin_sms}")

driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()))
driver.get("https://arcsas.gestion-virtual.net/v1/login.php")
time.sleep(2)

driver.find_element(By.ID, "usuario").send_keys("barenas")
driver.find_element(By.ID, "password").send_keys("Mc861121/*")
driver.find_element(By.XPATH, "//button[text()='Ingresar']").click()
time.sleep(2)

driver.get("https://arcsas.gestion-virtual.net/v2/inf_consumos_sms.php")
time.sleep(2)

driver.find_element(By.ID, "fecha_desde").send_keys(fecha_inicio_sms)
driver.find_element(By.ID, "fecha_hasta").send_keys(fecha_fin_sms)
driver.find_element(By.XPATH, "//*[@id='submit']").click()
time.sleep(10)

driver.find_element(By.LINK_TEXT, "Descargar").click()
time.sleep(15)
driver.quit()

print("Descarga SMS completada.")

ruta_sms = os.path.join(os.path.dirname(os.path.abspath(__file__)), "open-sms.py")
print("Ejecutando open-sms.py...")
res = subprocess.run(["python", ruta_sms], capture_output=True, text=True,
                     encoding="utf-8", env=os.environ.copy())
print(res.stdout)
if res.returncode != 0:
    print("ERROR en open-sms.py:")
    print(res.stderr)
    sys.exit(1)
print("open-sms.py completado.")