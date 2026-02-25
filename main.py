import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import NoSuchElementException, TimeoutException

CHECKPOINT_FILE = "livros_assin_checkpoint.xlsx"

def init_driver():
    options = Options()
    #options.add_argument("--headless=new")  # modo headless
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-software-rasterizer")
    options.add_argument("--log-level=3")  
    options.add_argument("--no-sandbox")
    service = Service(ChromeDriverManager().install())
    return webdriver.Chrome(service=service, options=options)

def extrair_peso(driver, asin):
    url = f"https://www.amazon.com.br/dp/{asin}"
    driver.get(url)
    try:
        isbn_element = WebDriverWait(driver, 10).until(  # tempo de espera reduzido
            EC.presence_of_element_located(
                (By.XPATH, "//*[contains(text(), 'Peso do produto')]/following-sibling::span[1]")
            )
        )
        peso = isbn_element.text.strip()
        print(f"[OK] ASIN {asin} : {peso}")
    except TimeoutException:
        print(f"[TIMEOUT] ASIN: {asin}")
        peso = "TIMEOUT"
    except NoSuchElementException:
        print(f"[NÃO ENCONTRADO] ASIN: {asin}")
        peso = "NAO_ENCONTRADO"
    except Exception as e:
        print(f"[ERRO] ASIN {asin}: {e}")
        peso = "ERRO"
    return peso

def main():
    # Carregar arquivo ou checkpoint
    try:
        df = pd.read_excel(CHECKPOINT_FILE)
        print("Retomando do checkpoint.")
    except FileNotFoundError:
        df = pd.read_excel("livros_assin.xlsx")
        df.columns = df.columns.str.strip()
        if "PESOS" not in df.columns:
            df["PESOS"] = None

    driver = init_driver()

    for idx, row in df.iterrows():
        if pd.notna(row["PESOS"]) and row["PESOS"] != "":
            continue  # pula os já processados

        asin = str(row["ASSIN2"]).strip()
        if asin == "" or asin.lower() == "não encontrado":
            df.at[idx, "PESOS"] = None
            continue

        peso = extrair_peso(driver, asin)
        df.at[idx, "PESOS"] = peso

        # Salva a cada 50 linhas processadas
        if idx % 50 == 0:
            df.to_excel(CHECKPOINT_FILE, index=False)
            print(f"Checkpoint salvo na linha {idx}")

    driver.quit()

    # Salva o arquivo final
    df.to_excel("livros_assinAtt.xlsx", index=False)
    print("Processamento concluído!")

if __name__ == "__main__":
    main()

