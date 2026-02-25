import pandas as pd

# Carrega a planilha 
df = pd.read_excel("livros2_com_isbn.xlsx")

# Tranforma acoluna ASIN para String
df["ASIN"] = df["ASIN"].astype(str).str.strip()

# Cria a formula com o link e Hypertexto
df["Link"] = '=HYPERLINK("https://www.amazon.com.br/dp/' + df["ASIN"] + '", "https://www.amazon.com.br/dp/' + df["ASIN"] + '")'

# Salva a nova planilha
df.to_excel("livros3.xlsx", index=False)


