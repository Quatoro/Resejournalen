import tkinter as tk
from tkinter import filedialog as fd
import pandas as pd

df = pd.DataFrame()
root = tk.Tk()
root.withdraw()

# Definera listor för kilomter
arbeteKm = []
privatKm = []

# Konvertera bort alla kommatecekn från en sträng och ersätt med punkt för att omvanlda till en float
def convertToFloat(value):
    try:
        return float(value.replace(',', '.'))
    except:
        return None

def openFile():
    print("Read file and print kilometers... ")
    file = fd.askopenfilename()
    df = pd.read_excel(file)

    # kollar efter kategorierna arbete och privat för att separera dem.
    for  i in range(len(df)):
        
        if  "Arbete" in str(df["Kategori"][i]):
            num = convertToFloat(df["Avstånd (km)"][i])
            arbeteKm.append(num)

        elif  "Privat" in str(df["Kategori"][i]):
            num = convertToFloat(df["Avstånd (km)"][i])
            privatKm.append(num)


openFile()
text = f'Arbete: {sum(arbeteKm):.1f} \nPrivat: {sum(privatKm):.1f}'
with  open('output.txt', 'w') as f:
    f.write(text)



print(text)
#print(f'Privat: {sum(privatKm):.1f}')