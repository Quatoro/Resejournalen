import os
import tkinter as tk
from tkinter import filedialog as fd
import pandas as pd
import numpy as np


df = pd.DataFrame()
root = tk.Tk()
root.withdraw()

file =""
arbeteKm = []
privatKm = []

def convertToFloat(value):
    try:
        return float(value.replace(',', '.'))
    except:
        return None



def openFile():
    print("read file")
    file = fd.askopenfilename()
    df = pd.read_excel(file)
    df.replace(',', '.')

    for  i in range(len(df)):
        
        if  "Arbete" in str(df["Kategori"][i]):
            num = convertToFloat(df["Avstånd (km)"][i])
            arbeteKm.append(num)

        elif  "Privat" in str(df["Kategori"][i]):
            num = convertToFloat(df["Avstånd (km)"][i])
            privatKm.append(num)




openFile()

print(f'Arbete: {sum(arbeteKm)}')
print(f'Privat: {sum(privatKm)}')