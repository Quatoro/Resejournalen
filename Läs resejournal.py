import tkinter as tk
from tkinter import filedialog as fd
from tkinter import simpledialog
import pandas as pd
from datetime import datetime, timedelta

df = pd.DataFrame()

root = tk.Tk()
root.withdraw()

# Definera listor för kilomter
arbeteKm = []
privatKm = []

månadNr = simpledialog.askstring("Månad", "Vilken månad (1–12)?")
if not månadNr:
    quit()

månadNr = månadNr.zfill(2)
    
print (månadNr)

# Konvertera bort alla kommatecekn från en sträng och ersätt med punkt för att omvanlda till en float
def convertToFloat(value):
    try:
        # Säkerställ att värdet är en sträng
        value = str(value)
        # Ersätt komma med punkt och konvertera till float
        return float(value.replace(',', '.'))
    except (ValueError, AttributeError):
        # Returnera None om något går fel
        return None

def SeparateKm(dataFrame):

    # kollar efter kategorierna arbete och privat för att separera dem.
    for  i in range(len(dataFrame)):
        print (f'sträcka: {dataFrame["Kategori"][i]} {dataFrame["Avstånd (km)"][i]}')
        
        if  "Arbete" in str(dataFrame["Kategori"][i]):
            x = dataFrame["Avstånd (km)"][i]
            num = convertToFloat(dataFrame["Avstånd (km)"][i])
            arbeteKm.append(num)

        elif  "Privat" in str(dataFrame["Kategori"][i]):
            num = convertToFloat(dataFrame["Avstånd (km)"][i])
            privatKm.append(num)


def FindDatesAndTime(dataFrame):
    for i in range(len(dataFrame)):
        if "Arbete" in dataFrame["Kategori"][i]:
            if 'Köping' and 'Volvogatan' in dataFrame['Startposition'][i]:

                slutTid = datetime.strptime(dataFrame['Startade'][i], '%Y-%m-%d %H:%M')
                slutDatum = dataFrame['Startade'][i][0:10]                
                print(f's: {slutDatum} ')

                if not dataFrame.empty:
                    for k in range(len(dataFrame)):
                        if slutDatum in dataFrame['Stannade'][k] and "Arbete" in dataFrame["Kategori"][k]:
                            if 'Köping' and 'Volvogatan' in dataFrame['Slutdestination'][k]:
                                startTid = datetime.strptime(dataFrame['Stannade'][k], '%Y-%m-%d %H:%M')
                                print(startTid)
                                continue


def SkapaDataFramMånad(dataFrame, nr):
    månadDataFrame = pd.DataFrame(columns=dataFrame.columns)
    
    for i in range(len(dataFrame)):
        månad = dataFrame['Startade'][i][5:7]
        if månad == nr:
            månadDataFrame = pd.concat([månadDataFrame, dataFrame.iloc[[i]]], ignore_index=True)  # Concatenate the row to the month DataFrame
            
    return månadDataFrame

file = fd.askopenfilename()
df = pd.read_excel(file)


#print(SkapaDataFramMånad(df,månadNr))

månadsDf = SkapaDataFramMånad(df,månadNr)
FindDatesAndTime(månadsDf)
SeparateKm(månadsDf)
text = f'Arbete: {sum(arbeteKm):.1f} \nPrivat: {sum(privatKm):.1f}'
with  open('output.txt', 'w') as f:
    f.write(text)



print(text)
input('Enter för att avsluta.')
#print(f'Privat: {sum(privatKm):.1f}')