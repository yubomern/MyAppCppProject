import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk
from PIL import Image, ImageTk
import os
import re
import pandas as pd
import zipfile
from io import TextIOWrapper

# ------------------ FONCTIONS ------------------ #
def nettoyer_nom(nom):
    return re.sub(r'[:\\/?*\[\]]', '_', nom)[:31]

def convertir_zip_sections(fichier_zip, mois):
    try:
        with zipfile.ZipFile(fichier_zip, 'r') as zip_ref:
            fichiers_csv = [f for f in zip_ref.namelist() if f.lower().endswith('.csv')]

            if not fichiers_csv:
                messagebox.showerror("Erreur", "Aucun fichier CSV trouvé dans le ZIP.")
                return

            tableaux = {}

            for fichier_csv in fichiers_csv:
                with zip_ref.open(fichier_csv) as f:
                    try:
                        lines = TextIOWrapper(f, encoding='utf-8').read().splitlines()
                    except:
                        f.seek(0)
                        lines = TextIOWrapper(f, encoding='latin1').read().splitlines()

                    lignes = [l.strip().replace('\u00a0', ' ') for l in lines if l.strip()]

                    nom_tableau = None
                    data = []

                    for ligne in lignes:
                        ligne = ligne.replace('"', '')

                        
                        if ligne and (',' not in ligne or (not ligne[0].isdigit() and ligne.lower() != 'item')):
                            if nom_tableau and data:
                                df = pd.DataFrame([l.split(",") for l in data])
                                tableaux[f"{fichier_csv}_{nom_tableau}"] = df
                                data = []
                            nom_tableau = ligne
                        elif ',' in ligne:
                            data.append(ligne)

                    if nom_tableau and data:
                        df = pd.DataFrame([l.split(",") for l in data])
                        tableaux[f"{fichier_csv}_{nom_tableau}"] = df

            if not tableaux:
                messagebox.showerror("Erreur", "Aucune section valide trouvée dans les CSV.")
                return

            
            dossier = os.path.dirname(fichier_zip)
            fichier_excel = os.path.join(dossier, f"Rapport_{mois}.xlsx")

            with pd.ExcelWriter(fichier_excel, engine="openpyxl") as writer:
                for nom, df in tableaux.items():
                    sheet_name = nettoyer_nom(nom)
                    df.to_excel(writer, sheet_name=sheet_name, index=False, header=False)

            messagebox.showinfo("Succès", f"✅ Export terminé :\n{fichier_excel}")

    except Exception as e:
        messagebox.showerror("Erreur", f"Une erreur est survenue : {str(e)}")

def choisir_fichier():
    fichier = filedialog.askopenfilename(filetypes=[("Fichiers ZIP", "*.zip")])
    if fichier:
        entree_fichier.set(fichier)

def lancer_conversion():
    fichier_zip = entree_fichier.get()
    mois = combo_mois.get()
    if not fichier_zip or not mois:
        messagebox.showwarning("⚠️ Attention", "Veuillez choisir un fichier ZIP et un mois")
        return
    convertir_zip_sections(fichier_zip, mois)

# ------------------ INTERFACE ------------------ #
root = tk.Tk()
root.title("ZIP → Excel")

# Taille et centrage
window_width, window_height = 900, 600
screen_width = root.winfo_screenwidth()
screen_height = root.winfo_screenheight()
x_cordinate = int((screen_width/2) - (window_width/2))
y_cordinate = int((screen_height/2) - (window_height/2))
root.geometry(f"{window_width}x{window_height}+{x_cordinate}+{y_cordinate}")
root.resizable(False, False)

# ------------------ IMAGE DE FOND ------------------ #
global bg_photo  
bg_image = Image.open("C:\\Users\\21693\\Downloads\\image_background.jpg")
bg_image = bg_image.resize((window_width, window_height), Image.LANCZOS)

bg_photo = ImageTk.PhotoImage(bg_image)
bg_label = tk.Label(root, image=bg_photo)
bg_label.image = bg_photo
bg_label.place(x=0, y=0, relwidth=1, relheight=1)

# ------------------ Widgets ------------------ #
BG_COLOR = "#E6E6FA"
entree_fichier = tk.StringVar()

lbl_title = tk.Label(root, text="ZIP → Excel", 
                     font=("Segoe UI", 28, "bold"), fg="black", bg=BG_COLOR)
lbl_title.place(relx=0.5, y=50, anchor="center")

lbl_file = tk.Label(root, text="Importer un fichier ZIP", 
                    font=("Segoe UI", 14, "bold"), fg="black", bg=BG_COLOR)
lbl_file.place(relx=0.5, y=130, anchor="center")

txt_file = tk.Entry(root, textvariable=entree_fichier, width=40, font=("Segoe UI", 12),
                    bd=2, relief="solid", bg="white", fg="black")
txt_file.place(relx=0.5, y=170, anchor="center")

btn_file = tk.Button(root, text="Parcourir", font=("Segoe UI", 11, "bold"),
                     bg="#7A7ACF", fg="black", relief="raised", bd=2, command=choisir_fichier)
btn_file.place(relx=0.77, y=170, anchor="center")

lbl_mois = tk.Label(root, text="Choisir un mois", 
                    font=("Segoe UI", 14, "bold"), fg="black", bg=BG_COLOR)
lbl_mois.place(relx=0.5, y=250, anchor="center")

style = ttk.Style()
style.theme_use("clam")  
style.configure("Custom.TCombobox",
                fieldbackground=BG_COLOR,
                background=BG_COLOR,
                foreground="black")

combo_mois = ttk.Combobox(root, values=[
    "Janvier","Février","Mars","Avril","Mai","Juin",
    "Juillet","Août","Septembre","Octobre","Novembre","Décembre"
], state="readonly", width=38, font=("Segoe UI", 12), style="Custom.TCombobox")
combo_mois.place(relx=0.5, y=290, anchor="center")

btn_convert = tk.Button(root, text="Convertir en Excel", font=("Segoe UI", 12, "bold"),
                        bg="#7A7ACF", fg="black", relief="raised", bd=2, command=lancer_conversion)
btn_convert.place(relx=0.5, y=380, anchor="center")

root.mainloop()




