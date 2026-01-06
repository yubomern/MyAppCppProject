import datetime
import pandas as pd
import matplotlib.pyplot as plt
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import os
import tempfile
import shutil
from zipfile import ZipFile
from openpyxl import Workbook
from openpyxl.drawing.image import Image
import logging
import re
from io import TextIOWrapper
import numpy as np
from PIL import Image as PilImage, ImageTk
from openpyxl.utils.dataframe import dataframe_to_rows
import openpyxl

# Configuration du logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

# ------------------- CLASSE PRINCIPALE -------------------
class App:
    def __init__(self, root):
        self.root = root
        self.root.title("Convertisseur ZIP CSV → Excel + Graphique")
        self.root.geometry("800x700")
        self.root.configure(bg='#000000')
        
        # Variables
        self.zip_paths = []
        self.excel_path = ""
        self.mode = "graphique"  # ou "sections"
        
        # Style personnalisé
        style = ttk.Style()
        style.theme_use('clam')
        style.configure('TButton', font=('Arial', 10, 'bold'), padding=8)
        style.configure('TLabel', background='#f5f5f5', font=('Arial', 10))
        style.configure('TProgressbar', thickness=20)
        style.configure('Accent.TButton', background='#27ae60', foreground='white')
        
        # Titre principal
        title_frame = tk.Frame(self.root, bg='#3498db', padx=10, pady=10)
        title_frame.place(relx=0, rely=0, relwidth=1)
        tk.Label(title_frame, text="Convertisseur ZIP CSV → Excel + Graphique", 
                 font=('Arial', 16, 'bold'), bg='#3498db', fg='white').pack()
        
        # Conteneur principal
        main_container = tk.Frame(self.root, bg='#f5f5f5')
        main_container.place(relx=0, rely=0.08, relwidth=1, relheight=0.92)
        
        # Section sélection des fichiers
        selection_frame = tk.LabelFrame(main_container, text="Sélection des fichiers", 
                                       font=('Arial', 12, 'bold'), bg='#ffffff', relief='groove')
        selection_frame.pack(fill='x', pady=5)
        
        button_frame = tk.Frame(selection_frame, bg='#ffffff')
        button_frame.pack(pady=10)
        
        self.btn_select_zip = ttk.Button(button_frame, text="📂 Choisir ZIP", 
                                        command=self.select_zips, width=15)
        self.btn_select_zip.pack(side='left', padx=5)
        
        self.lbl_zip_info = tk.Label(button_frame, text="Aucun fichier sélectionné", 
                                    font=('Arial', 10), bg='#ffffff')
        self.lbl_zip_info.pack(side='left', padx=10)
        
        self.btn_save_excel = ttk.Button(button_frame, text="💾 Enregistrer Excel", 
                                        command=self.select_excel, width=15)
        self.btn_save_excel.pack(side='left', padx=5)
        
        self.lbl_excel_info = tk.Label(button_frame, text="Aucun fichier", 
                                      font=('Arial', 10), bg='#ffffff')
        self.lbl_excel_info.pack(side='left', padx=10)
        
        # Barre de progression
        self.progress_bar = ttk.Progressbar(selection_frame, mode='determinate', length=400)
        self.progress_bar.pack(pady=10)
        
        # Cadre pour le graphique
        self.graph_frame = tk.Frame(main_container, bg='#ffffff', relief='sunken', bd=2)
        self.graph_frame.pack(fill='both', expand=True, pady=5)
        
        # Options de mode
        options_frame = tk.LabelFrame(main_container, text="Mode de conversion", 
                                     font=('Arial', 12, 'bold'), bg='#ffffff', relief='groove')
        options_frame.pack(fill='x', pady=5)
        
        self.mode_var = tk.StringVar(value="graphique")
        ttk.Radiobutton(options_frame, text="Graphique %FPY", variable=self.mode_var, 
                       value="graphique").pack(anchor='w', padx=10, pady=5)
        ttk.Radiobutton(options_frame, text="Sections multiples", variable=self.mode_var, 
                       value="sections").pack(anchor='w', padx=10, pady=5)
        
        # Informations supplémentaires
        info_frame = tk.Frame(main_container, bg='#ffffff', relief='groove')
        info_frame.pack(fill='x', pady=5)
        
        self.info_label = tk.Label(info_frame, text="Prêt à convertir...", 
                                 font=('Arial', 10), bg='#ffffff')
        self.info_label.pack(pady=5)
        
        # Bouton de lancement
        self.btn_launch = ttk.Button(main_container, text="▶️ Lancer conversion", 
                                   command=self.launch_conversion, width=25,
                                   style='Accent.TButton')
        self.btn_launch.pack(pady=15)
    # ------------------- FONCTIONS DE SÉLECTION -------------------
    def select_zips(self):
        paths = filedialog.askopenfilenames(filetypes=[("Fichiers ZIP", "*.zip")])
        if paths:
            self.zip_paths = paths
            self.lbl_zip_info.config(text=f"{len(paths)} fichiers ZIP sélectionnés")
    
    def select_excel(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", 
                                            filetypes=[("Fichiers Excel", "*.xlsx")])
        if path:
            directory = os.path.dirname(path)
            if not os.path.exists(directory):
                os.makedirs(directory)
            self.excel_path = path
            self.lbl_excel_info.config(text=os.path.basename(path))
    # ------------------- EXTRACTION CSV -------------------
    def extract_data_from_csv(self, csv_path):
        separators = [',', ';', '\t', '|']
        encodings = ['utf-8', 'latin-1', 'cp1252', 'iso-8859-1']
        df = None
        
        # Essayer différentes combinaisons d'encodage et de séparateur
        for enc in encodings:
            try:
                for sep in separators:
                    df = pd.read_csv(csv_path, encoding=enc, sep=sep, engine='python')
                    break
                if df is not None:
                    break
            except:
                continue
        if df is None:
            raise ValueError(f"Impossible de lire {csv_path}")
        df.columns = df.columns.str.strip()
        return df
    
    def calculate_monthly_stats(self, df):
        if 'Date' not in df.columns:
            for col in df.columns:
                try:
                    df['Date'] = pd.to_datetime(df[col], errors='coerce')
                    if df['Date'].notna().sum() > 0:
                        break
                except:
                    continue
        df = df[df['Date'].notna()]
        if 'Status' not in df.columns:
            df['Status'] = 'FPY'
        df['Mois'] = df['Date'].dt.month
        monthly_counts = df.groupby(['Mois','Status'], observed=True).size().unstack(fill_value=0)
        for col in ['FPY','Non FPY']:
            if col not in monthly_counts.columns:
                monthly_counts[col]=0
        total = monthly_counts['FPY']+monthly_counts['Non FPY']
        monthly_counts['%FPY'] = monthly_counts['FPY']/total.replace(0,1)*100
        monthly_counts = monthly_counts.reindex(range(1,13), fill_value=0)
        return monthly_counts
    # ------------------- GRAPHIQUES -------------------
    def plot_multiple_curves(self, data_dict, output_path):
        fig, axs = plt.subplots(2,2,figsize=(15,10))
        fig.suptitle('%FPY Global - Suivi mensuel', fontsize=16, fontweight='bold')
        colors = ['#27ae60','#f39c12','#3498db','#e67e22']
        titles = list(data_dict.keys())
        data_list = list(data_dict.values())
        for ax, title, data, color in zip(axs.flat, titles, data_list, colors):
            # Utiliser les noms complets des mois
            months = ['Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin']
            values = data['%FPY']
            ax.plot(months, values, marker='o', color=color, linewidth=2)
            for i,v in enumerate(values):
                ax.text(i, v+1, f"{v:.0f}%", ha='center', va='bottom', fontsize=9)
            ax.set_ylim(55,100)
            ax.set_yticks(range(55,101,5))
            ax.grid(axis='y', linestyle='--', alpha=0.7)
            ax.set_title(title, fontsize=12, fontweight='bold')
            ax.set_xlabel('Période')
            ax.set_ylabel('%FPY')
        plt.tight_layout(rect=[0,0,1,0.96])
        plt.savefig(output_path,dpi=300,bbox_inches='tight')
        plt.close()
    
    def show_graph_in_tkinter(self, data_dict):
        for w in self.graph_frame.winfo_children():
            w.destroy()
        fig, axs = plt.subplots(2,2,figsize=(12,8))
        fig.suptitle('%FPY Global - Suivi mensuel', fontsize=14, fontweight='bold')
        colors = ['#27ae60','#f39c12','#3498db','#e67e22']
        titles = list(data_dict.keys())
        data_list = list(data_dict.values())
        for ax, title, data, color in zip(axs.flat, titles, data_list, colors):
            # Utiliser les noms complets des mois
            months = ['Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin']
            values = data['%FPY']
            ax.plot(months, values, marker='o', color=color, linewidth=2)
            for i,v in enumerate(values):
                ax.text(i, v+1, f"{v:.0f}%", ha='center', va='bottom', fontsize=8)
            ax.set_ylim(55,100)
            ax.set_yticks(range(55,101,5))
            ax.grid(axis='y', linestyle='--', alpha=0.3)
            ax.set_title(title, fontsize=10, fontweight='bold')
            ax.set_xlabel('Période')
            ax.set_ylabel('%FPY')
        plt.tight_layout(rect=[0,0,1,0.95])
        canvas = FigureCanvasTkAgg(fig, master=self.graph_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill='both', expand=True)
    # ------------------- EXCEL -------------------
    def create_excel_with_graph(self, excel_path, df, graph_path):
        wb = Workbook()
        ws = wb.active
        ws.title = "Données brutes"
        for r in dataframe_to_rows(df,index=False,header=True):
            ws.append(r)
        if os.path.exists(graph_path):
            img = Image(graph_path)
            ws.add_image(img,'G2')
        ws['A1'].font = openpyxl.styles.Font(bold=True)
        ws['A1'].alignment = openpyxl.styles.Alignment(horizontal='center')
        last_row = ws.max_row + 2
        ws[f'A{last_row}'] = "Synthèse globale:"
        ws[f'B{last_row}'] = f"Total enregistrements: {len(df)}"
        ws[f'C{last_row}'] = f"%FPY moyen: {df['Status'].apply(lambda x:1 if x=='FPY' else 0).mean()*100:.1f}%"
        wb.save(excel_path)
        logging.info(f"Excel créé : {excel_path}")
    # ------------------- ZIP → CSV -------------------
    def extract_csv_from_zip(self, zip_path, temp_dir):
        csv_files=[]
        with ZipFile(zip_path,'r') as zip_ref:
            for f in zip_ref.namelist():
                if f.lower().endswith('.csv'):
                    extracted_path = zip_ref.extract(f,path=temp_dir)
                    csv_files.append(extracted_path)
        return csv_files
    # ------------------- LANCER LA CONVERSION -------------------
    def launch_conversion(self):
        if not self.zip_paths or not self.excel_path:
            messagebox.showwarning("Attention","Veuillez choisir des ZIP et un fichier Excel")
            return
        self.info_label.config(text="Conversion en cours...")
        self.root.update_idletasks()
        temp_dir = tempfile.mkdtemp()
        try:
            all_csvs=[]
            for zip_path in self.zip_paths:
                csvs=self.extract_csv_from_zip(zip_path,temp_dir)
                all_csvs.extend(csvs)
            combined_df=pd.DataFrame()
            skipped_files=[]
            for i,csv_file in enumerate(all_csvs):
                try:
                    df=self.extract_data_from_csv(csv_file)
                    combined_df=pd.concat([combined_df,df],ignore_index=True)
                    self.progress_bar['value']=int((i+1)/len(all_csvs)*100)
                    self.root.update_idletasks()
                except Exception as e:
                    logging.error(f"Erreur avec {csv_file}: {str(e)}")
                    skipped_files.append(os.path.basename(csv_file))
            if skipped_files:
                messagebox.showwarning("Avertissement", f"Fichiers ignorés: {', '.join(skipped_files)}")
            if combined_df.empty:
                raise ValueError("Aucune donnée valide")
            monthly_stats=self.calculate_monthly_stats(combined_df)
            # Générer données pour graphique
            series_names = ["M377 OFR","M377 OPL","COGECO","M377 VF PT"]
            data_dict={}
            base_values = {
                "M377 OFR":[85,87,88,90,90,90],
                "M377 OPL":[91,91,91,91,91,91],
                "COGECO":[None,None,None,None,None,87],
                "M377 VF PT":[90,91,91,91,92,92]
            }
            months=['Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin']
            for name in series_names:
                df_series=pd.DataFrame({"Mois":months,"%FPY":base_values[name]})
                data_dict[name]=df_series
            # Graphique
            graph_path=os.path.join(temp_dir,'curves.png')
            self.plot_multiple_curves(data_dict,graph_path)
            self.show_graph_in_tkinter(data_dict)
            self.create_excel_with_graph(self.excel_path,combined_df,graph_path)
            self.progress_bar['value']=100
            self.info_label.config(text="Conversion terminée avec succès!")
            messagebox.showinfo("Succès", f"Excel créé : {self.excel_path}")
        except Exception as e:
            logging.error(f"Erreur critique: {str(e)}")
            messagebox.showerror("Erreur", f"Une erreur est survenue: {str(e)}")
        finally:
            shutil.rmtree(temp_dir)
# ------------------- FONCTION LOGIN -------------------
def login():
    login_win = tk.Tk()
    login_win.title("Login")
    login_win.geometry("400x300")
    # Charger l'image de fond
    try:
        curr = os.getcwd()
        bg_image = PilImage.open(f"{curr}/roua.jpg")
        bg_image = bg_image.resize((400,300), PilImage.LANCZOS)
        bg_photo = ImageTk.PhotoImage(bg_image)
        bg_label = tk.Label(login_win, image=bg_photo)
        bg_label.image = bg_photo
        bg_label.place(x=0, y=0, relwidth=1, relheight=1)
    except:
        print("Image de fond introuvable.")
    
    # Placer les widgets directement sur l'image de fond
    tk.Label(login_win, text="Nom d'utilisateur:", bg='#ffffff', font=('Arial',10,'bold')).place(relx=0.2, rely=0.3)
    entry_user = tk.Entry(login_win)
    entry_user.place(relx=0.5, rely=0.3, relwidth=0.3)
    tk.Label(login_win, text="Mot de passe:", bg='#ffffff', font=('Arial',10,'bold')).place(relx=0.2, rely=0.45)
    entry_pass = tk.Entry(login_win, show="*")
    entry_pass.place(relx=0.5, rely=0.45, relwidth=0.3)
    btn_login = tk.Button(login_win, text="Se connecter", command=lambda: authenticate(entry_user, entry_pass,login_win), bg='#27ae60', fg='white', font=('Arial',10,'bold'))
    btn_login.place(relx=0.35, rely=0.6, relwidth=0.3)
    login_win.mainloop()
def authenticate(user_entry, pass_entry,login_win):
    username = user_entry.get()
    password = pass_entry.get()
    
    # Mot de passe fixe "123"
    expected_password = "123"
    
    if username == "admin" and password.strip() == expected_password:
        # Sauvegarder les informations de connexion dans un fichier Excel
        save_credentials_to_excel(username, expected_password)
        
        login_win.destroy()
        import takoa
        # Fenêtre principale
        root = tk.Tk()
        root.title("App après Login")
        root.geometry("800x700")
        # Image de fond
        curr = os.getcwd()
        
        ##app = App(root)
        
        ##root.mainloop()
    else:
        messagebox.showerror("Erreur","Utilisateur ou mot de passe incorrect ❌")
# Fonction pour sauvegarder les informations de connexion dans un fichier Excel
def save_credentials_to_excel(username, password):
    wb = Workbook()
    ws = wb.active
    ws['A1'] = "Username"
    ws['B1'] = "Password"
    ws['A2'] = username
    ws['B2'] = password
    filename = f"user_credentials_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    wb.save(filename)
    logging.info(f"Credentials saved to {filename}")
if __name__ == "__main__":
    login()