import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import re
import os

# --- Logique de Traitement des Données ---
def process_excel_data(input_filepath):
    """
    Lit le fichier Excel du rapport technique (CAESAR II), extrait les données pertinentes
    (Node, TYPE, TAG, et tous les cas de charge trouvés) et les formate dans un nouveau DataFrame.
    
    Args:
        input_filepath (str): Chemin complet vers le fichier Excel d'entrée.
        
    Returns:
        pd.DataFrame or None: Le DataFrame formaté ou None en cas d'erreur.
    """
    try:
        # 1. Lire le fichier Excel. Lire sans en-tête pour un contrôle total sur la structure non standard.
        df = pd.read_excel(input_filepath, header=None)
        
        # L'indice de la colonne FY N. (la valeur de la charge)
        # 0: Node, 1: Load Case, 2: FX N. / FX lb., 3: FY N. / FY lb. (Index 3)
        FY_N_INDEX = 3
        LOAD_CASE_INDEX = 1
        TYPE_TAG_INDEX = 2 # Colonne contenant TYPE= et Tag=

        # 1.a. Découverte Dynamique des Cas de Charge (TOUS)
        # On recherche dans la colonne 1 TOUS les cas de charge (hors MAX/MIN)
        TARGET_LOAD_CASES = set()
        
        # On parcourt les 500 premières lignes pour une découverte rapide et efficace
        for index, row in df.head(500).iterrows():
            if pd.notna(row[LOAD_CASE_INDEX]):
                case = str(row[LOAD_CASE_INDEX]).strip()
                
                # On exclut les cas de résumé comme MAX et MIN qui ne sont pas des cas de charge simples.
                if 'MAX' not in case and 'MIN' not in case and len(case) > 1:
                    TARGET_LOAD_CASES.add(case)
        
        # Convertir l'ensemble en liste et la trier
        TARGET_LOAD_CASES = sorted(list(TARGET_LOAD_CASES))
        if not TARGET_LOAD_CASES:
             raise ValueError("Aucun cas de charge n'a été trouvé dans le fichier d'entrée.")

        output_data = []
        current_node = None
        current_type_tag = None
        
        for index, row in df.iterrows():
            # Tente de convertir la première colonne en entier pour identifier le 'Node'
            try:
                # La vérification de la non-nullité est cruciale car la colonne peut être vide
                if pd.notna(row[0]):
                    node_value = int(row[0])
                    current_node = node_value
                
                # Le type et le tag se trouvent dans la colonne 2 après l'identification du Node
                type_tag_cell = str(row[TYPE_TAG_INDEX])
                
                if 'TYPE=' in type_tag_cell:
                    
                    # Ignorer les types ANC
                    if 'ANC' in type_tag_cell:
                        current_type_tag = None # Réinitialiser pour ignorer ce bloc de Node
                        continue
                        
                    # --- MODIFICATION CLÉ POUR NE PAS CAPTURER 'RIGID' ---
                    # L'expression régulière capture maintenant:
                    # 1. Une contrainte directionnelle (+X, -Y, etc.)
                    # 2. Un type de contrainte non-directionnelle (GUI, Limit Stop, Spring, Snubber)
                    # Note: 'Rigid' a été retiré de la liste des mots à capturer.
                    type_matches = re.findall(r'([+\-][XYZ]|GUI|Limit Stop|Spring|Snubber)', type_tag_cell, re.IGNORECASE)
                    
                    # On ne garde que les types uniques et non vides, puis on les joint
                    type_extracted = ','.join(sorted(list(set(type_matches))))
                    
                    # 2. Extraction du TAG: Recherche de 'Tag=...'
                    tag_match = re.search(r'Tag=([^ ;]+)', type_tag_cell) 
                    tag_extracted = tag_match.group(1) if tag_match else ''
                    
                    current_type_tag = {
                        'Node': current_node,
                        'TYPE': type_extracted,
                        'TAG': tag_extracted
                    }
                        
            except ValueError:
                # Si row[0] n'est pas un nombre, ce n'est pas une ligne de Node principale.
                pass
                
            # 2. Extraction des charges pour les cas de charge ciblés
            if current_type_tag and pd.notna(row[LOAD_CASE_INDEX]):
                
                case = str(row[LOAD_CASE_INDEX]).strip()
                
                # On utilise la liste de cas de charge découverte dynamiquement
                if case in TARGET_LOAD_CASES:
                    
                    # On utilise l'indice corrigé pour la force FY N.
                    fy_force = row[FY_N_INDEX]
                    
                    # On ajoute les données si on trouve la charge
                    if pd.notna(fy_force):
                        
                        # Tente de convertir la force en float
                        try:
                            fy_force_val = float(fy_force)
                        except (ValueError, TypeError):
                            fy_force_val = fy_force # Garder la valeur brute si impossible de convertir
                        
                        
                        # Rechercher si ce Node/Type/Tag existe déjà
                        found = False
                        for item in output_data:
                            # Utiliser le Node et le TAG comme clé de mise à jour
                            if item.get('Node') == current_type_tag['Node'] and item.get('TAG') == current_type_tag['TAG']:
                                # Mettre à jour la valeur de la charge
                                item[case] = fy_force_val
                                found = True
                                break
                        
                        # Si le Node n'est pas encore dans le tableau, on l'ajoute
                        if not found:
                            new_entry = {
                                'Node': current_type_tag['Node'],
                                'TYPE': current_type_tag['TYPE'],
                                'TAG': current_type_tag['TAG'],
                            }
                            # Initialisation des colonnes de charge à None pour tous les cas de charge
                            for lc in TARGET_LOAD_CASES:
                                new_entry[lc] = None
                                
                            new_entry[case] = fy_force_val
                            output_data.append(new_entry)

        
        # 3. Créer le DataFrame final
        final_df = pd.DataFrame(output_data)
        
        # Remplacer les NaN par des chaînes vides
        final_df = final_df.fillna('')
        
        # Tri par TAG (tri alphanumérique pour SP-01, SP-02, etc.)
        if 'TAG' in final_df.columns and final_df['TAG'].astype(str).str.contains(r'SP-\d+').any():
            # Tri naturel (alphanumérique)
            def natural_sort_key(s):
                return [int(text) if text.isdigit() else text.lower() for text in re.split('([0-9]+)', str(s))]

            final_df = final_df.iloc[
                final_df['TAG'].astype(str).apply(natural_sort_key).argsort()
            ].reset_index(drop=True)
        else:
            # Si le TAG n'est pas au format SP-XX, on trie simplement par Node comme avant
             final_df = final_df.sort_values(by='Node').reset_index(drop=True)


        # Définir l'ordre des colonnes : Node, TYPE, TAG, puis tous les cas de charge découverts
        column_order = ['Node', 'TYPE', 'TAG'] + TARGET_LOAD_CASES
        # Filtrer pour s'assurer qu'on n'inclut que les colonnes existantes
        final_df = final_df[[col for col in column_order if col in final_df.columns]]

        return final_df

    except ValueError as ve:
        messagebox.showerror("Erreur de Format", f"Erreur de données: {ve}")
        return None
    except Exception as e:
        messagebox.showerror("Erreur de Traitement", f"Une erreur inattendue s'est produite : {e}")
        print(f"Erreur de traitement: {e}")
        return None

# --- Application Tkinter ---
class ExcelTransformerApp:
    def __init__(self, master):
        self.master = master
        master.title("Extracteur de Rapport CAESAR II")
        master.geometry("450x250")
        
        self.input_filepath = tk.StringVar()
        
        # Configuration des styles
        self.font_style = ('Arial', 10)
        self.pady_value = 5
        self.padx_value = 10
        
        # Frame pour le sélecteur de fichier
        file_frame = tk.Frame(master, padx=10, pady=10)
        file_frame.pack(pady=10)
        
        # Label et Champ pour le fichier d'entrée
        tk.Label(file_frame, text="Fichier Excel d'entrée (Rapport CAESAR II):", font=self.font_style).pack(anchor='w')
        
        entry = tk.Entry(file_frame, textvariable=self.input_filepath, width=50, font=self.font_style)
        entry.pack(side=tk.LEFT, padx=(0, 5))
        
        browse_button = tk.Button(file_frame, text="Parcourir...", command=self.browse_input_file, font=self.font_style)
        browse_button.pack(side=tk.RIGHT)
        
        # Bouton de Traitement
        self.process_button = tk.Button(master, text="Générer le Fichier Résumé", 
                                        command=self.run_processing, 
                                        bg="#4CAF50", fg="white", font=('Arial', 12, 'bold'),
                                        relief=tk.RAISED, pady=10)
        self.process_button.pack(pady=20, padx=20, fill='x')
        
        # Label de Statut
        self.status_label = tk.Label(master, text="Statut: En attente de sélection de fichier.", font=self.font_style, fg="gray")
        self.status_label.pack(pady=5)

    def browse_input_file(self):
        """Ouvre une boîte de dialogue pour sélectionner le fichier Excel d'entrée."""
        filepath = filedialog.askopenfilename(
            title="Sélectionner le fichier Excel du rapport",
            filetypes=[("Fichiers Excel", "*.xlsx *.xls")]
        )
        if filepath:
            self.input_filepath.set(filepath)
            self.status_label.config(text=f"Fichier sélectionné : {os.path.basename(filepath)}", fg="blue")

    def run_processing(self):
        """Lance le processus de lecture, transformation et écriture des données."""
        input_path = self.input_filepath.get()
        
        if not input_path:
            messagebox.showwarning("Avertissement", "Veuillez sélectionner un fichier d'entrée.")
            return

        self.status_label.config(text="Statut: Traitement en cours...", fg="orange")
        self.master.update() # Mettre à jour l'interface pour afficher le statut

        processed_df = process_excel_data(input_path)

        if processed_df is not None and not processed_df.empty:
            # Générer le chemin du fichier de sortie
            directory = os.path.dirname(input_path)
            base_name = os.path.basename(input_path)
            
            # Assurez-vous d'avoir une extension .xlsx
            base_name_no_ext = os.path.splitext(base_name)[0]
            output_name = f"RESUME_{base_name_no_ext}.xlsx"
            output_path = os.path.join(directory, output_name)
            
            # Écrire le DataFrame dans un nouveau fichier Excel
            try:
                processed_df.to_excel(output_path, index=False, sheet_name='Résumé Charges')
                
                self.status_label.config(text=f"Statut: Succès! Fichier généré : {output_name}", fg="green")
                messagebox.showinfo("Succès", f"Le fichier résumé a été généré avec succès à l'emplacement :\n{output_path}")

            except Exception as e:
                self.status_label.config(text="Statut: Échec de l'écriture.", fg="red")
                messagebox.showerror("Erreur d'Écriture", f"Impossible d'écrire le fichier de sortie : {e}")
        else:
            self.status_label.config(text="Statut: Échec du traitement. (Aucune donnée extraite)", fg="red")
            if processed_df is not None:
                messagebox.showerror("Échec", "Le fichier a été traité, mais aucune donnée pertinente (Node/Charge) n'a été trouvée. Vérifiez le format de votre fichier d'entrée et les cas de charge ciblés.")


if __name__ == '__main__':
    root = tk.Tk()
    app = ExcelTransformerApp(root)
    root.mainloop()
