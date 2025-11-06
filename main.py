import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import re
import os

def process_excel_data(input_filepath):
   
    try:
       
        df = pd.read_excel(input_filepath, header=None)
        
       
        FY_N_INDEX = 3
        LOAD_CASE_INDEX = 1
        TYPE_TAG_INDEX = 2 

       
        TARGET_LOAD_CASES = set()
        
       
        for index, row in df.head(500).iterrows():
            if pd.notna(row[LOAD_CASE_INDEX]):
                case = str(row[LOAD_CASE_INDEX]).strip()
                
               
                if 'MAX' not in case and 'MIN' not in case and len(case) > 1:
                    TARGET_LOAD_CASES.add(case)
        
        
        TARGET_LOAD_CASES = sorted(list(TARGET_LOAD_CASES))
        if not TARGET_LOAD_CASES:
             raise ValueError("Aucun cas de charge n'a été trouvé dans le fichier d'entrée.")

        output_data = []
        current_node = None
        current_type_tag = None
        
        for index, row in df.iterrows():
           
            try:
                
                if pd.notna(row[0]):
                    node_value = int(row[0])
                    current_node = node_value
                
               
                type_tag_cell = str(row[TYPE_TAG_INDEX])
                
                if 'TYPE=' in type_tag_cell:
                    
                   
                    if 'ANC' in type_tag_cell:
                        current_type_tag = None 
                        continue
                        
                    
                    type_section_match = re.search(r'TYPE=(.*?)(;Tag=|$)', type_tag_cell, re.IGNORECASE)
                    
                    if type_section_match:
                        type_section = type_section_match.group(1).strip()
                        
                       
                        raw_types = re.split(r'[ ;]+', type_section)
                        
                       
                        exclude_list = {'RIGID', 'ANC'} 
                        filtered_types = [
                            t for t in raw_types 
                            if t and t.upper() not in exclude_list
                        ]
                        
                        
                        type_extracted = ','.join(sorted(list(set(filtered_types))))
                    else:
                        type_extracted = '' 
                    tag_match = re.search(r'Tag=([^ ;]+)', type_tag_cell) 
                    tag_extracted = tag_match.group(1) if tag_match else ''
                    
                    current_type_tag = {
                        'Node': current_node,
                        'TYPE': type_extracted,
                        'TAG': tag_extracted
                    }
                        
            except ValueError:
               
                pass
                
           
            if current_type_tag and pd.notna(row[LOAD_CASE_INDEX]):
                
                case = str(row[LOAD_CASE_INDEX]).strip()
                
               
                if case in TARGET_LOAD_CASES:
                    
                   
                    fy_force = row[FY_N_INDEX]
                    
                   
                    if pd.notna(fy_force):
                        
                       
                        try:
                            fy_force_val = float(fy_force)
                        except (ValueError, TypeError):
                            fy_force_val = fy_force 
                        
                      
                        found = False
                        for item in output_data:
                           
                            if item.get('Node') == current_type_tag['Node'] and item.get('TAG') == current_type_tag['TAG']:
                            
                                item[case] = fy_force_val
                                found = True
                                break
                        
                        if not found:
                            new_entry = {
                                'Node': current_type_tag['Node'],
                                'TYPE': current_type_tag['TYPE'],
                                'TAG': current_type_tag['TAG'],
                            }
                           
                            for lc in TARGET_LOAD_CASES:
                                new_entry[lc] = None
                                
                            new_entry[case] = fy_force_val
                            output_data.append(new_entry)

        
       
        final_df = pd.DataFrame(output_data)
        
       
        final_df = final_df.fillna('')
        
       
        if 'TAG' in final_df.columns and final_df['TAG'].astype(str).str.contains(r'SP-\d+').any():
        
            def natural_sort_key(s):
                return [int(text) if text.isdigit() else text.lower() for text in re.split('([0-9]+)', str(s))]

            final_df = final_df.iloc[
                final_df['TAG'].astype(str).apply(natural_sort_key).argsort()
            ].reset_index(drop=True)
        else:
           
             final_df = final_df.sort_values(by='Node').reset_index(drop=True)


  
        column_order = ['Node', 'TYPE', 'TAG'] + TARGET_LOAD_CASES
        
        final_df = final_df[[col for col in column_order if col in final_df.columns]]

        return final_df

    except ValueError as ve:
        messagebox.showerror("Erreur de Format", f"Erreur de données: {ve}")
        return None
    except Exception as e:
        messagebox.showerror("Erreur de Traitement", f"Une erreur inattendue s'est produite : {e}")
        print(f"Erreur de traitement: {e}")
        return None


class ExcelTransformerApp:
    def __init__(self, master):
        self.master = master
        master.title("Load Case Oragnizer")
        master.geometry("450x250")
        
        self.input_filepath = tk.StringVar()
        
      
        self.font_style = ('Arial', 10)
        self.pady_value = 5
        self.padx_value = 10
        

        file_frame = tk.Frame(master, padx=10, pady=10)
        file_frame.pack(pady=10)
        

        tk.Label(file_frame, text="Fichier Excel d'entrée (Rapport CAESAR II):", font=self.font_style).pack(anchor='w')
        
        entry = tk.Entry(file_frame, textvariable=self.input_filepath, width=50, font=self.font_style)
        entry.pack(side=tk.LEFT, padx=(0, 5))
        
        browse_button = tk.Button(file_frame, text="Parcourir...", command=self.browse_input_file, font=self.font_style)
        browse_button.pack(side=tk.RIGHT)
        
   
        self.process_button = tk.Button(master, text="Générer le Fichier Résumé", 
                                        command=self.run_processing, 
                                        bg="#4CAF50", fg="white", font=('Arial', 12, 'bold'),
                                        relief=tk.RAISED, pady=10)
        self.process_button.pack(pady=20, padx=20, fill='x')
        

        self.status_label = tk.Label(master, text="Statut: En attente de sélection de fichier.", font=self.font_style, fg="gray")
        self.status_label.pack(pady=5)

    def browse_input_file(self):
       
        filepath = filedialog.askopenfilename(
            title="Sélectionner le fichier Excel du rapport",
            filetypes=[("Fichiers Excel", "*.xlsx *.xls")]
        )
        if filepath:
            self.input_filepath.set(filepath)
            self.status_label.config(text=f"Fichier sélectionné : {os.path.basename(filepath)}", fg="blue")

    def run_processing(self):
       
        input_path = self.input_filepath.get()
        
        if not input_path:
            messagebox.showwarning("Avertissement", "Veuillez sélectionner un fichier d'entrée.")
            return

        self.status_label.config(text="Statut: Traitement en cours...", fg="orange")
        self.master.update() 
        processed_df = process_excel_data(input_path)

        if processed_df is not None and not processed_df.empty:
        
            directory = os.path.dirname(input_path)
            base_name = os.path.basename(input_path)
            
           
            base_name_no_ext = os.path.splitext(base_name)[0]
            output_name = f"RESUME_{base_name_no_ext}.xlsx"
            output_path = os.path.join(directory, output_name)
            
 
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