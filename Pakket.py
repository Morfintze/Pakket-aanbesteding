import customtkinter as ctk
from tkinter import messagebox, filedialog
import openpyxl
import os
import shutil
import re
from datetime import datetime, timedelta
from docx import Document
from docx.shared import Inches
from docx.oxml import parse_xml
import requests
from bs4 import BeautifulSoup
from collections import Counter
import time
import json
from dateutil import parser as date_parser
import PyPDF2
from difflib import SequenceMatcher
import warnings

# Onderdruk openpyxl warnings voor niet-ondersteunde afbeeldingen
warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

# Configuratie voor modern thema
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

class AanbestedingToolkit(ctk.CTk):
    def __init__(self):
        super().__init__()
        
        # Venster configuratie
        self.title("🏛️ Aanbesteding Toolkit Pro")
        self.geometry("900x700")
        
        # Header
        self.header = ctk.CTkLabel(
            self, 
            text="Aanbesteding Toolkit", 
            font=ctk.CTkFont(size=32, weight="bold")
        )
        self.header.pack(pady=30)
        
        # Subtitle
        self.subtitle = ctk.CTkLabel(
            self, 
            text="Selecteer je tool uit het dropdown menu", 
            font=ctk.CTkFont(size=14)
        )
        self.subtitle.pack(pady=10)
        
        # Dropdown menu frame
        self.menu_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.menu_frame.pack(pady=20)
        
        # Dropdown
        self.tool_var = ctk.StringVar(value="Selecteer een tool...")
        self.tool_dropdown = ctk.CTkComboBox(
            self.menu_frame,
            values=[
                "NVI Samenvoegen",
                "Aanbestedingsdoc Genereren",
                "Aanbesteding Timeline Generator",
                "📄 Document Eisen Extractor",
                "💰 Prijzenblad Generator",
                "📅 Aanbesteding Dashboard"
            ],
            command=self.tool_selected,
            variable=self.tool_var,
            width=400,
            font=ctk.CTkFont(size=14),
            dropdown_font=ctk.CTkFont(size=12)
        )
        self.tool_dropdown.pack(pady=10)
        
        # Content frame (waar de tool-specifieke UI komt)
        self.content_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.content_frame.pack(pady=20, padx=40, fill="both", expand=True)
        
        # Start button
        self.start_button = ctk.CTkButton(
            self,
            text="▶ Start Geselecteerde Tool",
            command=self.start_tool,
            height=50,
            font=ctk.CTkFont(size=16, weight="bold"),
            fg_color="#2CC985",
            hover_color="#25A370"
        )
        self.start_button.pack(pady=30)
        
        # Info label onderaan
        self.info_label = ctk.CTkLabel(
            self,
            text="Made with ❤️ for Aanbestedingsadviseurs",
            font=ctk.CTkFont(size=10),
            text_color="gray"
        )
        self.info_label.pack(side="bottom", pady=10)
        
        self.current_tool = None
    
    def clear_content_frame(self):
        """Verwijder alle widgets uit content frame"""
        for widget in self.content_frame.winfo_children():
            widget.destroy()
    
    def tool_selected(self, choice):
        """Wanneer een tool geselecteerd wordt"""
        self.current_tool = choice
        self.clear_content_frame()
        
        if choice == "NVI Samenvoegen":
            self.show_nvi_ui()
        elif choice == "Aanbestedingsdoc Genereren":
            self.show_aanbesteding_ui()
        elif choice == "Aanbesteding Timeline Generator":
            self.show_timeline_ui()
        elif choice == "📄 Document Eisen Extractor":
            self.show_extractor_ui()
        elif choice == "💰 Prijzenblad Generator":
            self.show_prijzenblad_ui()
        elif choice == "📅 Aanbesteding Dashboard":
            self.show_dashboard_ui()
    
    def show_nvi_ui(self):
        """UI voor NVI Samenvoegen"""
        label = ctk.CTkLabel(
            self.content_frame,
            text="📊 NVI Bestanden Samenvoegen",
            font=ctk.CTkFont(size=20, weight="bold")
        )
        label.pack(pady=20)
        
        info = ctk.CTkLabel(
            self.content_frame,
            text="Dit tool voegt meerdere Excel bestanden samen tot één bestand.\n"
                 "Je kunt zoveel bestanden toevoegen als je wilt.",
            font=ctk.CTkFont(size=12)
        )
        info.pack(pady=10)
    
    def show_aanbesteding_ui(self):
        """UI voor Aanbestedingsdoc Generator"""
        label = ctk.CTkLabel(
            self.content_frame,
            text="📝 Aanbestedingsdocument Genereren",
            font=ctk.CTkFont(size=20, weight="bold")
        )
        label.pack(pady=20)
        
        info = ctk.CTkLabel(
            self.content_frame,
            text="Genereer een compleet aanbestedingsdocument met mappenstructuur,\n"
                 "logo's en automatisch ingevulde datums.",
            font=ctk.CTkFont(size=12)
        )
        info.pack(pady=10)
    
    def show_timeline_ui(self):
        """UI voor Timeline Generator"""
        label = ctk.CTkLabel(
            self.content_frame,
            text="📅 Aanbesteding Timeline Generator",
            font=ctk.CTkFont(size=20, weight="bold")
        )
        label.pack(pady=20)
        
        info = ctk.CTkLabel(
            self.content_frame,
            text="Genereer een complete planning op basis van de publicatiedatum\n"
                 "met alle wettelijke termijnen voor aanbestedingen.",
            font=ctk.CTkFont(size=12)
        )
        info.pack(pady=10)
    
    def show_extractor_ui(self):
        """UI voor Document Eisen Extractor"""
        label = ctk.CTkLabel(
            self.content_frame,
            text="📄 Document Eisen Extractor",
            font=ctk.CTkFont(size=20, weight="bold")
        )
        label.pack(pady=20)
        
        info = ctk.CTkLabel(
            self.content_frame,
            text="Upload meerdere aanbestedingsdocumenten (PDF, Word, Excel)\n"
                 "en laat het script automatisch alle eisen eruit halen!",
            font=ctk.CTkFont(size=12)
        )
        info.pack(pady=10)
    
    def show_prijzenblad_ui(self):
        """UI voor Prijzenblad Generator"""
        label = ctk.CTkLabel(
            self.content_frame,
            text="💰 Prijzenblad Generator",
            font=ctk.CTkFont(size=20, weight="bold")
        )
        label.pack(pady=20)
        
        info = ctk.CTkLabel(
            self.content_frame,
            text="Upload een leidraad (PDF, Word, Excel) en genereer automatisch\n"
                 "een prijzenblad met alle benodigde kostenposten!",
            font=ctk.CTkFont(size=12)
        )
        info.pack(pady=10)
    
    def show_dashboard_ui(self):
        """UI voor Dashboard"""
        label = ctk.CTkLabel(
            self.content_frame,
            text="📅 Aanbesteding Dashboard",
            font=ctk.CTkFont(size=20, weight="bold")
        )
        label.pack(pady=20)
        
        info = ctk.CTkLabel(
            self.content_frame,
            text="Beheer al je aanbestedingen en belangrijke data op één plek.\n"
                 "Klik op 'Start' om het dashboard te openen.",
            font=ctk.CTkFont(size=12)
        )
        info.pack(pady=10)
    
    def start_tool(self):
        """Start de geselecteerde tool"""
        if not self.current_tool or self.current_tool == "Selecteer een tool...":
            messagebox.showwarning("Geen selectie", "Selecteer eerst een tool uit het dropdown menu!")
            return
        
        if self.current_tool == "NVI Samenvoegen":
            self.run_nvi_samenvoegen()
        elif self.current_tool == "Aanbestedingsdoc Genereren":
            self.run_aanbesteding_generator()
        elif self.current_tool == "Aanbesteding Timeline Generator":
            self.run_timeline_generator()
        elif self.current_tool == "📄 Document Eisen Extractor":
            self.run_document_extractor()
        elif self.current_tool == "💰 Prijzenblad Generator":
            self.run_prijzenblad_generator()
        elif self.current_tool == "📅 Aanbesteding Dashboard":
            self.run_dashboard()
    
    # ==================== TOOL 1: NVI SAMENVOEGEN ====================
    def run_nvi_samenvoegen(self):
        """Originele NVI samenvoegen script"""
        files = []
        
        file1 = filedialog.askopenfilename(
            title="Selecteer het eerste bestand (.xlsx)",
            filetypes=[("Excel files", "*.xlsx")]
        )
        if not file1:
            messagebox.showerror("Fout", "Geen bestand geselecteerd. Script gestopt.")
            return
        files.append(file1)
        
        while True:
            result = messagebox.askyesno(
                "Extra bestand?",
                "Wil je nog een bestand toevoegen?"
            )
            if result:
                next_file = filedialog.askopenfilename(
                    title="Selecteer een extra bestand (.xlsx)",
                    filetypes=[("Excel files", "*.xlsx")]
                )
                if next_file:
                    files.append(next_file)
            else:
                break
        
        try:
            wb_master = openpyxl.load_workbook(files[0])
            sheet_master = wb_master.active
            
            for file in files[1:]:
                wb = openpyxl.load_workbook(file)
                sheet = wb.active
                
                first_empty_row = sheet_master.max_row + 1
                for row in sheet.iter_rows():
                    for cell in row:
                        new_cell = sheet_master.cell(
                            row=first_empty_row + cell.row - 1,
                            column=cell.column
                        )
                        new_cell.value = cell.value
                        if cell.has_style:
                            new_cell._style = cell._style
            
            save_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx")],
                initialfile="samengevoegd.xlsx"
            )
            
            if save_path:
                wb_master.save(save_path)
                messagebox.showinfo(
                    "Succes! ✅",
                    f"Alle bestanden succesvol samengevoegd!\n\nOpgeslagen als:\n{save_path}"
                )
        except Exception as e:
            messagebox.showerror("Fout", f"Er is een fout opgetreden:\n{str(e)}")
    
    # ==================== TOOL 2: AANBESTEDINGSDOC GENEREREN ====================
    def run_aanbesteding_generator(self):
        """Originele aanbestedingsdoc generator script"""
        gemeente = self.input_dialog("Gemeente", "Welke gemeente? (RE, RH, AR of DC):")
        if not gemeente: return
        
        aanbesteding_naam = self.input_dialog("Aanbesteding", "Naam aanbesteding:")
        if not aanbesteding_naam: return
        
        type_aanbesteding = self.input_dialog("Type", "Type aanbesteding? (EVO, MVO of Europees):")
        if not type_aanbesteding: return
        
        try:
            map_naam = f"{gemeente}_ME_{aanbesteding_naam}_{type_aanbesteding}"
            basis_pad = r'C:\Users\mart.evers\OneDrive - de Connectie\Bureaublad\Gegenereerde aanbestedingsdocs'
            nieuwe_map_pad = os.path.join(basis_pad, map_naam)
            
            if not os.path.exists(nieuwe_map_pad):
                os.makedirs(nieuwe_map_pad)
            
            bronpad_mappenstructuur = r'C:\Users\mart.evers\OneDrive - de Connectie\Bureaublad\Scripts\Werkgerelateerd\Overig\Mappenstructuur'
            for mapnaam in os.listdir(bronpad_mappenstructuur):
                bronmap_pad = os.path.join(bronpad_mappenstructuur, mapnaam)
                doelmap_pad = os.path.join(nieuwe_map_pad, mapnaam)
                if os.path.isdir(bronmap_pad):
                    shutil.copytree(bronmap_pad, doelmap_pad, dirs_exist_ok=True)
            
            bronpad_aanbestedingsformaten = r'C:\Users\mart.evers\OneDrive - de Connectie\Bureaublad\Scripts\Werkgerelateerd\Overig\Aanbestedingsformats'
            bron_bestand = os.path.join(bronpad_aanbestedingsformaten, f'{type_aanbesteding}.docx')
            doelpad_aanbestedingsformaat = os.path.join(nieuwe_map_pad, f'Aanbestedingsdocument {map_naam}.docx')
            shutil.copy2(bron_bestand, doelpad_aanbestedingsformaat)
            
            doc = Document(doelpad_aanbestedingsformaat)
            for paragraph in doc.paragraphs:
                if "Naam aanbesteding" in paragraph.text:
                    paragraph.text = paragraph.text.replace("Naam aanbesteding", aanbesteding_naam)
            
            logo_dir = r'C:\Users\mart.evers\OneDrive - de Connectie\Bureaublad\Scripts\Werkgerelateerd\Overig\Logo'
            logo_path = os.path.join(logo_dir, f'{gemeente}.png')
            if os.path.exists(logo_path):
                doc.paragraphs[0].add_run().add_picture(logo_path, width=Inches(6))
            
            doc.save(doelpad_aanbestedingsformaat)
            
            uitnodiging_datum = self.input_dialog("Datum", "Datum van uitnodiging? (DD-MM-YYYY):")
            if not uitnodiging_datum: return
            
            uitnodiging_datum_obj = datetime.strptime(uitnodiging_datum, '%d-%m-%Y')
            
            datums = {
                "Uitnodiging tot inschrijving": uitnodiging_datum_obj.strftime('%d-%m-%Y'),
                "Gelegenheid tot het stellen van vragen": (uitnodiging_datum_obj + timedelta(days=15)).strftime('%d-%m-%Y'),
                "Nota van Inlichtingen": (uitnodiging_datum_obj + timedelta(days=24)).strftime('%d-%m-%Y'),
                "Uiterste termijn indienen inschrijving": (uitnodiging_datum_obj + timedelta(days=39)).strftime('%d-%m-%Y'),
                "Voornemen tot gunning": (uitnodiging_datum_obj + timedelta(days=55)).strftime('%d-%m-%Y'),
                "Verificatie van de documenten": (uitnodiging_datum_obj + timedelta(days=58)).strftime('%d-%m-%Y'),
                "Definitieve gunning": (uitnodiging_datum_obj + timedelta(days=61)).strftime('%d-%m-%Y'),
                "Ingangsdatum raamovereenkomst / overeenkomst": (uitnodiging_datum_obj + timedelta(days=66)).strftime('%d-%m-%Y')
            }
            
            doc = Document(doelpad_aanbestedingsformaat)
            
            planning_tabel = None
            for table in doc.tables:
                for row in table.rows:
                    if "Uiterste termijn indienen Inschrijving" in row.cells[0].text:
                        planning_tabel = table
                        break
                if planning_tabel:
                    break
            
            if planning_tabel:
                for row in planning_tabel.rows:
                    activiteit = row.cells[0].text.strip()
                    if activiteit in datums:
                        row.cells[1].text = datums[activiteit]
            
            keuze = self.input_dialog("Type overeenkomst", "Raamovereenkomst of overeenkomst?:")
            if keuze:
                vervangwoord = keuze.lower() if keuze.lower() in ["raamovereenkomst", "overeenkomst"] else keuze
                
                for paragraph in doc.paragraphs:
                    if "@#!" in paragraph.text:
                        paragraph.text = paragraph.text.replace("@#!", vervangwoord)
                
                for table in doc.tables:
                    for row in table.rows:
                        for cell in row.cells:
                            for paragraph in cell.paragraphs:
                                if "@#!" in paragraph.text:
                                    paragraph.text = paragraph.text.replace("@#!", vervangwoord)
                
                for paragraph in doc.paragraphs:
                    if "@@@@@@@" in paragraph.text:
                        paragraph.text = paragraph.text.replace("@@@@@@@", aanbesteding_naam)
            
            doc.save(doelpad_aanbestedingsformaat)
            
            messagebox.showinfo(
                "Succes! ✅",
                f"Aanbestedingsdocument succesvol gegenereerd!\n\nLocatie:\n{nieuwe_map_pad}"
            )
        
        except Exception as e:
            messagebox.showerror("Fout", f"Er is een fout opgetreden:\n{str(e)}")
    
    # ==================== TOOL 3: TIMELINE GENERATOR ====================
    def is_werkdag(self, datum):
        """Check of datum een werkdag is"""
        if datum.weekday() >= 5:
            return False
        
        feestdagen = [
            datetime(2025, 1, 1), datetime(2025, 4, 18), datetime(2025, 4, 21),
            datetime(2025, 4, 26), datetime(2025, 5, 5), datetime(2025, 5, 29),
            datetime(2025, 6, 9), datetime(2025, 12, 25), datetime(2025, 12, 26),
            datetime(2026, 1, 1), datetime(2026, 4, 3), datetime(2026, 4, 6),
            datetime(2026, 4, 27), datetime(2026, 5, 5), datetime(2026, 5, 14),
            datetime(2026, 5, 25), datetime(2026, 12, 25), datetime(2026, 12, 26),
        ]
        
        return datum.date() not in [fd.date() for fd in feestdagen]
    
    def volgende_werkdag(self, datum):
        """Geef de eerstvolgende werkdag"""
        while not self.is_werkdag(datum):
            datum += timedelta(days=1)
        return datum
    
    def run_timeline_generator(self):
        """Timeline generator met wettelijke termijnen"""
        procedure = self.choice_dialog(
            "Procedure Type",
            "Welk type aanbestedingsprocedure?",
            ["Europees Openbaar", "Europees Niet-Openbaar", "Nationaal Openbaar", "Nationaal Niet-Openbaar"]
        )
        if not procedure: return
        
        publicatie_datum_str = self.input_dialog(
            "Publicatiedatum",
            "Wat is de gewenste publicatiedatum? (DD-MM-YYYY):"
        )
        if not publicatie_datum_str: return
        
        try:
            publicatie_datum = datetime.strptime(publicatie_datum_str, '%d-%m-%Y')
            
            if procedure == "Europees Openbaar":
                min_inschrijving_dagen = 35
                standstill_dagen = 15
            elif procedure == "Europees Niet-Openbaar":
                min_selectie_dagen = 30
                min_inschrijving_dagen = 30
                standstill_dagen = 15
            elif procedure == "Nationaal Openbaar":
                min_inschrijving_dagen = 30
                standstill_dagen = 20
            else:
                min_selectie_dagen = 20
                min_inschrijving_dagen = 20
                standstill_dagen = 20
            
            timeline = {}
            timeline["📢 Publicatiedatum"] = publicatie_datum.strftime('%d-%m-%Y')
            
            if "Niet-Openbaar" in procedure:
                vragen_selectie = publicatie_datum + timedelta(days=10)
                antwoorden_selectie = self.volgende_werkdag(publicatie_datum + timedelta(days=13))
                deadline_selectie = publicatie_datum + timedelta(days=min_selectie_dagen)
                
                timeline["❓ Uiterste datum vragen (selectie)"] = vragen_selectie.strftime('%d-%m-%Y')
                timeline["💬 Publicatie nota van inlichtingen (selectie)"] = antwoorden_selectie.strftime('%d-%m-%Y')
                timeline["📨 Deadline aanvragen selectie"] = deadline_selectie.strftime('%d-%m-%Y')
                timeline["✅ Uitnodiging geselecteerde kandidaten"] = (deadline_selectie + timedelta(days=7)).strftime('%d-%m-%Y')
                
                gunning_start = deadline_selectie + timedelta(days=7)
                vragen_gunning = gunning_start + timedelta(days=10)
                nota_datum = self.volgende_werkdag(vragen_gunning + timedelta(days=7))
                deadline_inschrijving = gunning_start + timedelta(days=min_inschrijving_dagen)
            else:
                vragen_gunning = publicatie_datum + timedelta(days=15)
                nota_datum = self.volgende_werkdag(vragen_gunning + timedelta(days=7))
                deadline_inschrijving = publicatie_datum + timedelta(days=min_inschrijving_dagen)
            
            timeline["❓ Uiterste datum vragen (gunning)"] = vragen_gunning.strftime('%d-%m-%Y')
            timeline["💬 Publicatie nota van inlichtingen"] = nota_datum.strftime('%d-%m-%Y')
            timeline["⏰ Deadline inschrijving"] = deadline_inschrijving.strftime('%d-%m-%Y')
            timeline["🔍 Beoordeling inschrijvingen"] = (deadline_inschrijving + timedelta(days=7)).strftime('%d-%m-%Y')
            
            voornemen_datum = deadline_inschrijving + timedelta(days=14)
            timeline["📋 Voornemen gunning"] = voornemen_datum.strftime('%d-%m-%Y')
            timeline["⏸️ Start standstill periode"] = voornemen_datum.strftime('%d-%m-%Y')
            
            definitief_datum = self.volgende_werkdag(voornemen_datum + timedelta(days=21))
            timeline["✔️ Definitieve gunning"] = definitief_datum.strftime('%d-%m-%Y')
            
            contract_datum = definitief_datum + timedelta(days=5)
            timeline["📝 Contractondertekening (verwacht)"] = contract_datum.strftime('%d-%m-%Y')
            timeline["🚀 Start overeenkomst (verwacht)"] = (contract_datum + timedelta(days=5)).strftime('%d-%m-%Y')
            
            self.show_timeline_result(procedure, timeline)
            
        except ValueError:
            messagebox.showerror("Fout", "Ongeldige datum! Gebruik DD-MM-YYYY formaat.")
        except Exception as e:
            messagebox.showerror("Fout", f"Er is een fout opgetreden:\n{str(e)}")
    
    def show_timeline_result(self, procedure, timeline, interne_planning, heeft_twee_nvi):
        """Toon timeline resultaat"""
        result_window = ctk.CTkToplevel(self)
        result_window.title("📅 Aanbesteding Timeline")
        result_window.geometry("900x800")
        
        # Scrollable frame voor alles
        main_scroll = ctk.CTkScrollableFrame(result_window, width=850, height=700)
        main_scroll.pack(pady=10, padx=20, fill="both", expand=True)
        
        # Header Externe Planning
        header = ctk.CTkLabel(
            main_scroll,
            text=f"Externe Timeline: {procedure}",
            font=ctk.CTkFont(size=22, weight="bold")
        )
        header.pack(pady=20)
        
        if heeft_twee_nvi:
            nvi_info = ctk.CTkLabel(
                main_scroll,
                text="ℹ️ Met 2 Nota's van Inlichtingen",
                font=ctk.CTkFont(size=11),
                text_color="orange"
            )
            nvi_info.pack(pady=5)
        
        # Externe timeline items
        externe_frame = ctk.CTkFrame(main_scroll)
        externe_frame.pack(pady=10, padx=10, fill="x")
        
        for label, datum in timeline.items():
            item_frame = ctk.CTkFrame(externe_frame)
            item_frame.pack(pady=5, padx=10, fill="x")
            
            label_widget = ctk.CTkLabel(
                item_frame,
                text=label,
                font=ctk.CTkFont(size=13, weight="bold"),
                anchor="w"
            )
            label_widget.pack(side="left", padx=10, pady=10)
            
            datum_widget = ctk.CTkLabel(
                item_frame,
                text=datum,
                font=ctk.CTkFont(size=13),
                anchor="e"
            )
            datum_widget.pack(side="right", padx=10, pady=10)
        
        # Separator
        separator = ctk.CTkFrame(main_scroll, height=3, fg_color="gray")
        separator.pack(fill="x", pady=30, padx=20)
        
        # Header Interne Planning
        interne_header = ctk.CTkLabel(
            main_scroll,
            text="📋 Interne Planning",
            font=ctk.CTkFont(size=22, weight="bold")
        )
        interne_header.pack(pady=20)
        
        interne_info = ctk.CTkLabel(
            main_scroll,
            text="Planning voor intern gebruik - gebaseerd op externe termijnen",
            font=ctk.CTkFont(size=11),
            text_color="gray"
        )
        interne_info.pack(pady=5)
        
        # Interne planning tabel
        interne_frame = ctk.CTkFrame(main_scroll)
        interne_frame.pack(pady=10, padx=10, fill="x")
        
        # Tabel headers
        header_frame = ctk.CTkFrame(interne_frame, fg_color="#1f538d")
        header_frame.pack(fill="x", padx=5, pady=5)
        
        actie_header = ctk.CTkLabel(
            header_frame,
            text="Actie",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="white",
            width=300,
            anchor="w"
        )
        actie_header.pack(side="left", padx=10, pady=8)
        
        datum_header = ctk.CTkLabel(
            header_frame,
            text="Datum",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="white",
            width=250,
            anchor="w"
        )
        datum_header.pack(side="left", padx=10, pady=8)
        
        persoon_header = ctk.CTkLabel(
            header_frame,
            text="Persoon",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="white",
            width=150,
            anchor="w"
        )
        persoon_header.pack(side="left", padx=10, pady=8)
        
        # Planning items
        for item in interne_planning:
            row_frame = ctk.CTkFrame(interne_frame)
            row_frame.pack(fill="x", padx=5, pady=2)
            
            actie_label = ctk.CTkLabel(
                row_frame,
                text=item["actie"],
                font=ctk.CTkFont(size=11),
                width=300,
                anchor="w"
            )
            actie_label.pack(side="left", padx=10, pady=8)
            
            datum_label = ctk.CTkLabel(
                row_frame,
                text=item["datum"],
                font=ctk.CTkFont(size=11),
                width=250,
                anchor="w"
            )
            datum_label.pack(side="left", padx=10, pady=8)
            
            persoon_label = ctk.CTkLabel(
                row_frame,
                text=item["persoon"],
                font=ctk.CTkFont(size=11),
                width=150,
                anchor="w",
                text_color="gray"
            )
            persoon_label.pack(side="left", padx=10, pady=8)
        
        # Export buttons onderaan
        button_frame = ctk.CTkFrame(result_window, fg_color="transparent")
        button_frame.pack(pady=10)
        
        export_btn = ctk.CTkButton(
            button_frame,
            text="📄 Exporteer naar .txt",
            command=lambda: self.export_timeline(timeline, procedure, interne_planning)
        )
        export_btn.pack(side="left", padx=5)
        
        export_excel_btn = ctk.CTkButton(
            button_frame,
            text="📊 Exporteer naar Excel",
            command=lambda: self.export_timeline_excel(timeline, procedure, interne_planning)
        )
        export_excel_btn.pack(side="left", padx=5)
    
    def export_timeline(self, timeline, procedure, interne_planning):
        """Exporteer timeline"""
        save_path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("Text files", "*.txt")],
            initialfile=f"Timeline_{procedure.replace(' ', '_')}.txt"
        )
        
        if save_path:
            with open(save_path, 'w', encoding='utf-8') as f:
                f.write(f"AANBESTEDING TIMELINE\n")
                f.write(f"Procedure: {procedure}\n")
                f.write(f"{'='*80}\n\n")
                
                f.write(f"EXTERNE PLANNING\n")
                f.write(f"{'-'*80}\n\n")
                
                for label, datum in timeline.items():
                    f.write(f"{label:<50} {datum}\n")
                
                f.write(f"\n{'='*80}\n\n")
                f.write(f"INTERNE PLANNING\n")
                f.write(f"{'-'*80}\n\n")
                f.write(f"{'Actie':<45} {'Datum':<30} {'Persoon'}\n")
                f.write(f"{'-'*80}\n")
                
                for item in interne_planning:
                    f.write(f"{item['actie']:<45} {item['datum']:<30} {item['persoon']}\n")
                
                f.write(f"\n{'='*80}\n")
                f.write(f"Gegenereerd op: {datetime.now().strftime('%d-%m-%Y om %H:%M')}\n")
            
            messagebox.showinfo("Succes! ✅", f"Timeline geëxporteerd naar:\n{save_path}")
    
    def export_timeline_excel(self, timeline, procedure, interne_planning):
        """Exporteer timeline naar Excel"""
        try:
            wb = openpyxl.Workbook()
            
            # Sheet 1: Externe Planning
            ws1 = wb.active
            ws1.title = "Externe Planning"
            
            # Header
            ws1['A1'] = "EXTERNE PLANNING"
            ws1['A1'].font = openpyxl.styles.Font(bold=True, size=14)
            ws1['A2'] = f"Procedure: {procedure}"
            ws1['A3'] = f"Gegenereerd: {datetime.now().strftime('%d-%m-%Y om %H:%M')}"
            
            # Headers
            ws1['A5'] = "Mijlpaal"
            ws1['B5'] = "Datum"
            ws1['A5'].font = openpyxl.styles.Font(bold=True)
            ws1['B5'].font = openpyxl.styles.Font(bold=True)
            
            row = 6
            for label, datum in timeline.items():
                ws1[f'A{row}'] = label
                ws1[f'B{row}'] = datum
                row += 1
            
            # Sheet 2: Interne Planning
            ws2 = wb.create_sheet("Interne Planning")
            
            ws2['A1'] = "INTERNE PLANNING"
            ws2['A1'].font = openpyxl.styles.Font(bold=True, size=14)
            
            # Headers
            ws2['A3'] = "Actie"
            ws2['B3'] = "Datum"
            ws2['C3'] = "Persoon"
            for cell in ['A3', 'B3', 'C3']:
                ws2[cell].font = openpyxl.styles.Font(bold=True)
                ws2[cell].fill = openpyxl.styles.PatternFill(start_color="1F538D", end_color="1F538D", fill_type="solid")
                ws2[cell].font = openpyxl.styles.Font(bold=True, color="FFFFFF")
            
            row = 4
            for item in interne_planning:
                ws2[f'A{row}'] = item['actie']
                ws2[f'B{row}'] = item['datum']
                ws2[f'C{row}'] = item['persoon']
                row += 1
            
            # Column widths
            ws1.column_dimensions['A'].width = 50
            ws1.column_dimensions['B'].width = 25
            ws2.column_dimensions['A'].width = 50
            ws2.column_dimensions['B'].width = 35
            ws2.column_dimensions['C'].width = 25
            
            # Opslaan
            save_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx")],
                initialfile=f"Timeline_{procedure.replace(' ', '_')}.xlsx"
            )
            
            if save_path:
                wb.save(save_path)
                messagebox.showinfo("Succes! ✅", f"Timeline geëxporteerd naar:\n{save_path}")
        
        except Exception as e:
            messagebox.showerror("Fout", f"Fout bij exporteren:\n{str(e)}")
    
    # ==================== TOOL 4: DOCUMENT EISEN EXTRACTOR ====================
    def run_document_extractor(self):
        """Document Eisen Extractor - upload meerdere bestanden"""
        
        # Bestand selectie
        filetypes = [
            ("Alle ondersteunde bestanden", "*.pdf *.docx *.xlsx"),
            ("PDF bestanden", "*.pdf"),
            ("Word bestanden", "*.docx"),
            ("Excel bestanden", "*.xlsx"),
            ("Alle bestanden", "*.*")
        ]
        
        bestanden = filedialog.askopenfilenames(
            title="Selecteer aanbestedingsdocumenten",
            filetypes=filetypes
        )
        
        if not bestanden:
            messagebox.showinfo("Geannuleerd", "Geen bestanden geselecteerd.")
            return
        
        # Toon progress window
        self.process_documenten(bestanden)
    
    def lees_pdf(self, filepath):
        """Lees tekst uit PDF"""
        try:
            tekst = ""
            with open(filepath, 'rb') as file:
                pdf_reader = PyPDF2.PdfReader(file)
                for page in pdf_reader.pages:
                    tekst += page.extract_text() + "\n"
            return tekst
        except Exception as e:
            return f"[Fout bij lezen PDF: {str(e)}]"
    
    def lees_word(self, filepath):
        """Lees tekst uit Word document"""
        try:
            doc = Document(filepath)
            tekst = ""
            for para in doc.paragraphs:
                tekst += para.text + "\n"
            # Lees ook tabellen
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        tekst += cell.text + " "
                    tekst += "\n"
            return tekst
        except Exception as e:
            return f"[Fout bij lezen Word: {str(e)}]"
    
    def lees_excel(self, filepath):
        """Lees tekst uit Excel"""
        try:
            wb = openpyxl.load_workbook(filepath)
            tekst = ""
            for sheet in wb.worksheets:
                tekst += f"\n=== {sheet.title} ===\n"
                for row in sheet.iter_rows():
                    row_tekst = []
                    for cell in row:
                        if cell.value:
                            row_tekst.append(str(cell.value))
                    if row_tekst:
                        tekst += " | ".join(row_tekst) + "\n"
            return tekst
        except Exception as e:
            return f"[Fout bij lezen Excel: {str(e)}]"
    
    def extraheer_eisen_uit_tekst(self, tekst, bestandsnaam):
        """Extraheer eisen uit tekst"""
        eisen = []
        
        # Zoek naar hoofdstukken met eisen
        eisen_headers = [
            r'(?i)(programma van eisen|minimumeisen|technische eisen|functionele eisen|kwaliteitseisen)',
            r'(?i)(^eisen$|^eis\s+\d+)',
            r'(?i)(requirements|specifications)'
        ]
        
        regels = tekst.split('\n')
        in_eisen_sectie = False
        huidige_eis = ""
        
        for i, regel in enumerate(regels):
            regel_clean = regel.strip()
            
            if not regel_clean:
                if huidige_eis:
                    eisen.append({
                        'tekst': huidige_eis,
                        'bron': bestandsnaam
                    })
                    huidige_eis = ""
                continue
            
            # Check of we in een eisen sectie zijn
            for pattern in eisen_headers:
                if re.search(pattern, regel_clean):
                    in_eisen_sectie = True
                    break
            
            # Stop als we een ander hoofdstuk tegenkomen
            if in_eisen_sectie and re.match(r'^[A-Z\d]+\.?\s+[A-Z]', regel_clean) and len(regel_clean) < 100:
                # Check of dit niet gewoon een eis is maar een nieuw hoofdstuk
                if not any(keyword in regel_clean.lower() for keyword in ['eis', 'moet', 'dient', 'verplicht', 'minimaal']):
                    in_eisen_sectie = False
            
            if in_eisen_sectie:
                # Check of dit een nieuwe eis is (nummering, bullet, etc.)
                if re.match(r'^[\d\-•\*]+[\.\):]?\s+', regel_clean) or regel_clean[0].isupper():
                    if huidige_eis:
                        eisen.append({
                            'tekst': huidige_eis,
                            'bron': bestandsnaam
                        })
                    huidige_eis = regel_clean
                else:
                    # Voeg toe aan huidige eis
                    if huidige_eis:
                        huidige_eis += " " + regel_clean
        
        # Voeg laatste eis toe
        if huidige_eis:
            eisen.append({
                'tekst': huidige_eis,
                'bron': bestandsnaam
            })
        
        # Alternatieve methode: vind zinnen met eis-indicatoren
        if len(eisen) < 5:
            eis_keywords = [
                'moet', 'dient', 'verplicht', 'noodzakelijk', 'vereist',
                'minimaal', 'beschikt over', 'in bezit van', 'certificaat',
                'ervaring', 'ISO', 'NEN', 'VCA', 'conform'
            ]
            
            for regel in regels:
                regel_clean = regel.strip()
                if len(regel_clean) > 30 and any(keyword in regel_clean.lower() for keyword in eis_keywords):
                    # Verwijder nummering aan begin
                    regel_clean = re.sub(r'^[\d\-•\*]+[\.\):]?\s+', '', regel_clean)
                    if regel_clean and len(regel_clean) > 20:
                        eisen.append({
                            'tekst': regel_clean,
                            'bron': bestandsnaam
                        })
        
        return eisen
    
    def zijn_vergelijkbaar(self, tekst1, tekst2, threshold=0.8):
        """Check of twee teksten vergelijkbaar zijn (voor dubbeling detectie)"""
        # Normaliseer teksten
        t1 = re.sub(r'\s+', ' ', tekst1.lower()).strip()
        t2 = re.sub(r'\s+', ' ', tekst2.lower()).strip()
        
        # Exacte match
        if t1 == t2:
            return True
        
        # Similarity ratio
        ratio = SequenceMatcher(None, t1, t2).ratio()
        return ratio >= threshold
    
    def verwijder_dubbelingen(self, eisen_lijst):
        """Verwijder dubbele eisen"""
        unieke_eisen = []
        
        for eis in eisen_lijst:
            is_dubbel = False
            for unieke in unieke_eisen:
                if self.zijn_vergelijkbaar(eis['tekst'], unieke['tekst'], threshold=0.85):
                    is_dubbel = True
                    # Voeg bron toe aan bestaande eis
                    if 'bronnen' not in unieke:
                        unieke['bronnen'] = [unieke['bron']]
                    if eis['bron'] not in unieke['bronnen']:
                        unieke['bronnen'].append(eis['bron'])
                    break
            
            if not is_dubbel:
                unieke_eisen.append(eis)
        
        return unieke_eisen
    
    def process_documenten(self, bestanden):
        """Verwerk alle documenten en extraheer eisen"""
        progress_window = ctk.CTkToplevel(self)
        progress_window.title("📄 Documenten Verwerken")
        progress_window.geometry("700x500")
        progress_window.grab_set()
        
        header = ctk.CTkLabel(
            progress_window,
            text="Documenten aan het verwerken...",
            font=ctk.CTkFont(size=20, weight="bold")
        )
        header.pack(pady=20)
        
        progress_text = ctk.CTkTextbox(progress_window, width=650, height=400)
        progress_text.pack(pady=10, padx=20)
        
        def log(message):
            progress_text.insert("end", f"{message}\n")
            progress_text.see("end")
            progress_window.update()
        
        alle_eisen = []
        
        log(f"📁 {len(bestanden)} bestand(en) geselecteerd\n")
        
        for i, bestand in enumerate(bestanden, 1):
            bestandsnaam = os.path.basename(bestand)
            extensie = os.path.splitext(bestand)[1].lower()
            
            log(f"[{i}/{len(bestanden)}] Verwerken: {bestandsnaam}")
            
            try:
                if extensie == '.pdf':
                    tekst = self.lees_pdf(bestand)
                    log(f"   ✓ PDF gelezen ({len(tekst)} karakters)")
                elif extensie == '.docx':
                    tekst = self.lees_word(bestand)
                    log(f"   ✓ Word gelezen ({len(tekst)} karakters)")
                elif extensie == '.xlsx':
                    tekst = self.lees_excel(bestand)
                    log(f"   ✓ Excel gelezen ({len(tekst)} karakters)")
                else:
                    log(f"   ⚠️ Onbekend bestandstype, overgeslagen")
                    continue
                
                # Extraheer eisen
                eisen = self.extraheer_eisen_uit_tekst(tekst, bestandsnaam)
                log(f"   ✓ {len(eisen)} eisen gevonden")
                alle_eisen.extend(eisen)
                
            except Exception as e:
                log(f"   ❌ Fout: {str(e)}")
        
        log(f"\n{'='*60}")
        log(f"📊 Totaal gevonden: {len(alle_eisen)} eisen")
        log(f"🔍 Dubbelingen verwijderen...")
        
        unieke_eisen = self.verwijder_dubbelingen(alle_eisen)
        
        log(f"✅ Na verwijderen dubbelingen: {len(unieke_eisen)} unieke eisen")
        log(f"{'='*60}\n")
        log(f"✓ Verwerking compleet!")
        log(f"\n🎉 Resultaten worden geopend...")
        
        # Wacht even zodat gebruiker de log kan zien
        progress_window.after(1500, lambda: [progress_window.destroy(), self.toon_geextraheerde_eisen(unieke_eisen)])
    
    def toon_geextraheerde_eisen(self, eisen):
        """Toon geëxtraheerde eisen"""
        if not eisen:
            messagebox.showinfo("Geen eisen", "Er zijn geen eisen gevonden in de documenten.")
            return
        
        result_window = ctk.CTkToplevel(self)
        result_window.title("📋 Geëxtraheerde Eisen")
        result_window.geometry("1100x750")
        
        header = ctk.CTkLabel(
            result_window,
            text=f"Geëxtraheerde Eisen ({len(eisen)})",
            font=ctk.CTkFont(size=24, weight="bold")
        )
        header.pack(pady=20)
        
        # Loading label
        loading_label = ctk.CTkLabel(
            result_window,
            text="⏳ Eisen aan het laden, even geduld...",
            font=ctk.CTkFont(size=14),
            text_color="orange"
        )
        loading_label.pack(pady=10)
        
        info = ctk.CTkLabel(
            result_window,
            text="✅ = Eis is geselecteerd | Klik op checkbox om te selecteren/deselecteren",
            font=ctk.CTkFont(size=11),
            text_color="gray"
        )
        info.pack(pady=5)
        
        # Scrollable frame
        scroll_frame = ctk.CTkScrollableFrame(result_window, width=1050, height=500)
        scroll_frame.pack(pady=10, padx=20, fill="both", expand=True)
        
        # Buttons frame (maak nu al aan)
        button_frame = ctk.CTkFrame(result_window, fg_color="transparent")
        button_frame.pack(pady=15)
        
        checkboxes = []
        
        # Render eisen in batches om UI responsive te houden
        def render_eisen():
            loading_label.configure(text=f"⏳ Laden... 0/{len(eisen)}")
            result_window.update()
            
            batch_size = 20
            for batch_start in range(0, len(eisen), batch_size):
                batch_end = min(batch_start + batch_size, len(eisen))
                
                for i in range(batch_start, batch_end):
                    eis = eisen[i]
                    var = ctk.IntVar(value=1)
                    
                    eis_frame = ctk.CTkFrame(scroll_frame)
                    eis_frame.pack(fill="x", pady=3, padx=10)
                    
                    # Checkbox met eis tekst
                    eis_tekst = eis['tekst'][:200] + ('...' if len(eis['tekst']) > 200 else '')
                    
                    cb = ctk.CTkCheckBox(
                        eis_frame,
                        text=f"{i+1}. {eis_tekst}",
                        variable=var,
                        font=ctk.CTkFont(size=11)
                    )
                    cb.pack(anchor="w", padx=10, pady=8, fill="x")
                    
                    # Bron info
                    bronnen = eis.get('bronnen', [eis.get('bron', 'Onbekend')])
                    bron_tekst = f"   📄 Bron: {', '.join(bronnen)}"
                    
                    bron_label = ctk.CTkLabel(
                        eis_frame,
                        text=bron_tekst,
                        font=ctk.CTkFont(size=9),
                        text_color="gray",
                        anchor="w"
                    )
                    bron_label.pack(anchor="w", padx=30, pady=(0, 5))
                    
                    checkboxes.append((eis['tekst'], var, bronnen))
                
                # Update progress
                loading_label.configure(text=f"⏳ Laden... {batch_end}/{len(eisen)}")
                result_window.update()
            
            # Verwijder loading label
            loading_label.destroy()
            
            # Toon succes bericht
            success_label = ctk.CTkLabel(
                result_window,
                text=f"✅ {len(eisen)} eisen geladen!",
                font=ctk.CTkFont(size=12),
                text_color="#2CC985"
            )
            success_label.pack(after=info, pady=5)
            
            # Voeg nu de button functionaliteit toe
            setup_buttons()
        
        def setup_buttons():
            """Setup buttons na het laden van eisen"""
            
            def exporteer():
                geselecteerde = [(tekst, bronnen) for tekst, var, bronnen in checkboxes if var.get() == 1]
                
                if not geselecteerde:
                    messagebox.showwarning("Geen selectie", "Selecteer minimaal 1 eis!")
                    return
                
                # Export naar Word
                try:
                    doc = Document()
                    doc.add_heading('Geëxtraheerde Eisen uit Aanbestedingsdocumenten', 0)
                    doc.add_paragraph(f'Datum: {datetime.now().strftime("%d-%m-%Y om %H:%M")}')
                    doc.add_paragraph(f'Aantal geselecteerde eisen: {len(geselecteerde)}')
                    doc.add_paragraph('')
                    
                    doc.add_heading('Eisen', 1)
                    
                    for i, (tekst, bronnen) in enumerate(geselecteerde, 1):
                        # Eis nummer en tekst
                        doc.add_paragraph(f'{i}. {tekst}', style='List Number')
                        
                        # Voeg bron toe als opmerking (klein lettertype)
                        bron_p = doc.add_paragraph(f'Bron: {", ".join(bronnen)}')
                        for run in bron_p.runs:
                            run.font.size = 152400  # 9pt in twips (9 * 12700 * 2)
                            run.font.italic = True
                        doc.add_paragraph('')
                    
                    save_path = filedialog.asksaveasfilename(
                        defaultextension=".docx",
                        filetypes=[("Word document", "*.docx")],
                        initialfile="Gextraheerde_Eisen.docx"
                    )
                    
                    if save_path:
                        doc.save(save_path)
                        messagebox.showinfo(
                            "Succes! ✅",
                            f"Eisen geëxporteerd!\n\n"
                            f"Aantal: {len(geselecteerde)}\n"
                            f"Opgeslagen als:\n{save_path}"
                        )
                        result_window.destroy()
                
                except Exception as e:
                    messagebox.showerror("Fout", f"Fout bij exporteren:\n{str(e)}")
            
            export_btn = ctk.CTkButton(
                button_frame,
                text="💾 Exporteer naar Word",
                command=exporteer,
                width=200,
                height=45,
                font=ctk.CTkFont(size=14, weight="bold"),
                fg_color="#2CC985",
                hover_color="#25A370"
            )
            export_btn.pack(side="left", padx=5)
            
            selecteer_alles_btn = ctk.CTkButton(
                button_frame,
                text="☑️ Selecteer Alles",
                command=lambda: [var.set(1) for _, var, _ in checkboxes],
                width=150,
                height=45
            )
            selecteer_alles_btn.pack(side="left", padx=5)
            
            deselecteer_alles_btn = ctk.CTkButton(
                button_frame,
                text="☐ Deselecteer Alles",
                command=lambda: [var.set(0) for _, var, _ in checkboxes],
                width=150,
                height=45
            )
            deselecteer_alles_btn.pack(side="left", padx=5)
            
            cancel_btn = ctk.CTkButton(
                button_frame,
                text="❌ Sluiten",
                command=result_window.destroy,
                width=150,
                height=45
            )
            cancel_btn.pack(side="left", padx=5)
        
        # Start rendering na een korte delay zodat het venster eerst verschijnt
        result_window.after(100, render_eisen)
        """Database met veel voorkomende eisen per sector"""
        return {
            "schapenbegrazing": {
                "categorie": "Groen & Natuur",
                "eisen": [
                    "Aantoonbare ervaring met schapenbegrazing (min. 3 jaar)",
                    "Beschikking over eigen kudde schapen",
                    "Raszuivere, gezonde schapen met gezondheidscertificaten",
                    "Kudde groot genoeg voor effectieve begrazing van het gebied",
                    "24/7 bereikbaarheid van de schapenhouder",
                    "Dagelijkse controle van de schapen en het terrein",
                    "Herstel van beschadigde afrastering binnen 24 uur",
                    "Verzekering voor aansprakelijkheid en dierenwelzijn",
                    "Noodplan bij ziekte, ontsnapping of calamiteiten",
                    "Transportmiddel voor verplaatsing van schapen beschikbaar",
                    "Kennis van flora en fauna in het gebied",
                    "Rapportage over graasgedrag en terreinveranderingen",
                    "Schapen voorzien van oormerken conform regelgeving",
                    "Veterinaire begeleiding en vaccinatieschema",
                    "Afvoer van kadavers conform wettelijke voorschriften"
                ]
            },
            "ict": {
                "categorie": "ICT & Software",
                "eisen": [
                    "ISO 27001 certificering voor informatiebeveiliging",
                    "ISO 9001 kwaliteitsmanagement certificaat",
                    "AVG-compliant met verwerkersovereenkomst",
                    "24/7 support met response tijd < 4 uur",
                    "Uptime garantie minimaal 99,5%",
                    "Gegevensopslag binnen EU/EER",
                    "Automatische back-ups minimaal dagelijks",
                    "SSL/TLS encryptie voor alle datatransport",
                    "Two-factor authenticatie (2FA) beschikbaar",
                    "Jaarlijkse penetratietests door externe partij",
                    "API beschikbaar voor koppelingen (REST/SOAP)",
                    "Logging van alle systeemhandelingen",
                    "DPIA uitgevoerd en beschikbaar",
                    "Disaster recovery plan aanwezig",
                    "Minimaal 3 trainingen voor eindgebruikers"
                ]
            },
            "schoonmaak": {
                "categorie": "Schoonmaak & Facilitair",
                "eisen": [
                    "SNS-label of gelijkwaardig certificaat",
                    "Gebruik van Ecolabel gecertificeerde schoonmaakmiddelen",
                    "CAO Schoonmaak- en Glazenwassersbranche van toepassing",
                    "Personeel in vaste dienst (geen ZZP)",
                    "VOG verplicht voor alle medewerkers",
                    "Schoonmaakplan conform NEN-EN 13549",
                    "Vaste objectleider/contactpersoon toegewezen",
                    "Maandelijkse kwaliteitscontroles met rapportage",
                    "Vervanging bij ziekte binnen 2 uur geregeld",
                    "Eigen professionele apparatuur en materialen",
                    "Doseersystemen voor chemische middelen",
                    "Veiligheidsinformatiebladen van alle producten",
                    "Back-up apparatuur bij storing beschikbaar",
                    "Jaarlijks scholingsplan voor personeel",
                    "Werkinstructies in het Nederlands"
                ]
            },
            "bouw": {
                "categorie": "Bouw & Onderhoud",
                "eisen": [
                    "VCA** certificaat (of gelijkwaardig)",
                    "Aangesloten bij erkende tuchtrechter",
                    "Uitvoering conform Bouwbesluit en NEN-normen",
                    "CAR-verzekering actueel en toereikend",
                    "Garantietermijn minimaal 5 jaar op constructies",
                    "Personeel met VCA diploma",
                    "Voorman/werkvoorbereider met VCA-VOL",
                    "BHV-er aanwezig op locatie",
                    "Wekelijkse voortgangsrapportage",
                    "Vooroverleg voor aanvang werkzaamheden",
                    "Oplevering conform NEN 2767",
                    "Foto- en videodocumentatie",
                    "Revisietekeningen (as-built) bij oplevering",
                    "CO2-prestatieladder niveau 3 of hoger",
                    "Minimaal 50% duurzame materialen waar mogelijk"
                ]
            },
            "catering": {
                "categorie": "Catering & Horeca",
                "eisen": [
                    "HACCP-certificaat verplicht",
                    "IFS Food Standard of BRC certificering",
                    "Hygiënecode Horeca van toepassing",
                    "Minimaal 40% biologische producten",
                    "Seizoensgebonden en regionale producten",
                    "Allergenen duidelijk gekenmerkt",
                    "Vegetarische en veganistische opties standaard",
                    "Halal/kosher opties op aanvraag",
                    "Personeel met Basisregels Hygiëne certificaat",
                    "Chefkok met minimaal 5 jaar ervaring",
                    "VOG voor alle personeelsleden",
                    "Warme maaltijden binnen 30 min na bereiding",
                    "Temperatuurregistratie koeling en warmhouding",
                    "Proefmaaltijd voorafgaand aan contract",
                    "Flexibiliteit in aantal personen (+/- 10%)"
                ]
            },
            "vervoer": {
                "categorie": "Vervoer & Mobiliteit",
                "eisen": [
                    "Wagenpark minimaal EURO-6 norm",
                    "SKL-certificaat of gelijkwaardig",
                    "24/7 meldkamer/dispatching beschikbaar",
                    "Vergunning personenvervoer/goederenvervoer",
                    "Voertuigen niet ouder dan 5 jaar",
                    "Volledig onderhoud volgens fabrieksschema",
                    "GPS-tracking in alle voertuigen",
                    "APK en verzekeringen up-to-date",
                    "Minimaal 25% emissievrije voertuigen",
                    "Chauffeurs met geldig rijbewijs en code 95",
                    "VOG verplicht voor alle chauffeurs",
                    "Training klantvriendelijkheid en sociale veiligheid",
                    "Real-time tracking beschikbaar voor opdrachtgever",
                    "Rapportage per rit (tijd, kilometers)",
                    "Vervanging bij storing binnen 30 minuten"
                ]
            },
            "groen": {
                "categorie": "Groen & Buitenruimte",
                "eisen": [
                    "VHG (Vakbekwaamheid Hoveniers) certificaat",
                    "Minimaal 3 jaar ervaring met vergelijkbare opdrachten",
                    "Milieuvriendelijk beheer volgens ecologische principes",
                    "Onderhoud volgens beheerplan en maaischema",
                    "Elektrische/emissievrije apparatuur waar mogelijk",
                    "Afvoer groenafval naar erkende verwerker",
                    "Rapportage na elke onderhoudsbeurt",
                    "Hovenier diploma of gelijkwaardig",
                    "Boomverzorgers met European Tree Worker certificaat",
                    "Persoonlijke beschermingsmiddelen verplicht",
                    "Eigen professionele apparatuur en gereedschap",
                    "Planten met plantpaspoort",
                    "FSC-gecertificeerde materialen voor inrichtingswerken",
                    "Geen chemische bestrijdingsmiddelen",
                    "Kennis van inheemse flora en fauna"
                ]
            }
        }
    
    def match_categorie(self, zoekterm):
        """Match zoekterm met beste categorie"""
        zoekterm_lower = zoekterm.lower()
        
        keywords_map = {
            "schapenbegrazing": ["schaap", "schapen", "begrazing", "grazen", "kudde"],
            "ict": ["ict", "software", "applicatie", "systeem", "digitaal", "computer", "cloud", "platform"],
            "schoonmaak": ["schoonmaak", "schoon", "reinig", "facilitair"],
            "bouw": ["bouw", "onderhoud", "renovatie", "constructie", "verbouw", "nieuwbouw"],
            "catering": ["catering", "horeca", "maaltijd", "eten", "keuken", "restaurant"],
            "vervoer": ["vervoer", "transport", "mobiliteit", "taxi", "bus", "voertuig"],
            "groen": ["groen", "tuin", "park", "bomen", "natuur", "landschap"]
        }
        
        # Exact match eerst
        if zoekterm_lower in keywords_map:
            return zoekterm_lower
        
        # Probeer keywords te matchen
        for categorie, keywords in keywords_map.items():
            for keyword in keywords:
                if keyword in zoekterm_lower:
                    return categorie
        
        return None
    
    def run_tenderned_scraper(self):
        """Slimme TenderNed Eisen Generator"""
        zoekterm = self.input_dialog(
            "Zoekterm",
            "Voer een zoekterm in (bijv. 'schapenbegrazing', 'ICT diensten', 'schoonmaak'):"
        )
        if not zoekterm:
            return
        
        # Probeer categorie te detecteren
        categorie = self.match_categorie(zoekterm)
        
        if categorie:
            # Toon direct de voorgestelde eisen
            self.toon_voorgestelde_eisen(zoekterm, categorie)
        else:
            # Laat gebruiker kiezen
            self.kies_categorie_handmatig(zoekterm)
    
    def kies_categorie_handmatig(self, zoekterm):
        """Laat gebruiker categorie kiezen"""
        keuze_window = ctk.CTkToplevel(self)
        keuze_window.title("🔍 Categorie Selecteren")
        keuze_window.geometry("600x500")
        keuze_window.grab_set()
        
        header = ctk.CTkLabel(
            keuze_window,
            text=f"Geen automatische match voor '{zoekterm}'",
            font=ctk.CTkFont(size=20, weight="bold")
        )
        header.pack(pady=20)
        
        info = ctk.CTkLabel(
            keuze_window,
            text="Selecteer de categorie die het beste past bij je aanbesteding:",
            font=ctk.CTkFont(size=12)
        )
        info.pack(pady=10)
        
        categorieën = ["schapenbegrazing", "ict", "schoonmaak", "bouw", "catering", "vervoer", "groen"]
        
        for cat in categorieën:
            btn = ctk.CTkButton(
                keuze_window,
                text=self.get_eisen_database()[cat]["categorie"],
                command=lambda c=cat: [keuze_window.destroy(), self.toon_voorgestelde_eisen(zoekterm, c)],
                width=400,
                height=40,
                font=ctk.CTkFont(size=13)
            )
            btn.pack(pady=5)
        
        # Optie: handmatig invoeren
        handmatig_btn = ctk.CTkButton(
            keuze_window,
            text="📝 Of voer handmatig eisen in",
            command=lambda: [keuze_window.destroy(), self.show_manual_eisen_input()],
            width=400,
            height=40,
            font=ctk.CTkFont(size=13),
            fg_color="gray"
        )
        handmatig_btn.pack(pady=15)
    
    def toon_voorgestelde_eisen(self, zoekterm, categorie):
        """Toon voorgestelde eisen voor de categorie"""
        database = self.get_eisen_database()
        categorie_data = database.get(categorie, {})
        
        result_window = ctk.CTkToplevel(self)
        result_window.title("📋 Voorgestelde Eisen")
        result_window.geometry("1000x750")
        
        # Header
        header = ctk.CTkLabel(
            result_window,
            text=f"Voorgestelde Eisen voor '{zoekterm}'",
            font=ctk.CTkFont(size=24, weight="bold")
        )
        header.pack(pady=20)
        
        cat_label = ctk.CTkLabel(
            result_window,
            text=f"Categorie: {categorie_data.get('categorie', 'Onbekend')}",
            font=ctk.CTkFont(size=14),
            text_color="gray"
        )
        cat_label.pack(pady=5)
        
        info = ctk.CTkLabel(
            result_window,
            text="✅ = Eis is geselecteerd voor export | Klik op een eis om te selecteren/deselecteren",
            font=ctk.CTkFont(size=11),
            text_color="gray"
        )
        info.pack(pady=10)
        
        # Scrollable frame met checkboxes
        scroll_frame = ctk.CTkScrollableFrame(result_window, width=950, height=500)
        scroll_frame.pack(pady=10, padx=20, fill="both", expand=True)
        
        eisen = categorie_data.get('eisen', [])
        checkboxes = []
        
        for i, eis in enumerate(eisen, 1):
            var = ctk.IntVar(value=1)  # Standaard geselecteerd
            
            eis_frame = ctk.CTkFrame(scroll_frame)
            eis_frame.pack(fill="x", pady=3, padx=10)
            
            cb = ctk.CTkCheckBox(
                eis_frame,
                text=f"{i}. {eis}",
                variable=var,
                font=ctk.CTkFont(size=12),
                wraplength=850
            )
            cb.pack(anchor="w", padx=10, pady=8)
            
            checkboxes.append((eis, var))
        
        # Info over bron
        bron_frame = ctk.CTkFrame(result_window)
        bron_frame.pack(pady=10, fill="x", padx=20)
        
        bron_label = ctk.CTkLabel(
            bron_frame,
            text="ℹ️ Deze eisen zijn verzameld uit veel voorkomende aanbestedingen in deze sector.\n"
                 "Pas ze aan naar de specifieke situatie van je aanbesteding.",
            font=ctk.CTkFont(size=10),
            text_color="orange"
        )
        bron_label.pack(pady=10)
        
        # Buttons
        button_frame = ctk.CTkFrame(result_window, fg_color="transparent")
        button_frame.pack(pady=10)
        
        def exporteer():
            geselecteerde = [eis for eis, var in checkboxes if var.get() == 1]
            
            if not geselecteerde:
                messagebox.showwarning("Geen selectie", "Selecteer minimaal 1 eis!")
                return
            
            # Exporteer naar Word
            try:
                doc = Document()
                doc.add_heading(f'Programma van Eisen - {zoekterm}', 0)
                doc.add_paragraph(f'Categorie: {categorie_data.get("categorie", "Onbekend")}')
                doc.add_paragraph(f'Gegenereerd op: {datetime.now().strftime("%d-%m-%Y om %H:%M")}')
                doc.add_paragraph(f'Aantal eisen: {len(geselecteerde)}')
                doc.add_paragraph('')
                
                doc.add_heading('Eisen', 1)
                
                for i, eis in enumerate(geselecteerde, 1):
                    doc.add_paragraph(f'{i}. {eis}', style='List Number')
                
                doc.add_paragraph('')
                doc.add_heading('Toelichting', 1)
                doc.add_paragraph(
                    'Deze eisen zijn gegenereerd op basis van veel voorkomende eisen in vergelijkbare '
                    'aanbestedingen. Controleer en pas de eisen aan naar de specifieke situatie van '
                    'uw aanbesteding. Voeg indien nodig aanvullende eisen toe.'
                )
                
                save_path = filedialog.asksaveasfilename(
                    defaultextension=".docx",
                    filetypes=[("Word document", "*.docx")],
                    initialfile=f"PvE_{zoekterm.replace(' ', '_')}.docx"
                )
                
                if save_path:
                    doc.save(save_path)
                    messagebox.showinfo(
                        "Succes! ✅",
                        f"Programma van Eisen geëxporteerd!\n\n"
                        f"Aantal eisen: {len(geselecteerde)}\n"
                        f"Opgeslagen als:\n{save_path}"
                    )
                    result_window.destroy()
            
            except Exception as e:
                messagebox.showerror("Fout", f"Fout bij exporteren:\n{str(e)}")
        
        export_btn = ctk.CTkButton(
            button_frame,
            text="💾 Exporteer naar Word",
            command=exporteer,
            width=200,
            height=45,
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color="#2CC985",
            hover_color="#25A370"
        )
        export_btn.pack(side="left", padx=5)
        
        handmatig_btn = ctk.CTkButton(
            button_frame,
            text="📝 Handmatige Analyse",
            command=lambda: [result_window.destroy(), self.show_manual_eisen_input()],
            width=200,
            height=45,
            font=ctk.CTkFont(size=13)
        )
        handmatig_btn.pack(side="left", padx=5)
        
        cancel_btn = ctk.CTkButton(
            button_frame,
            text="❌ Sluiten",
            command=result_window.destroy,
            width=150,
            height=45
        )
        cancel_btn.pack(side="left", padx=5)
    
    # ==================== TOOL 5: PRIJZENBLAD GENERATOR ====================
    def run_prijzenblad_generator(self):
        """Prijzenblad Generator - lees leidraad en genereer prijzenblad"""
        
        filetypes = [
            ("Alle ondersteunde bestanden", "*.pdf *.docx *.xlsx"),
            ("PDF bestanden", "*.pdf"),
            ("Word bestanden", "*.docx"),
            ("Excel bestanden", "*.xlsx")
        ]
        
        bestand = filedialog.askopenfilename(
            title="Selecteer leidraad/aanbestedingsdocument",
            filetypes=filetypes
        )
        
        if not bestand:
            messagebox.showinfo("Geannuleerd", "Geen bestand geselecteerd.")
            return
        
        # Verwerk document
        self.analyseer_leidraad(bestand)
    
    def detecteer_kostenposten(self, tekst):
        """Detecteer kostenposten uit tekst"""
        kostenposten_database = {
            "Personeel": {
                "keywords": ["fte", "uur", "maand", "jaar", "medewerker", "personeel", "man", "mensen", 
                           "arbeid", "loon", "salaris", "werknemer", "team", "projectleider", "consultant"],
                "eenheid": "uur",
                "posten": []
            },
            "Materiaal": {
                "keywords": ["materiaal", "middel", "product", "artikel", "goed", "grondstof",
                           "chemisch", "schoonmaak", "reinig", "verfmateriaal"],
                "eenheid": "stuk",
                "posten": []
            },
            "Apparatuur": {
                "keywords": ["apparaat", "machine", "toestel", "voertuig", "gereedschap", "materieel",
                           "installatie", "systeem", "equipment"],
                "eenheid": "stuk",
                "posten": []
            },
            "Transport": {
                "keywords": ["transport", "vervoer", "logistiek", "levering", "afvoer", "ophalen",
                           "km", "kilometer", "benzine", "diesel", "brandstof"],
                "eenheid": "km",
                "posten": []
            },
            "Uitvoering": {
                "keywords": ["uitvoer", "werk", "dienst", "activiteit", "taak", "handeling",
                           "onderhoud", "reiniging", "beveiliging", "controle", "inspectie"],
                "eenheid": "uur",
                "posten": []
            },
            "Overhead": {
                "keywords": ["overhead", "algemeen", "bedrijfskosten", "verzekering", "administratie",
                           "management", "kantoor", "facilitair"],
                "eenheid": "%",
                "posten": []
            },
            "Licenties & Abonnementen": {
                "keywords": ["licentie", "abonnement", "software", "platform", "systeem", "toegang",
                           "service", "support", "hosting", "cloud"],
                "eenheid": "maand",
                "posten": []
            }
        }
        
        # Zoek naar werkzaamheden/taken in de tekst
        regels = tekst.split('\n')
        
        # Patronen voor genummerde items
        item_patterns = [
            r'^\d+[\.\)]\s+(.+)',  # 1. Item of 1) Item
            r'^[a-z][\.\)]\s+(.+)',  # a. Item of a) Item
            r'^[\-\•\*]\s+(.+)',  # - Item, • Item, * Item
        ]
        
        gevonden_items = []
        
        for regel in regels:
            regel_clean = regel.strip()
            if len(regel_clean) < 10 or len(regel_clean) > 200:
                continue
            
            # Check of het een item is
            is_item = False
            for pattern in item_patterns:
                match = re.match(pattern, regel_clean)
                if match:
                    gevonden_items.append(match.group(1))
                    is_item = True
                    break
            
            # Als het geen genummerd item is, check op keywords
            if not is_item:
                regel_lower = regel_clean.lower()
                for categorie, data in kostenposten_database.items():
                    if any(keyword in regel_lower for keyword in data["keywords"]):
                        gevonden_items.append(regel_clean)
                        break
        
        # Categoriseer items
        for item in gevonden_items:
            item_lower = item.lower()
            best_match = None
            max_keywords = 0
            
            for categorie, data in kostenposten_database.items():
                keyword_count = sum(1 for keyword in data["keywords"] if keyword in item_lower)
                if keyword_count > max_keywords:
                    max_keywords = keyword_count
                    best_match = categorie
            
            if best_match and max_keywords > 0:
                kostenposten_database[best_match]["posten"].append(item[:100])
        
        # Genereer extra standaard posten per categorie als er te weinig gevonden zijn
        standaard_posten = {
            "Personeel": ["Projectleider", "Uitvoerend personeel", "Toezicht/supervisie"],
            "Materiaal": ["Verbruiksmaterialen", "Grondstoffen"],
            "Apparatuur": ["Inzet machines/gereedschap", "Huur apparatuur"],
            "Transport": ["Transportkosten", "Reiskosten"],
            "Uitvoering": ["Voorbereiding", "Uitvoering werkzaamheden", "Nazorg/oplevering"],
            "Overhead": ["Algemene bedrijfskosten"],
            "Licenties & Abonnementen": []
        }
        
        for categorie, data in kostenposten_database.items():
            if len(data["posten"]) < 2 and categorie in standaard_posten:
                data["posten"].extend(standaard_posten[categorie])
        
        return kostenposten_database
    
    def analyseer_leidraad(self, bestand):
        """Analyseer leidraad en genereer prijzenblad"""
        progress_window = ctk.CTkToplevel(self)
        progress_window.title("💰 Prijzenblad Genereren")
        progress_window.geometry("700x400")
        progress_window.grab_set()
        
        header = ctk.CTkLabel(
            progress_window,
            text="Leidraad aan het analyseren...",
            font=ctk.CTkFont(size=20, weight="bold")
        )
        header.pack(pady=20)
        
        progress_text = ctk.CTkTextbox(progress_window, width=650, height=250)
        progress_text.pack(pady=10, padx=20)
        
        def log(message):
            progress_text.insert("end", f"{message}\n")
            progress_text.see("end")
            progress_window.update()
        
        bestandsnaam = os.path.basename(bestand)
        extensie = os.path.splitext(bestand)[1].lower()
        
        log(f"📄 Bestand: {bestandsnaam}")
        log(f"🔍 Analyseren...\n")
        
        try:
            # Lees bestand
            if extensie == '.pdf':
                tekst = self.lees_pdf(bestand)
                log(f"✓ PDF gelezen ({len(tekst)} karakters)")
            elif extensie == '.docx':
                tekst = self.lees_word(bestand)
                log(f"✓ Word gelezen ({len(tekst)} karakters)")
            elif extensie == '.xlsx':
                tekst = self.lees_excel(bestand)
                log(f"✓ Excel gelezen ({len(tekst)} karakters)")
            else:
                messagebox.showerror("Fout", "Onbekend bestandstype!")
                progress_window.destroy()
                return
            
            log(f"🔎 Kostenposten detecteren...")
            
            # Detecteer kostenposten
            kostenposten = self.detecteer_kostenposten(tekst)
            
            # Tel totaal aantal posten
            totaal_posten = sum(len(cat["posten"]) for cat in kostenposten.values() if cat["posten"])
            
            log(f"✓ {totaal_posten} kostenposten gedetecteerd")
            log(f"\n📊 Verdeling:")
            
            for categorie, data in kostenposten.items():
                if data["posten"]:
                    log(f"  • {categorie}: {len(data['posten'])} posten")
            
            log(f"\n✅ Analyse compleet!")
            log(f"📝 Prijzenblad wordt gegenereerd...")
            
            # Genereer Excel
            self.genereer_prijzenblad_excel(kostenposten, bestandsnaam)
            
            progress_window.destroy()
            
        except Exception as e:
            log(f"\n❌ Fout: {str(e)}")
            messagebox.showerror("Fout", f"Er is een fout opgetreden:\n{str(e)}")
    
    def genereer_prijzenblad_excel(self, kostenposten, bron_bestandsnaam):
        """Genereer Excel prijzenblad"""
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Prijzenblad"
            
            # Header styling
            header_font = openpyxl.styles.Font(bold=True, size=12, color="FFFFFF")
            header_fill = openpyxl.styles.PatternFill(start_color="1F538D", end_color="1F538D", fill_type="solid")
            header_alignment = openpyxl.styles.Alignment(horizontal="center", vertical="center")
            
            # Titel
            ws.merge_cells('A1:H1')
            titel_cell = ws['A1']
            titel_cell.value = "PRIJZENBLAD AANBESTEDING"
            titel_cell.font = openpyxl.styles.Font(bold=True, size=16)
            titel_cell.alignment = openpyxl.styles.Alignment(horizontal="center")
            
            # Metadata
            ws['A2'] = "Gegenereerd op:"
            ws['B2'] = datetime.now().strftime('%d-%m-%Y om %H:%M')
            ws['A3'] = "Bron:"
            ws['B3'] = bron_bestandsnaam
            
            # Headers
            row = 5
            headers = ['Nr.', 'Categorie', 'Kostenpost', 'Omschrijving', 'Eenheid', 'Aantal', 'Prijs per eenheid', 'Subtotaal']
            
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=row, column=col)
                cell.value = header
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_alignment
            
            # Data
            row += 1
            post_nr = 1
            
            for categorie, data in kostenposten.items():
                if not data["posten"]:
                    continue
                
                # Categorie header row
                ws.merge_cells(f'A{row}:H{row}')
                cat_cell = ws.cell(row=row, column=1)
                cat_cell.value = f"▼ {categorie}"
                cat_cell.font = openpyxl.styles.Font(bold=True, size=11)
                cat_cell.fill = openpyxl.styles.PatternFill(start_color="E8F4F8", end_color="E8F4F8", fill_type="solid")
                row += 1
                
                # Posten
                for post in data["posten"]:
                    ws.cell(row=row, column=1).value = post_nr
                    ws.cell(row=row, column=2).value = categorie
                    ws.cell(row=row, column=3).value = post
                    ws.cell(row=row, column=4).value = ""  # Omschrijving (in te vullen)
                    ws.cell(row=row, column=5).value = data["eenheid"]
                    ws.cell(row=row, column=6).value = 1  # Standaard aantal
                    ws.cell(row=row, column=7).value = 0  # Prijs (in te vullen)
                    
                    # Formule voor subtotaal
                    ws.cell(row=row, column=8).value = f"=F{row}*G{row}"
                    ws.cell(row=row, column=8).number_format = '€#,##0.00'
                    
                    post_nr += 1
                    row += 1
                
                row += 1  # Extra ruimte tussen categorieën
            
            # Totaal row
            totaal_row = row + 1
            ws.merge_cells(f'A{totaal_row}:G{totaal_row}')
            totaal_cell = ws.cell(row=totaal_row, column=1)
            totaal_cell.value = "TOTAAL (excl. BTW)"
            totaal_cell.font = openpyxl.styles.Font(bold=True, size=12)
            totaal_cell.alignment = openpyxl.styles.Alignment(horizontal="right")
            
            # Totaal formule
            totaal_formule = ws.cell(row=totaal_row, column=8)
            totaal_formule.value = f"=SUM(H6:H{row-1})"
            totaal_formule.font = openpyxl.styles.Font(bold=True, size=12)
            totaal_formule.number_format = '€#,##0.00'
            totaal_formule.fill = openpyxl.styles.PatternFill(start_color="FFD93D", end_color="FFD93D", fill_type="solid")
            
            # BTW row
            btw_row = totaal_row + 1
            ws.merge_cells(f'A{btw_row}:G{btw_row}')
            btw_cell = ws.cell(row=btw_row, column=1)
            btw_cell.value = "BTW (21%)"
            btw_cell.alignment = openpyxl.styles.Alignment(horizontal="right")
            
            btw_formule = ws.cell(row=btw_row, column=8)
            btw_formule.value = f"=H{totaal_row}*0.21"
            btw_formule.number_format = '€#,##0.00'
            
            # Totaal incl BTW
            totaal_incl_row = btw_row + 1
            ws.merge_cells(f'A{totaal_incl_row}:G{totaal_incl_row}')
            totaal_incl_cell = ws.cell(row=totaal_incl_row, column=1)
            totaal_incl_cell.value = "TOTAAL (incl. BTW)"
            totaal_incl_cell.font = openpyxl.styles.Font(bold=True, size=12)
            totaal_incl_cell.alignment = openpyxl.styles.Alignment(horizontal="right")
            
            totaal_incl_formule = ws.cell(row=totaal_incl_row, column=8)
            totaal_incl_formule.value = f"=H{totaal_row}+H{btw_row}"
            totaal_incl_formule.font = openpyxl.styles.Font(bold=True, size=12)
            totaal_incl_formule.number_format = '€#,##0.00'
            totaal_incl_formule.fill = openpyxl.styles.PatternFill(start_color="2CC985", end_color="2CC985", fill_type="solid")
            
            # Column widths
            ws.column_dimensions['A'].width = 6
            ws.column_dimensions['B'].width = 20
            ws.column_dimensions['C'].width = 35
            ws.column_dimensions['D'].width = 40
            ws.column_dimensions['E'].width = 12
            ws.column_dimensions['F'].width = 10
            ws.column_dimensions['G'].width = 18
            ws.column_dimensions['H'].width = 18
            
            # Borders voor alle cellen
            thin_border = openpyxl.styles.Border(
                left=openpyxl.styles.Side(style='thin'),
                right=openpyxl.styles.Side(style='thin'),
                top=openpyxl.styles.Side(style='thin'),
                bottom=openpyxl.styles.Side(style='thin')
            )
            
            for row_cells in ws.iter_rows(min_row=5, max_row=totaal_incl_row, min_col=1, max_col=8):
                for cell in row_cells:
                    cell.border = thin_border
            
            # Opslaan
            save_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx")],
                initialfile="Prijzenblad.xlsx"
            )
            
            if save_path:
                wb.save(save_path)
                messagebox.showinfo(
                    "Succes! ✅",
                    f"Prijzenblad succesvol gegenereerd!\n\n"
                    f"Aantal kostenposten: {post_nr - 1}\n"
                    f"Categorieën: {len([c for c, d in kostenposten.items() if d['posten']])}\n\n"
                    f"Opgeslagen als:\n{save_path}\n\n"
                    f"💡 Vul de prijzen en aantallen in om het totaal te berekenen!"
                )
        
        except Exception as e:
            messagebox.showerror("Fout", f"Fout bij genereren Excel:\n{str(e)}")
    
    # ==================== TOOL 6: DASHBOARD ====================
    def get_storage_file(self):
        """Krijg storage path"""
        script_dir = os.path.dirname(os.path.abspath(__file__)) if '__file__' in globals() else os.getcwd()
        return os.path.join(script_dir, 'aanbestedingen_data.json')
    
    def load_aanbestedingen(self):
        """Laad data"""
        storage_file = self.get_storage_file()
        if os.path.exists(storage_file):
            try:
                with open(storage_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                return []
        return []
    
    def save_aanbestedingen(self, data):
        """Sla data op"""
        storage_file = self.get_storage_file()
        with open(storage_file, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    
    def parse_datum_flexibel(self, datum_str):
        """Parse datum flexibel"""
        if not datum_str or datum_str.strip() == "":
            return None
        
        datum_str = datum_str.strip()
        
        week_match = re.search(r'[Ww]eek\s+(\d+)\s+(\d{4})', datum_str)
        if week_match:
            week_nr = int(week_match.group(1))
            jaar = int(week_match.group(2))
            first_day = datetime.strptime(f'{jaar}-W{week_nr:02d}-1', '%Y-W%W-%w')
            return first_day
        
        datum_str = re.sub(r'vóór.*', '', datum_str)
        
        try:
            nl_maanden = {
                'januari': 'january', 'februari': 'february', 'maart': 'march',
                'april': 'april', 'mei': 'may', 'juni': 'june',
                'juli': 'july', 'augustus': 'august', 'september': 'september',
                'oktober': 'october', 'november': 'november', 'december': 'december'
            }
            
            for nl, en in nl_maanden.items():
                datum_str = datum_str.replace(nl, en)
            
            dagen = ['maandag', 'dinsdag', 'woensdag', 'donderdag', 'vrijdag', 'zaterdag', 'zondag']
            for dag in dagen:
                datum_str = datum_str.replace(dag, '').strip()
            
            parsed_date = date_parser.parse(datum_str, dayfirst=True, fuzzy=True)
            return parsed_date
        except:
            return None
    
    def run_dashboard(self):
        """Open dashboard"""
        dashboard = ctk.CTkToplevel(self)
        dashboard.title("📅 Aanbesteding Dashboard")
        dashboard.geometry("1200x800")
        
        header_frame = ctk.CTkFrame(dashboard, fg_color="#1f538d", height=80)
        header_frame.pack(fill="x")
        header_frame.pack_propagate(False)
        
        header = ctk.CTkLabel(
            header_frame,
            text="📅 Aanbesteding Dashboard",
            font=ctk.CTkFont(size=28, weight="bold"),
            text_color="white"
        )
        header.pack(pady=20)
        
        content_frame = ctk.CTkFrame(dashboard, fg_color="transparent")
        content_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        left_frame = ctk.CTkFrame(content_frame)
        left_frame.pack(side="left", fill="both", expand=True, padx=(0, 10))
        
        events_header = ctk.CTkLabel(
            left_frame,
            text="🔔 Komende Belangrijke Momenten",
            font=ctk.CTkFont(size=20, weight="bold")
        )
        events_header.pack(pady=15)
        
        events_scroll = ctk.CTkScrollableFrame(left_frame, height=600)
        events_scroll.pack(fill="both", expand=True, padx=10, pady=10)
        
        right_frame = ctk.CTkFrame(content_frame, width=300)
        right_frame.pack(side="right", fill="y")
        right_frame.pack_propagate(False)
        
        actions_header = ctk.CTkLabel(
            right_frame,
            text="⚡ Acties",
            font=ctk.CTkFont(size=18, weight="bold")
        )
        actions_header.pack(pady=15)
        
        nieuwe_btn = ctk.CTkButton(
            right_frame,
            text="➕ Nieuwe Aanbesteding",
            command=lambda: self.nieuwe_aanbesteding(dashboard, events_scroll),
            height=50,
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color="#2CC985",
            hover_color="#25A370"
        )
        nieuwe_btn.pack(pady=10, padx=20, fill="x")
        
        overzicht_btn = ctk.CTkButton(
            right_frame,
            text="📋 Alle Aanbestedingen",
            command=lambda: self.toon_alle_aanbestedingen(dashboard),
            height=45
        )
        overzicht_btn.pack(pady=5, padx=20, fill="x")
        
        ververs_btn = ctk.CTkButton(
            right_frame,
            text="🔄 Ververs Dashboard",
            command=lambda: self.ververs_dashboard(events_scroll),
            height=45
        )
        ververs_btn.pack(pady=5, padx=20, fill="x")
        
        self.ververs_dashboard(events_scroll)
    
    def ververs_dashboard(self, events_scroll):
        """Ververs dashboard"""
        for widget in events_scroll.winfo_children():
            widget.destroy()
        
        aanbestedingen = self.load_aanbestedingen()
        
        if not aanbestedingen:
            no_data = ctk.CTkLabel(
                events_scroll,
                text="Geen aanbestedingen gevonden.\nKlik op '➕ Nieuwe Aanbesteding'!",
                font=ctk.CTkFont(size=14),
                text_color="gray"
            )
            no_data.pack(pady=50)
            return
        
        alle_events = []
        for aanbesteding in aanbestedingen:
            naam = aanbesteding.get('naam', 'Onbekend')
            for event in aanbesteding.get('events', []):
                event_naam = event.get('naam', '')
                datum_str = event.get('datum', '')
                datum_obj = self.parse_datum_flexibel(datum_str)
                
                if datum_obj:
                    alle_events.append({
                        'aanbesteding': naam,
                        'event': event_naam,
                        'datum': datum_obj,
                        'datum_str': datum_str
                    })
        
        alle_events.sort(key=lambda x: x['datum'])
        
        vandaag = datetime.now()
        zeven_dagen_geleden = vandaag - timedelta(days=7)
        relevante_events = [e for e in alle_events if e['datum'] >= zeven_dagen_geleden]
        
        if not relevante_events:
            no_events = ctk.CTkLabel(
                events_scroll,
                text="Geen aankomende events!",
                font=ctk.CTkFont(size=14),
                text_color="gray"
            )
            no_events.pack(pady=50)
        else:
            huidige_datum = None
            for event in relevante_events[:50]:
                event_datum = event['datum'].date()
                
                if huidige_datum != event_datum:
                    huidige_datum = event_datum
                    
                    dagen_verschil = (event_datum - vandaag.date()).days
                    
                    if dagen_verschil < 0:
                        dag_label = f"🔴 {dagen_verschil * -1} dagen geleden"
                        kleur = "#ff6b6b"
                    elif dagen_verschil == 0:
                        dag_label = "🟢 VANDAAG"
                        kleur = "#2CC985"
                    elif dagen_verschil == 1:
                        dag_label = "🟡 MORGEN"
                        kleur = "#ffd93d"
                    elif dagen_verschil <= 7:
                        dag_label = f"🟠 Over {dagen_verschil} dagen"
                        kleur = "#ff9f1c"
                    else:
                        dag_label = f"⚪ Over {dagen_verschil} dagen"
                        kleur = "#6c757d"
                    
                    datum_frame = ctk.CTkFrame(events_scroll, fg_color=kleur, height=40)
                    datum_frame.pack(fill="x", pady=(15, 5), padx=5)
                    
                    datum_text = f"{dag_label} • {event_datum.strftime('%A %d %B %Y')}"
                    datum_label = ctk.CTkLabel(
                        datum_frame,
                        text=datum_text,
                        font=ctk.CTkFont(size=14, weight="bold"),
                        text_color="white"
                    )
                    datum_label.pack(pady=8)
                
                event_frame = ctk.CTkFrame(events_scroll)
                event_frame.pack(fill="x", pady=3, padx=15)
                
                event_label = ctk.CTkLabel(
                    event_frame,
                    text=f"📌 {event['event']}",
                    font=ctk.CTkFont(size=13, weight="bold"),
                    anchor="w"
                )
                event_label.pack(anchor="w", padx=15, pady=(8, 2))
                
                aanbesteding_label = ctk.CTkLabel(
                    event_frame,
                    text=f"   └─ {event['aanbesteding']}",
                    font=ctk.CTkFont(size=11),
                    anchor="w",
                    text_color="gray"
                )
                aanbesteding_label.pack(anchor="w", padx=15, pady=(0, 8))
    
    def nieuwe_aanbesteding(self, parent, events_scroll):
        """Nieuwe aanbesteding"""
        add_window = ctk.CTkToplevel(parent)
        add_window.title("➕ Nieuwe Aanbesteding")
        add_window.geometry("700x600")
        add_window.grab_set()
        
        header = ctk.CTkLabel(
            add_window,
            text="Nieuwe Aanbesteding Toevoegen",
            font=ctk.CTkFont(size=22, weight="bold")
        )
        header.pack(pady=20)
        
        naam_label = ctk.CTkLabel(add_window, text="Naam aanbesteding:")
        naam_label.pack(pady=(10, 5))
        
        naam_entry = ctk.CTkEntry(add_window, width=500, height=35)
        naam_entry.pack(pady=5)
        
        events_label = ctk.CTkLabel(
            add_window,
            text="Planning (elke regel: Gebeurtenis | Datum):"
        )
        events_label.pack(pady=(15, 5))
        
        events_textbox = ctk.CTkTextbox(add_window, width=600, height=300)
        events_textbox.pack(pady=10)
        
        placeholder = """Aankondiging | 7 oktober 2025
Schouw | 20 oktober 2025
Uiterste termijn indienen Inschrijving | 4 december 2025
Voornemen tot gunning | Week 7 2026
Definitieve gunning | Week 11 2026"""
        
        events_textbox.insert("1.0", placeholder)
        
        def opslaan():
            naam = naam_entry.get().strip()
            if not naam:
                messagebox.showwarning("Naam vereist", "Voer een naam in!")
                return
            
            events_tekst = events_textbox.get("1.0", "end-1c")
            regels = [r.strip() for r in events_tekst.split('\n') if '|' in r]
            
            if not regels:
                messagebox.showwarning("Events vereist", "Voer minimaal 1 event in!")
                return
            
            events = []
            for regel in regels:
                parts = regel.split('|')
                if len(parts) >= 2:
                    events.append({
                        'naam': parts[0].strip(),
                        'datum': parts[1].strip()
                    })
            
            aanbestedingen = self.load_aanbestedingen()
            aanbestedingen.append({
                'naam': naam,
                'events': events,
                'toegevoegd': datetime.now().strftime('%Y-%m-%d %H:%M')
            })
            
            self.save_aanbestedingen(aanbestedingen)
            
            messagebox.showinfo("Succes! ✅", f"Aanbesteding '{naam}' toegevoegd!")
            add_window.destroy()
            self.ververs_dashboard(events_scroll)
        
        button_frame = ctk.CTkFrame(add_window, fg_color="transparent")
        button_frame.pack(pady=20)
        
        opslaan_btn = ctk.CTkButton(
            button_frame,
            text="💾 Opslaan",
            command=opslaan,
            width=150,
            height=40,
            fg_color="#2CC985",
            hover_color="#25A370"
        )
        opslaan_btn.pack(side="left", padx=5)
        
        cancel_btn = ctk.CTkButton(
            button_frame,
            text="❌ Annuleren",
            command=add_window.destroy,
            width=150,
            height=40
        )
        cancel_btn.pack(side="left", padx=5)
    
    def toon_alle_aanbestedingen(self, parent):
        """Toon alle aanbestedingen"""
        overzicht = ctk.CTkToplevel(parent)
        overzicht.title("📋 Alle Aanbestedingen")
        overzicht.geometry("900x700")
        
        header = ctk.CTkLabel(
            overzicht,
            text="Alle Aanbestedingen",
            font=ctk.CTkFont(size=24, weight="bold")
        )
        header.pack(pady=20)
        
        scroll_frame = ctk.CTkScrollableFrame(overzicht, width=850, height=550)
        scroll_frame.pack(pady=10, padx=20, fill="both", expand=True)
        
        aanbestedingen = self.load_aanbestedingen()
        
        if not aanbestedingen:
            no_data = ctk.CTkLabel(
                scroll_frame,
                text="Geen aanbestedingen gevonden."
            )
            no_data.pack(pady=50)
        else:
            for i, aanbesteding in enumerate(aanbestedingen, 1):
                a_frame = ctk.CTkFrame(scroll_frame)
                a_frame.pack(fill="x", pady=10, padx=10)
                
                titel = ctk.CTkLabel(
                    a_frame,
                    text=f"{i}. {aanbesteding['naam']}",
                    font=ctk.CTkFont(size=16, weight="bold"),
                    anchor="w"
                )
                titel.pack(anchor="w", padx=15, pady=(10, 5))
                
                events_count = ctk.CTkLabel(
                    a_frame,
                    text=f"   📅 {len(aanbesteding.get('events', []))} events",
                    anchor="w",
                    text_color="gray"
                )
                events_count.pack(anchor="w", padx=15, pady=2)
                
                # Buttons frame
                btn_frame = ctk.CTkFrame(a_frame, fg_color="transparent")
                btn_frame.pack(anchor="w", padx=15, pady=(5, 10))
                
                # Bewerk button
                bewerk_btn = ctk.CTkButton(
                    btn_frame,
                    text="✏️ Bewerk",
                    command=lambda idx=i-1: self.bewerk_aanbesteding(idx, overzicht),
                    width=100,
                    height=30,
                    font=ctk.CTkFont(size=11),
                    fg_color="#4CAF50",
                    hover_color="#45a049"
                )
                bewerk_btn.pack(side="left", padx=5)
                
                # Verwijder button
                verwijder_btn = ctk.CTkButton(
                    btn_frame,
                    text="🗑️ Verwijder",
                    command=lambda idx=i-1: self.verwijder_aanbesteding(idx, overzicht),
                    width=100,
                    height=30,
                    font=ctk.CTkFont(size=11),
                    fg_color="#ff6b6b",
                    hover_color="#ff5252"
                )
                verwijder_btn.pack(side="left", padx=5)
        
        # Sluit button onderaan
        sluit_btn = ctk.CTkButton(
            overzicht,
            text="Sluiten",
            command=overzicht.destroy,
            width=150,
            height=40
        )
        sluit_btn.pack(pady=10)
    
    def verwijder_aanbesteding(self, index, parent):
        """Verwijder een aanbesteding"""
        result = messagebox.askyesno(
            "Bevestigen",
            "Weet je zeker dat je deze aanbesteding wilt verwijderen?"
        )
        
        if result:
            aanbestedingen = self.load_aanbestedingen()
            if 0 <= index < len(aanbestedingen):
                verwijderd = aanbestedingen.pop(index)
                self.save_aanbestedingen(aanbestedingen)
                messagebox.showinfo("Verwijderd", f"Aanbesteding '{verwijderd['naam']}' is verwijderd.")
                parent.destroy()
                # Heropen het overzicht
                self.toon_alle_aanbestedingen(parent.master)
    
    def bewerk_aanbesteding(self, index, parent_window):
        """Bewerk een bestaande aanbesteding"""
        aanbestedingen = self.load_aanbestedingen()
        
        if not (0 <= index < len(aanbestedingen)):
            messagebox.showerror("Fout", "Ongeldige aanbesteding!")
            return
        
        aanbesteding = aanbestedingen[index]
        
        # Edit window
        edit_window = ctk.CTkToplevel(parent_window)
        edit_window.title("✏️ Aanbesteding Bewerken")
        edit_window.geometry("700x600")
        edit_window.grab_set()
        
        header = ctk.CTkLabel(
            edit_window,
            text="Aanbesteding Bewerken",
            font=ctk.CTkFont(size=22, weight="bold")
        )
        header.pack(pady=20)
        
        # Naam
        naam_label = ctk.CTkLabel(edit_window, text="Naam aanbesteding:")
        naam_label.pack(pady=(10, 5))
        
        naam_entry = ctk.CTkEntry(edit_window, width=500, height=35)
        naam_entry.insert(0, aanbesteding.get('naam', ''))
        naam_entry.pack(pady=5)
        
        # Events
        events_label = ctk.CTkLabel(
            edit_window,
            text="Planning (elke regel: Gebeurtenis | Datum):"
        )
        events_label.pack(pady=(15, 5))
        
        events_textbox = ctk.CTkTextbox(edit_window, width=600, height=300)
        events_textbox.pack(pady=10)
        
        # Vul huidige events in
        events_text = ""
        for event in aanbesteding.get('events', []):
            events_text += f"{event.get('naam', '')} | {event.get('datum', '')}\n"
        
        events_textbox.insert("1.0", events_text)
        
        def opslaan_wijzigingen():
            naam = naam_entry.get().strip()
            if not naam:
                messagebox.showwarning("Naam vereist", "Voer een naam in!")
                return
            
            events_tekst = events_textbox.get("1.0", "end-1c")
            regels = [r.strip() for r in events_tekst.split('\n') if '|' in r]
            
            if not regels:
                messagebox.showwarning("Events vereist", "Voer minimaal 1 event in!")
                return
            
            events = []
            for regel in regels:
                parts = regel.split('|')
                if len(parts) >= 2:
                    events.append({
                        'naam': parts[0].strip(),
                        'datum': parts[1].strip()
                    })
            
            # Update aanbesteding
            aanbestedingen[index] = {
                'naam': naam,
                'events': events,
                'toegevoegd': aanbesteding.get('toegevoegd', datetime.now().strftime('%Y-%m-%d %H:%M')),
                'gewijzigd': datetime.now().strftime('%Y-%m-%d %H:%M')
            }
            
            self.save_aanbestedingen(aanbestedingen)
            
            messagebox.showinfo("Succes! ✅", f"Aanbesteding '{naam}' bijgewerkt!")
            edit_window.destroy()
            parent_window.destroy()
            # Heropen overzicht
            self.toon_alle_aanbestedingen(parent_window.master)
        
        button_frame = ctk.CTkFrame(edit_window, fg_color="transparent")
        button_frame.pack(pady=20)
        
        opslaan_btn = ctk.CTkButton(
            button_frame,
            text="💾 Opslaan",
            command=opslaan_wijzigingen,
            width=150,
            height=40,
            fg_color="#2CC985",
            hover_color="#25A370"
        )
        opslaan_btn.pack(side="left", padx=5)
        
        cancel_btn = ctk.CTkButton(
            button_frame,
            text="❌ Annuleren",
            command=edit_window.destroy,
            width=150,
            height=40
        )
        cancel_btn.pack(side="left", padx=5)
    
    # ==================== HELPER FUNCTIES ====================
    def input_dialog(self, title, prompt):
        """Custom input dialog"""
        dialog = ctk.CTkInputDialog(text=prompt, title=title)
        return dialog.get_input()
    
    def choice_dialog(self, title, prompt, choices):
        """Custom choice dialog"""
        dialog = ctk.CTkToplevel(self)
        dialog.title(title)
        dialog.geometry("400x300")
        dialog.grab_set()
        
        result = [None]
        
        label = ctk.CTkLabel(dialog, text=prompt, font=ctk.CTkFont(size=14))
        label.pack(pady=20)
        
        def on_select(choice):
            result[0] = choice
            dialog.destroy()
        
        for choice in choices:
            btn = ctk.CTkButton(
                dialog,
                text=choice,
                command=lambda c=choice: on_select(c),
                width=300
            )
            btn.pack(pady=5)
        
        self.wait_window(dialog)
        return result[0]


if __name__ == "__main__":
    app = AanbestedingToolkit()
    app.mainloop()