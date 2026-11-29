import os, sys, tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import load_workbook

APP_TITLE = "GALVA MANAGER"
BASE_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(sys.argv[0])))
DATA_DIR = os.path.join(BASE_DIR, "data")

SECTIONS = {
    "Dashboard": ["Vue générale des fichiers et modules"],
    "Présentation de l'usine": ["tableau de bord de projet.xlsx :: presentation", "tableau de bord de projet.xlsx :: donnes general", "tableau de bord de projet.xlsx :: pfd"],
    "Gestion de projet / Contrats": ["tableau de bord de projet.xlsx :: Capex", "tableau de bord de projet.xlsx :: SUIVI BL", "tableau de bord de projet.xlsx :: diagramme de GANT", "tableau de bord de projet.xlsx :: etat des contract + comnd", "resume_contrat_sirio_fr.xlsx :: Résumé contrat"],
    "Production & Process": ["tableau de bord process.xlsx :: composition chem", "tableau de bord process.xlsx :: suivi bain galva ", "tableau de bord process.xlsx :: suivi pret"],
    "Expertise & Paramètres techniques": ["tableau de bord process.xlsx :: norme pret", "tableau de bord process.xlsx :: dosage tp", "tableau de bord process.xlsx :: besoin consomation"],
    "Laboratoire": ["tableau de bord process.xlsx :: appr labo", "tableau de bord process.xlsx :: liste mat labo", "tableau de bord process.xlsx :: liste mp labo"],
    "Contrôle qualité": ["tableau de bord qualité.xlsx :: Sheet1", "tableau de bord qualité.xlsx :: Sheet2", "tableau de bord qualité.xlsx :: Sheet3", "tableau de bord qualité.xlsx :: Sheet4"],
    "Environnement & Rejets": ["rejet.xlsx :: rejets galva ", "rejet.xlsx :: degraissage", "rejet.xlsx :: passivation", "rejet.xlsx :: fluxage ", "rejet.xlsx :: refroidissement", "rejet.xlsx :: decapage", "rejet.xlsx :: scruberr", "rejet.xlsx :: matte cendre", "rejet.xlsx :: flux", "rejet.xlsx :: flux 2", "rejet.xlsx :: Sheet10", "rejet.xlsx :: matte"],
    "Ressources humaines": ["masse salarier.xlsx :: Sheet1", "tableau de bord de projet.xlsx :: fiche de poste ", "tableau de bord de projet.xlsx :: Besoin personelles", "tableau de bord de projet.xlsx :: Planning de recrutement"],
    "Achats & Stocks": ["tableau de bord de projet.xlsx :: forniseurs", "tableau de bord de projet.xlsx :: Planning d'appro", "tableau de bord process.xlsx :: mp galva"],
    "Clients & Partenaires": ["tableau de bord de projet.xlsx :: client potentiel", "tableau de bord de projet.xlsx :: client potentiel 2", "tableau de bord de projet.xlsx :: client potontiel 3", "tableau de bord de projet.xlsx :: clients sonalgaz bs tb"],
    "Paramètres": ["Paramètres de l'application (à définir)"]
}

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1200x760")
        self.minsize(980, 620)
        self.configure(bg="#eef2f7")
        self._style()
        self._layout()
        self.show_section("Dashboard")

    def _style(self):
        s=ttk.Style(self)
        try: s.theme_use("clam")
        except: pass
        s.configure("Treeview", rowheight=27, font=("Segoe UI", 9))
        s.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))
        s.configure("TButton", font=("Segoe UI", 10), padding=7)
        s.configure("Title.TLabel", font=("Segoe UI", 19, "bold"), background="#ffffff", foreground="#14243a")
        s.configure("Sub.TLabel", font=("Segoe UI", 10), background="#ffffff", foreground="#64748b")

    def _layout(self):
        sidebar=tk.Frame(self,bg="#14243a",width=250)
        sidebar.pack(side="left",fill="y")
        sidebar.pack_propagate(False)
        tk.Label(sidebar,text="GALVA MANAGER",bg="#14243a",fg="white",font=("Segoe UI",17,"bold")).pack(anchor="w",padx=18,pady=(22,2))
        tk.Label(sidebar,text="HOT-DIP GALVANIZING",bg="#14243a",fg="#9db3ca",font=("Segoe UI",8,"bold")).pack(anchor="w",padx=20,pady=(0,18))
        self.nav=tk.Frame(sidebar,bg="#14243a"); self.nav.pack(fill="both",expand=True,padx=9)
        for name in SECTIONS:
            b=tk.Button(self.nav,text=name,anchor="w",bg="#203650",fg="white",activebackground="#2c5278",activeforeground="white",relief="flat",font=("Segoe UI",9),command=lambda n=name:self.show_section(n))
            b.pack(fill="x",pady=2,ipady=6)
        tk.Label(sidebar,text="Version initiale • Données locales",bg="#14243a",fg="#9db3ca",font=("Segoe UI",8)).pack(side="bottom",pady=14)
        self.main=tk.Frame(self,bg="#eef2f7"); self.main.pack(side="left",fill="both",expand=True)
        self.header=tk.Frame(self.main,bg="white",height=88); self.header.pack(fill="x"); self.header.pack_propagate(False)
        self.title_lbl=ttk.Label(self.header,text="",style="Title.TLabel"); self.title_lbl.pack(anchor="w",padx=25,pady=(16,0))
        self.sub_lbl=ttk.Label(self.header,text="",style="Sub.TLabel"); self.sub_lbl.pack(anchor="w",padx=27)
        self.body=tk.Frame(self.main,bg="#eef2f7"); self.body.pack(fill="both",expand=True,padx=22,pady=20)

    def clear(self):
        for w in self.body.winfo_children(): w.destroy()

    def show_section(self,name):
        self.clear()
        self.title_lbl.config(text=name)
        items=SECTIONS[name]
        self.sub_lbl.config(text="Données Excel originales • consultation en lecture seule")
        if name=="Dashboard":
            cards=tk.Frame(self.body,bg="#eef2f7"); cards.pack(fill="x")
            metrics=[("Fichiers Excel",str(len([f for f in os.listdir(DATA_DIR) if f.lower().endswith('.xlsx')]))),("Rubriques",str(len(SECTIONS)-1)),("Mode","Local / Offline")]
            for label,val in metrics:
                box=tk.Frame(cards,bg="white",highlightbackground="#dbe3ed",highlightthickness=1)
                box.pack(side="left",fill="x",expand=True,padx=6,ipady=15)
                tk.Label(box,text=label,bg="white",fg="#64748b",font=("Segoe UI",9)).pack(pady=(10,3))
                tk.Label(box,text=val,bg="white",fg="#14243a",font=("Segoe UI",19,"bold")).pack(pady=(0,10))
            tk.Label(self.body,text="Bienvenue dans votre espace de gestion de galvanisation.",bg="#eef2f7",fg="#14243a",font=("Segoe UI",14,"bold")).pack(anchor="w",pady=25)
            tk.Label(self.body,text="Choisissez une rubrique à gauche pour consulter les feuilles Excel affectées à cette zone.",bg="#eef2f7",fg="#475569",font=("Segoe UI",10)).pack(anchor="w")
            return
        if not items:
            return
        pane=tk.PanedWindow(self.body,orient="horizontal",sashwidth=6,bg="#eef2f7")
        pane.pack(fill="both",expand=True)
        left=tk.Frame(pane,bg="white"); right=tk.Frame(pane,bg="white")
        pane.add(left,width=330); pane.add(right)
        tk.Label(left,text="Fichiers / feuilles",bg="white",fg="#14243a",font=("Segoe UI",11,"bold")).pack(anchor="w",padx=12,pady=10)
        lb=tk.Listbox(left,font=("Segoe UI",9),bd=0,highlightthickness=0,selectbackground="#dbeafe",activestyle="none")
        lb.pack(fill="both",expand=True,padx=8,pady=(0,8))
        for item in items: lb.insert("end",item)
        tk.Label(right,text="Aperçu des données",bg="white",fg="#14243a",font=("Segoe UI",11,"bold")).pack(anchor="w",padx=12,pady=10)
        table_frame=tk.Frame(right,bg="white"); table_frame.pack(fill="both",expand=True,padx=10,pady=(0,10))
        tree=ttk.Treeview(table_frame,show="headings")
        vs=ttk.Scrollbar(table_frame,orient="vertical",command=tree.yview); hs=ttk.Scrollbar(table_frame,orient="horizontal",command=tree.xview)
        tree.configure(yscrollcommand=vs.set,xscrollcommand=hs.set)
        tree.grid(row=0,column=0,sticky="nsew"); vs.grid(row=0,column=1,sticky="ns"); hs.grid(row=1,column=0,sticky="ew")
        table_frame.rowconfigure(0,weight=1); table_frame.columnconfigure(0,weight=1)
        def load_selected(_=None):
            sel=lb.curselection()
            if not sel:return
            item=lb.get(sel[0])
            try:
                filename,sheet=item.split(" :: ",1)
                path=os.path.join(DATA_DIR,filename)
                wb=load_workbook(path,data_only=True,read_only=True)
                ws=wb[sheet]
                rows=list(ws.iter_rows(min_row=1,max_row=min(ws.max_row,150),values_only=True))
                maxc=min(max((len(r) for r in rows),default=1),20)
                cols=[f"Col {i+1}" for i in range(maxc)]
                tree.delete(*tree.get_children()); tree["columns"]=cols
                for c in cols: tree.heading(c,text=c); tree.column(c,width=130,minwidth=80,stretch=True)
                for row in rows:
                    vals=[("" if v is None else str(v))[:180] for v in row[:maxc]]
                    vals += [""]*(maxc-len(vals))
                    if any(vals): tree.insert("", "end", values=vals)
                wb.close()
            except Exception as e:
                messagebox.showerror("Lecture impossible",str(e))
        lb.bind("<<ListboxSelect>>",load_selected)
        if items: lb.selection_set(0); load_selected()

if __name__=="__main__":
    App().mainloop()
