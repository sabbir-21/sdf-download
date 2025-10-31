from tkinter import Tk, Canvas, Entry, Button, PhotoImage, StringVar, Radiobutton, filedialog, messagebox, Menu, colorchooser, IntVar
import customtkinter
import os, sys, time, requests, json, csv, datetime, socket, subprocess
from webbrowser import open_new_tab
from openpyxl import load_workbook, Workbook
from pyexcel_ods import get_data
from bs4 import BeautifulSoup
from urllib.parse import unquote
from dotenv import dotenv_values, load_dotenv
import traceback
import platform
from lxml import html

try:
    import pyi_splash
    pyi_splash.update_text('UI Loaded ...')
    pyi_splash.close()
except:
    pass
operating = platform.system()
if operating == 'Windows':
    FOLDER = 'C:/Key'
    os.makedirs(FOLDER, exist_ok=True)
    working_dir = f"C:/Users/{os.getenv('UserName')}/Documents/CADD_Helper"
    os.makedirs(working_dir, exist_ok=True)
    ACTIVATION_FILE = f"{FOLDER}/config.env"
elif platform.system() == 'Linux':
    FOLDER = f'/home/{os.getlogin()}'
    working_dir = f"CADD_Helper"
    os.makedirs(working_dir, exist_ok=True)
    ACTIVATION_FILE = f"{FOLDER}/.config.env"
else:
    #FOLDER = ''
    working_dir = 'CADD_Helper'
    os.makedirs(working_dir, exist_ok=True)
    ACTIVATION_FILE = f".config.env"

try:
    ACTIVATION_CODE = "SABBIR-AHMED-0000-0000"
except:
    exit()

customtkinter.deactivate_automatic_dpi_awareness()
#customtkinter.set_default_color_theme("dark-blue")
window = customtkinter.CTk()
window.geometry("860x520")
window.title('CADD Helper | by Sabbir Ahmed')
window.resizable(0, 0)
#photo = PhotoImage(file=os.path.join('_internal','folder.png'))
#window.iconphoto(False, photo)
window.configure(bg = "#3A7FF6")
menubar = Menu(window)
window.config(menu=menubar)
#================================Strings=============================
app_title = "Welcome to CADD Helper App"
app_description = "CADD Helper can be used to\ndownload sdf files from imppat\nand swisssimilarity and others\nonly one click."
app_version_code = "1.12"
app_version = "Version: "+app_version_code
app_dev_url = "https://www.facebook.com/sabbir299"
app_dev_about = f"Sabbir Ahmed\nPharmacy 6th batch\nMawlana Bhashani Science and Technology University\n\n{app_dev_url}"
app_source_url = "https://github.com/sabbir-21/SDF-Protein-CADD/releases/latest"

now = datetime.datetime.now()
expiry = datetime.datetime(2025, 12, 31)
remaining = expiry - now
#===========================GUI Placements=========================================
entry_placement_x = 481 #right side
button_placement_x = 565
button_2_placement_x = 565
csv_button_placement_x = 705
heading_placement_x = 530
button_placement_y = 113
option_placement_x = 110 #left side

foo="Actor Regular"
#===========================Functions=========================================
def exception_error(e):
    timestamp = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    with open(f"{working_dir}/app_error_report.txt", "a") as file:
        file.write(timestamp+'\n'+str(e)+'\n'+ str(traceback.format_exc())+'\n'+50* '='+'\n')
    open_popup("Error Report", f"Error occured\n{e}")
def callback(urlpersonal):
   open_new_tab(urlpersonal)
def open_popup(pop, info):
    messagebox.showinfo(pop, info)
def check_version():
    try:
        get_version = requests.get("https://raw.githubusercontent.com/sabbir-21/SDF-Protein-CADD/main/version.txt").text
        if get_version==app_version_code:
            open_popup("Update Info", f"You are using the latest version\nVersion: {get_version}")
        else:
            open_popup("Update Info", f"Update Available\nVersion: {get_version}")
    except:
        open_popup("Update Info", f"Update Unavailable!\nCheck your Network")
    
def update_apply():
    os.popen(f"cd Downloads & curl -OL https://github.com/sabbir-21/SDF-Protein-CADD/releases/download/v1.9/CADD_Helper_v1.9_Windows.exe & CADD_Helper_v1.9_Windows.exe")
    #callback(app_source_url)
    #os.popen(f"{os.path.join(os.getcwd(), 'up.exe')}")
    #time.sleep(5)
    #try: os.popen(f"{os.path.join(os.getcwd(), 'update', 'CADD_Helper_latest.exe')}")
    #except: pass

def chosecsv():
    try:
        fileread=filedialog.askopenfilename(filetypes =[('CSV Files', '*.csv')])
        drugbank_ids = []
        with open(fileread, 'r') as csvfile:
            csvreader = csv.DictReader(csvfile, delimiter=';')
            for row in csvreader:
                drugbank_ids.append(row['DrugBank ID'])
        workbook = Workbook()
        worksheet = workbook.active
        for row_index, drugbank_id in enumerate(drugbank_ids, start=1):
            worksheet.cell(row=row_index, column=1, value=drugbank_id)
        workbook.save(working_dir+"/csvToExcel.xlsx")
        open_popup("CSV to Excel", f"CSV File converted to Excel\n{working_dir}/csvToExcel.xlsx")
    except FileNotFoundError:
        pass
    except TypeError:
        pass
    except KeyError as e:
        exception_error(e)
def mainApp():
    ###==========================================   main App ================================================
    config = dotenv_values(ACTIVATION_FILE)
    COLOR_BG = config.get("COLOR_BG", "#3A7FF6")
    canvas = Canvas(window,bg = COLOR_BG,height = 520,width = 860,bd = 0,highlightthickness = 0,relief = "ridge")
    canvas.place(x = 0, y = 0)
    canvas.create_rectangle(431,0,860,520,fill="#FFFFFF",outline="")
    canvas.create_text(40,20,anchor="nw",text=app_title,fill="#FCFCFC",font=(foo, -24))
    selected_option = StringVar(value="imppat")
    def themechange(mode, color, BG):
        customtkinter.set_appearance_mode(mode)
        entry_1.configure(text_color=color)
        entry_2.configure(text_color=color)

        canvas.configure(bg=BG)
        button_1.configure(fg_color=BG)
        button_2.configure(fg_color=BG)
        csv_button.configure(fg_color=BG)
        config["COLOR_THEME"] = mode
        config["COLOR_BG"] = BG
        with open(ACTIVATION_FILE, "w") as f:
            for key, value in config.items():
                f.write(f"{key}={value}\n")
    def bgcolorpick():
        colors = colorchooser.askcolor(title="Pick a color")
        c_Color = colors[1]
        c_Color = c_Color if c_Color is not None else COLOR_BG
        #new config with env
        #config = dotenv_values(ACTIVATION_FILE)
        config["COLOR_BG"] = c_Color
        with open(ACTIVATION_FILE, "w") as f:
            for key, value in config.items():
                f.write(f"{key}={value}\n")
        #end new config
        canvas.configure(bg=c_Color)
        button_1.configure(fg_color=c_Color)
        button_2.configure(fg_color=c_Color)
        csv_button.configure(fg_color=c_Color)

    filemenu = Menu(menubar, tearoff=0)
    filemenu.add_command(label="Open Excel", command=lambda: choseExcel())
    filemenu.add_command(label="CSV to Excel", command=lambda: chosecsv())
    if operating == 'Windows':
        filemenu.add_command(label="Downloads", command=lambda: os.startfile(working_dir))
    elif operating == 'Linux':
        filemenu.add_command(label="Downloads", command=lambda: subprocess.Popen(['xdg-open', working_dir]))
    else:
        filemenu.add_command(label="Downloads", command=lambda: print('Hi'))
    filemenu.add_separator()
    filemenu.add_command(label="Exit", command=window.quit)
    
    optionmenu = Menu(menubar, tearoff=0)
    #optionmenu.add_command(label="Another", command=lambda: print('another c'))

    thememenu = Menu(menubar, tearoff=0)
    thememenu.add_command(label="Dark", command=lambda: themechange('Dark', '#FFFFFF', '#000000'))
    thememenu.add_command(label="Light", command=lambda: themechange('Light', '#000000', '#3A7FF6'))
    
    colorMenu = Menu(menubar, tearoff=0)
    colorMenu.add_command(label="Background Color", command=lambda: bgcolorpick())
    colorMenu.add_command(label="Text Color", command=lambda: print())
     
    helpmenu = Menu(menubar, tearoff=0)
    helpmenu.add_command(label="Documentation", command=lambda: callback("https://github.com/sabbir-21/SDF-Protein-CADD"))
    helpmenu.add_command(label="Check for Updates", command=lambda: check_version())
    helpmenu.add_command(label="Update now", command=lambda: update_apply())
    
    menubar.add_cascade(label='File', menu=filemenu)
    menubar.add_cascade(label='Edit', menu=optionmenu)
    optionmenu.add_cascade(label="Theme", menu=thememenu)
    optionmenu.add_cascade(label="Color", menu=colorMenu)
    menubar.add_cascade(label='Help', menu=helpmenu)
    menubar.add_command(label='About', command=lambda: (open_popup("Developer Info",app_dev_about),callback(app_dev_url)))
    #test
    #End menu=================================================================================================
    lic = canvas.create_text(200,380,anchor="nw",text=f"Licence: {remaining.days} days",fill="#FCFCFC",font=(foo, -14))
    ver = canvas.create_text(40,380,anchor="nw",text=app_version,fill="#FCFCFC",font=(foo, -14))
    credit = canvas.create_text(40,407,anchor="nw",text="Developed by: SABBIR AHMED",fill="#FCFCFC",font=(foo, -20))
    canvas.tag_bind(credit, "<Button-1>", lambda e: open_popup("Developer Info",app_dev_about))
    canvas.tag_bind(credit, "<Button>", lambda e: open_popup("Developer Info",app_dev_about))
    link = canvas.create_text(55,446,anchor="nw",text=app_dev_url,fill="#FFFFFF",font=(foo, -15))
    canvas.tag_bind(link, "<Button-1>", lambda e: callback(app_dev_url))
    canvas.tag_bind(link, "<Button>", lambda e: callback(app_dev_url))
    #button_1 = Button(text='Select Excel sheet',command=lambda: choseExcel(), fg='white', bg=COLOR_BG, bd=0)
    button_1 = customtkinter.CTkButton(master=window, text="Select Excel sheet",command=lambda: choseExcel(), fg_color=COLOR_BG, hover_color="#E44982", font=(foo, 12),width=146,height=36)
    #csv_button = Button(text='CSV',command=lambda: chosecsv(), fg='white', bg=COLOR_BG, bd=0)
    csv_button = customtkinter.CTkButton(master=window, text="CSV",command=lambda: chosecsv(), fg_color=COLOR_BG, hover_color="#E44982", font=(foo, 12),width=36,height=36)
    #csv_button.place(x=excel_button_placement_x,y=133,width=36,height=36)
    csv_button.place_forget()
    sheetnameSelect = canvas.create_text(button_placement_x+20,152,anchor="nw",text="",fill="#000000",font=(foo, -13))
    entryone = canvas.create_text(entry_placement_x,190,anchor="nw",text="IMPPAT Plant URL",fill="#000000",font=(foo, -13))
    #entry_1 = Entry(bd=0,bg="#F1F1F1",fg="#393b4f",highlightthickness=0)
    entry_1 = customtkinter.CTkEntry(master=window,width=324,height=44, border_color="#000000", border_width=1, text_color="#000000")
    entry_1.place(x=entry_placement_x,y=209)
    entry_1.delete(0, 'end')
    entry_1.insert(0, 'https://cb.imsc.res.in/imppat/phytochemical/')
    entrytwo = canvas.create_text(entry_placement_x,266,anchor="nw",text="",fill="#000000",font=(foo, -13))
    #entry_2 = Entry(bd=0,bg="#F1F1F1",fg="#393b4f",highlightthickness=0)
    entry_2 = customtkinter.CTkEntry(master=window,width=324,height=44, border_color="#000000", border_width=1, text_color="#000000")
    showText2 = canvas.create_text(entry_placement_x,356,anchor="nw",text="Total file: N/A",fill="#000000",font=(foo, -13))
    showText = canvas.create_text(entry_placement_x,376,anchor="nw",text="Download Status: OFF",fill="#000000",font=(foo, -13))
    progress = customtkinter.CTkProgressBar(master=window,progress_color=COLOR_BG, width=324)
    #progress.place(x=entry_placement_x, y=405)
    #progress.set(0)
    #progress.configure(mode="indeterminnate")
    #progress.start()
    #button_2 = Button(text='Download SDF',command=lambda: imppat_sdf_download(), fg='white', bg=COLOR_BG, bd=0)
    button_2 = customtkinter.CTkButton(master=window, text="Download SDF", fg_color=COLOR_BG, hover_color="#E44982", font=(foo, 12),width=146,height=36)
    button_2.configure(command=lambda: imppat_sdf_download())
    button_2.place(x=button_2_placement_x,y=432)
    heading = canvas.create_text(heading_placement_x,20,anchor="nw",text='IMPPAT Medicinal',fill="#000000",font=(foo, -24))
    heading2 = canvas.create_text(entry_placement_x,60,anchor="nw",text='Downloads SDF files from IMPPAT ID.\n[IMPPAT ID] to [SDF]',fill="#000000",font=(foo, -14))
    def update_selection():
        option = selected_option.get()
        if option == "swiss":
            canvas.itemconfigure(heading, text="Swiss Similarity")
            canvas.itemconfigure(heading2, text="Downloads SDF files from Drugbank ID.\n[Drugbank ID] to [SDF]")
            button_2.configure(text='Download SDF', command=lambda: swiss_sdf_download())
            button_1.place(x=button_placement_x-25,y=button_placement_y)
            csv_button.place(x=csv_button_placement_x,y=button_placement_y)
            canvas.itemconfigure(entryone, text="Sheet Name")
            canvas.itemconfigure(entrytwo, text="Column Name containg ID/CID")
            entry_1.place(x=entry_placement_x,y=209)
            entry_2.place(x=entry_placement_x,y=286)
            entry_1.delete(0, 'end')
            entry_1.insert(0, 'ScreeningResults')
            entry_2.delete(0, 'end')
            entry_2.insert(0, 'A')
        elif option == "imppat":
            canvas.itemconfigure(heading, text='IMPPAT Medicinal')
            canvas.itemconfigure(heading2, text='Downloads SDF files from IMPPAT ID.\n[IMPPAT ID] to [SDF]')
            button_2.configure(text='Download SDF', command=lambda: imppat_sdf_download())
            entry_1.place(x=entry_placement_x,y=209)
            entry_2.place_forget()
            button_1.place_forget()
            csv_button.place_forget()
            canvas.itemconfigure(entryone, text="IMPPAT Plant URL")
            canvas.itemconfigure(entrytwo, text="")
            entry_1.delete(0, 'end')
            entry_1.insert(0, 'https://cb.imsc.res.in/imppat/phytochemical/') 
        elif option == "pubchem":
            canvas.itemconfigure(heading, text="Pubchem Library")
            canvas.itemconfigure(heading2, text="Downloads SDF files from PubChem CID.\n[PubChem CID] to [SDF]")
            button_2.configure(text='Download SDF', command=lambda: pubchem_sdf_download())
            button_1.place(x=button_placement_x,y=button_placement_y)
            entry_1.place(x=entry_placement_x,y=209)
            entry_2.place(x=entry_placement_x,y=286)
            csv_button.place_forget()
            canvas.itemconfigure(entryone, text="Sheet Name")
            canvas.itemconfigure(entrytwo, text="Column Name containg ID/CID")
            entry_1.delete(0, 'end')
            entry_1.insert(0, 'Sheet1')
            entry_2.delete(0, 'end')
            entry_2.insert(0, 'A')
        elif option == "imppat-c":
            canvas.itemconfigure(heading, text="IMPPAT custom")
            canvas.itemconfigure(heading2, text="Downloads SDF files from IMPPAT by Custom ID.\n[IMPPAT ID] to [SDF]")
            button_2.configure(text='Download SDF', command=lambda: imppat_custom_sdf_download())
            button_1.place(x=button_placement_x,y=button_placement_y)
            entry_1.place(x=entry_placement_x,y=209)
            entry_2.place(x=entry_placement_x,y=286)
            csv_button.place_forget()
            canvas.itemconfigure(entryone, text="Sheet Name")
            canvas.itemconfigure(entrytwo, text="Column Name containg ID/CID")
            entry_1.delete(0, 'end')
            entry_1.insert(0, 'Sheet1')
            entry_2.delete(0, 'end')
            entry_2.insert(0, 'A')
        elif option == "smiletosdf":
            canvas.itemconfigure(heading, text="Pubchem SMILE to SDF")
            canvas.itemconfigure(heading2, text="Downloads SDF files from PubChem SMILES.\n[PubChem SMILES] to [SDF]")
            button_2.configure(text='Download SDF', command=lambda: smiles_to_sdf_download())
            button_1.place(x=button_placement_x,y=button_placement_y)
            entry_1.place(x=entry_placement_x,y=209)
            entry_2.place(x=entry_placement_x,y=286)
            csv_button.place_forget()
            canvas.itemconfigure(entryone, text="Sheet Name")
            canvas.itemconfigure(entrytwo, text="Column Name containg ID/CID")
            entry_1.delete(0, 'end')
            entry_1.insert(0, 'Sheet1')
            entry_2.delete(0, 'end')
            entry_2.insert(0, 'A')
        elif option == "smile":
            canvas.itemconfigure(heading, text="Pubchem SMILES")
            canvas.itemconfigure(heading2, text="Downloads SMILES as txt from PubChem CID.\n[PubChem CID] to [SMILES]")
            button_2.configure(text='Write SMILES', command=lambda: smiles_txt_download())
            button_1.place(x=button_placement_x,y=button_placement_y)
            entry_1.place(x=entry_placement_x,y=209)
            entry_2.place(x=entry_placement_x,y=286)
            csv_button.place_forget()
            canvas.itemconfigure(entryone, text="Sheet Name")
            canvas.itemconfigure(entrytwo, text="Column Name containg ID/CID")
            entry_1.delete(0, 'end')
            entry_1.insert(0, 'Sheet1')
            entry_2.delete(0, 'end')
            entry_2.insert(0, 'A')
        elif option == "img":
            canvas.itemconfigure(heading, text="2D Structure Download")
            canvas.itemconfigure(heading2, text="Downloads 2D PNG images from PubChem CID/IMPPAT/\nDrugbank. [ID] to [PNG]")
            button_2.configure(text='Download 2D', command=lambda: cid_2d_images_download())
            button_1.place(x=button_placement_x,y=button_placement_y)
            entry_1.place(x=entry_placement_x,y=209)
            entry_2.place(x=entry_placement_x,y=286)
            csv_button.place_forget()
            canvas.itemconfigure(entryone, text="Sheet Name")
            canvas.itemconfigure(entrytwo, text="Column Name containg ID/CID")
            entry_1.delete(0, 'end')
            entry_1.insert(0, 'Sheet1')
            entry_2.delete(0, 'end')
            entry_2.insert(0, 'A')
        elif option == "chem":
            canvas.itemconfigure(heading, text="Retrive Chemical Names")
            canvas.itemconfigure(heading2, text="Downloads Chemical names from PubChem CID.\n[PubChem CID] to [TXT]")
            button_2.configure(text='Retrive Names', command=lambda: cid_chemical_names_download())
            button_1.place(x=button_placement_x,y=button_placement_y)
            entry_1.place(x=entry_placement_x,y=209)
            entry_2.place(x=entry_placement_x,y=286)
            csv_button.place_forget()
            canvas.itemconfigure(entryone, text="Sheet Name")
            canvas.itemconfigure(entrytwo, text="Column Name containg ID/CID")
            entry_1.delete(0, 'end')
            entry_1.insert(0, 'Sheet1')
            entry_2.delete(0, 'end')
            entry_2.insert(0, 'A')
        elif option == "uniprot":
            canvas.itemconfigure(heading, text="Retrive short Names")
            canvas.itemconfigure(heading2, text="Downloads short names from uniprot.\n[Uniprot ID] to [XLS]")
            button_2.configure(text='Retrive Names', command=lambda: uniprot_chemical_names_download())
            button_1.place(x=button_placement_x,y=button_placement_y)
            entry_1.place(x=entry_placement_x,y=209)
            entry_2.place(x=entry_placement_x,y=286)
            csv_button.place_forget()
            canvas.itemconfigure(entryone, text="Sheet Name")
            canvas.itemconfigure(entrytwo, text="Column Name containg ID/CID")
            entry_1.delete(0, 'end')
            entry_1.insert(0, 'Sheet1')
            entry_2.delete(0, 'end')
            entry_2.insert(0, 'B')
    
    option2 = Radiobutton(window, text="IMPPAT Medicinal [SDF]", value="imppat", variable=selected_option, command=lambda: update_selection(), fg='#000', bg='white', bd=0)
    option2.place(x=option_placement_x,y=105)
    option2 = Radiobutton(window, text="IMPPAT Custom [SDF]", value="imppat-c", variable=selected_option, command=lambda: update_selection(), fg='#000', bg='white', bd=0)
    option2.place(x=option_placement_x,y=133)
    option1 = Radiobutton(window, text="Swiss Similarity (Drugbank) [SDF]", value="swiss", variable=selected_option, command=lambda: update_selection(), fg='#000', bg='white', bd=0)
    option1.place(x=option_placement_x,y=161)
    option3 = Radiobutton(window, text="CID to SDF [SDF]", value="pubchem", variable=selected_option, command=lambda: update_selection(), fg='#000', bg='white', bd=0)
    option3.place(x=option_placement_x,y=189)
    option3 = Radiobutton(window, text="SMILE to SDF [SDF]", value="smiletosdf", variable=selected_option, command=lambda: update_selection(), fg='#000', bg='white', bd=0)
    option3.place(x=option_placement_x,y=217)
    option4 = Radiobutton(window, text="CID to SMILES [TXT/XLS]", value="smile", variable=selected_option, command=lambda: update_selection(), fg='#000', bg='white', bd=0)
    option4.place(x=option_placement_x,y=245)
    option5 = Radiobutton(window, text="CID to 2D Structure [PNG]", value="img", variable=selected_option, command=lambda: update_selection(), fg='#000', bg='white', bd=0)
    option5.place(x=option_placement_x,y=273)
    option6 = Radiobutton(window, text="CID to Chemical Names [XLS]", value="chem", variable=selected_option, command=lambda: update_selection(), fg='#000', bg='white', bd=0)
    option6.place(x=option_placement_x,y=301)
    option7 = Radiobutton(window, text="Uniprot to Short Names [XLS]", value="uniprot", variable=selected_option, command=lambda: update_selection(), fg='#000', bg='white', bd=0)
    option7.place(x=option_placement_x,y=329)
    def choseExcel():
        try:
            global fileread
            fileread=filedialog.askopenfilename(filetypes =[('Excel Files', ('*.xls', '*.xlsx','*.odt', '*.ods', '*.fods'))])
            file_extension = fileread.split('.')[-1].lower()
            if file_extension in ['xlsx', 'xls']:
                tf = open(f'{fileread}', 'rb')
                canvas.itemconfigure(sheetnameSelect, text=fileread.split('/')[-1])
                global workbook, active_sheet
                workbook = load_workbook(tf)
                active_sheet = workbook.active.title
                entry_1.delete(0, 'end')
                entry_1.insert(0, active_sheet)
            elif file_extension in ['ods', 'ots', 'fods']:
                workbook = get_data(fileread)
                canvas.itemconfigure(sheetnameSelect, text=fileread.split('/')[-1])
                active_sheet = list(workbook.keys())[0]
                entry_1.delete(0, 'end')
                entry_1.insert(0, active_sheet)
                #worksheet = data[active_sheet]
                #worksheet = workbook[sheet]
        except FileNotFoundError:
            pass
    def imppat_sdf_download():
        try:
            sheet = entry_1.get()
            r = requests.get(sheet)
            soup = BeautifulSoup(r.text, 'html.parser')
            table = soup.find('table', class_ ="phytochem table").find('tbody').find_all('tr')
            allSize = len(table)
            canvas.itemconfigure(showText2, text=f"Total files with duplicate: {allSize}")
            canvas.update()
            canvas.itemconfigure(showText, text='Download Started...')
            canvas.update()
            folder_ext = unquote(sheet.split("/")[-1])
            os.makedirs(working_dir+'/SDF_Imppat_'+folder_ext, exist_ok=True)
            i = 0
            j = 0
            progress.place(x=entry_placement_x, y=405)
            progress.set(i)
            for row in table:
                val = row.find_all('td')[2].text
                URL = f'https://cb.imsc.res.in/imppat/images/3D/SDF/{val}_3D.sdf'
                name = URL.split('/')[-1]
                r = requests.get(URL)
                r_dl = r.content
                if r.status_code == 200:
                    open(f"{working_dir}/SDF_Imppat_{folder_ext}/{name}", "wb+").write(r_dl)
                else:
                    twod = f"https://cb.imsc.res.in/imppat/images/2D/SDF/{val}.sdf"
                    twod_response = requests.get(twod)
                    twod_dl = twod_response.content
                    name = twod.split('/')[-1]
                    if twod_response.status_code == 200:
                        open(f"{working_dir}/SDF_Imppat_{folder_ext}/{name}", "wb+").write(twod_dl)
                    else:
                        j += 1
                        canvas.itemconfigure(showText, text=f'Failed {j}')
                        canvas.update()
                        with open(f"{working_dir}/failed_imppat_{folder_ext}.txt", "a") as file:
                            file.write(str(val)+'\n')
                        continue
                i+=1
                
                canvas.itemconfigure(showText, text=f'{i} sdf file Downloaded')
                canvas.update()
                p = i/allSize
                progress.set(p)
            canvas.itemconfigure(showText, text=f'Download Completed {i} sdf Files & failed {j}')
            if operating == 'Windows':
                os.startfile(working_dir)
            elif operating =='Linux':
                subprocess.Popen(['xdg-open', working_dir])
            else:pass
        except Exception as e:
            exception_error(e)
    def imppat_custom_sdf_download():
        try:
            sheet = entry_1.get()
            column = entry_2.get()
            worksheet = workbook[sheet]
            num_rows = worksheet.max_row
            canvas.itemconfigure(showText2, text=f'Expected Download: {num_rows}')
            canvas.update()
            canvas.itemconfigure(showText, text='Download Started...')
            canvas.update()
            folder_ext = str(round(time.time()))
            os.makedirs(working_dir+'/SDF_Imppat_'+folder_ext, exist_ok=True)
            i = 0
            j = 0
            progress.place(x=entry_placement_x, y=405)
            progress.set(i)
            for cell in worksheet[column]:
                val = str(cell.value).strip()
                URL = f'https://cb.imsc.res.in/imppat/images/3D/SDF/{val}_3D.sdf'
                name = URL.split('/')[-1]
                r = requests.get(URL)
                r_dl = r.content
                if r.status_code == 200:
                    open(f"{working_dir}/SDF_Imppat_{folder_ext}/{name}", "wb+").write(r_dl)
                else:
                    twod = f"https://cb.imsc.res.in/imppat/images/2D/SDF/{val}.sdf"
                    twod_response = requests.get(twod)
                    twod_dl = twod_response.content
                    name = twod.split('/')[-1]
                    if twod_response.status_code == 200:
                        open(f"{working_dir}/SDF_Imppat_{folder_ext}/{name}", "wb+").write(twod_dl)
                    else:
                        j += 1
                        canvas.itemconfigure(showText, text=f'Failed {j}')
                        canvas.update()
                        with open(f"{working_dir}/failed_imppat_{folder_ext}.txt", "a") as file:
                            file.write(str(val)+'\n')
                        continue
                i+=1
                p = i/num_rows
                progress.set(p)
                canvas.itemconfigure(showText, text=f'{i} sdf file Downloaded')
                canvas.update()
            canvas.itemconfigure(showText, text=f'Download Completed {i} sdf Files.')
            if operating == 'Windows':
                os.startfile(working_dir)
            elif operating =='Linux':
                subprocess.Popen(['xdg-open', working_dir])
            else:pass
        
        except Exception as e:
            exception_error(e)
    def swiss_sdf_download():
        try:
            sheet = entry_1.get()
            column = entry_2.get()
            worksheet = workbook[sheet]
            num_rows = worksheet.max_row

            canvas.itemconfigure(showText2, text=f'Expected Download: {num_rows}')
            canvas.update()
            canvas.itemconfigure(showText, text='Download Started...')
            canvas.update()

            folder_ext = str(round(time.time()))
            out_dir = f"{working_dir}/SDF_Swiss_{folder_ext}"
            os.makedirs(out_dir, exist_ok=True)

            base_pubchem_url = "https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound"
            headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}

            i = 0
            j = 0
            progress.place(x=entry_placement_x, y=405)
            progress.set(i)

            for cell in worksheet[column]:
                val = str(cell.value).strip()
                if not val:
                    continue

                # --- Step 1: Try DrugBank direct download ---
                drugbank_url = f"https://go.drugbank.com/structures/small_molecule_drugs/{val}.sdf"
                r = requests.get(drugbank_url, headers=headers)

                if r.status_code == 200:
                    with open(f"{out_dir}/{val}.sdf", "wb") as f:
                        f.write(r.content)
                else:
                    # --- Step 2: Search PubChem for the DrugBank ID ---
                    search_url = f"{base_pubchem_url}/name/{val}/cids/TXT"
                    cid_response = requests.get(search_url, headers=headers)

                    if cid_response.status_code == 200 and cid_response.text.strip().isdigit():
                        cid = cid_response.text.strip()

                        # --- Step 3: Download 3D SDF from PubChem ---
                        pub_endpoint = f"{base_pubchem_url}/cid/{cid}/record/SDF/?record_type=3d&response_type=save&response_basename=Conformer3D_CID_{cid}"
                        pub_r = requests.get(pub_endpoint, headers=headers)

                        if pub_r.status_code == 200:
                            with open(f"{out_dir}/Conformer3D_CID_{cid}.sdf", "wb") as f:
                                f.write(pub_r.content)
                        else:
                            # --- Step 4: Fallback to 2D structure ---
                            twod_url = f"{base_pubchem_url}/cid/{cid}/record/SDF/?record_type=2d&response_type=save&response_basename=Conformer2D_CID_{cid}"
                            twod_r = requests.get(twod_url, headers=headers)
                            if twod_r.status_code == 200:
                                with open(f"{out_dir}/Conformer2D_CID_{cid}.sdf", "wb") as f:
                                    f.write(twod_r.content)
                            else:
                                j += 1
                                with open(f"{working_dir}/failed_swiss.txt", "a") as file:
                                    file.write(f"{val}\n")
                                canvas.itemconfigure(showText, text=f'Failed {j}')
                                canvas.update()
                                continue
                    else:
                        j += 1
                        with open(f"{working_dir}/failed_swiss.txt", "a") as file:
                            file.write(f"{val}\n")
                        canvas.itemconfigure(showText, text=f'Failed {j}')
                        canvas.update()
                        continue

                i += 1
                canvas.itemconfigure(showText, text=f'{i} sdf file Downloaded')
                canvas.update()
                progress.set(i / num_rows)

            canvas.itemconfigure(showText, text=f'Download Completed {i} sdf Files & failed {j}')

            if operating == 'Windows':
                os.startfile(working_dir)
            elif operating == 'Linux':
                subprocess.Popen(['xdg-open', working_dir])

        except Exception as e:
            exception_error(e)


    def smiles_txt_download():
        try:
            sheet = entry_1.get()
            column = entry_2.get()
            worksheet = workbook[sheet]
            num_rows = worksheet.max_row
            canvas.itemconfigure(showText2, text=f'Expected Download: {num_rows}')
            canvas.itemconfigure(showText, text='Process Started...')
            canvas.update()
            base_url = "https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound"
            folder_ext = str(round(time.time()))
            i = 0
            j = 0
            progress.place(x=entry_placement_x, y=405)
            progress.set(i)
            ##################### + XLS
            #Save to Excel
            sml = Workbook()
            smls = sml.active
            if smls.max_row == 1 and smls.max_column == 1:
                smls.append(["CID", "Isomeric SMILES"])
            ##############
            with open(f"{working_dir}/all_smiles_{folder_ext}.txt", "a") as file:
                file.write("\n")
            for cell in worksheet[column]:
                val = str(cell.value).strip()
                if "IMPHY" not in val:
                    smiles_endpoint = f"{base_url}/cid/{val}/property/SMILES/json"
                    response = requests.get(smiles_endpoint)
                    if response.status_code == 200:
                        response_list = response.json()
                        isomeric_smiles = response_list["PropertyTable"]["Properties"][0]["SMILES"]
                        smls.append([val, isomeric_smiles])
                        with open(f"{working_dir}/all_smiles_{folder_ext}.txt", "a") as file:
                            file.write(isomeric_smiles + "\n")
                    else:
                        j += 1
                        canvas.itemconfigure(showText, text=f'Failed {j}')
                        canvas.update()
                        isomeric_smiles = ""
                        smls.append([val, isomeric_smiles])
                        with open(f"{working_dir}/failed_smiles.txt", "a") as file:
                            file.write(str(val)+'\n')
                        continue
                    i +=1
                    p = i/num_rows
                    progress.set(p)
                    canvas.itemconfigure(showText, text=f'{i} SMILES written')
                    canvas.update()
                else:
                    imp_base = "https://cb.imsc.res.in/imppat/phytochemical-detailedpage/"
                    imp_url = imp_base + val
                    response = requests.get(imp_url)
                    if response.status_code == 200:
                        soup = BeautifulSoup(response.content, 'html.parser')
                        smiles_element = soup.find('strong', text='SMILES:').find_next('text')
                        smiles = smiles_element.get_text(strip=True)
                        smls.append([val, smiles])
                        with open(f"{working_dir}/all_smiles_{folder_ext}.txt", "a") as file:
                            file.write(smiles + "\n")
                    else:
                        j += 1
                        canvas.itemconfigure(showText, text=f'Failed {j}')
                        canvas.update()
                        isomeric_smiles = ""
                        smls.append([val, isomeric_smiles])
                        with open(f"{working_dir}/failed_smiles.txt", "a") as file:
                            file.write(str(val)+'\n')
                        continue
                    i +=1
                    p = i/num_rows
                    progress.set(p)
                    canvas.itemconfigure(showText, text=f'{i} SMILES written')
                    canvas.update()
                sml.save(f"{working_dir}/Isomeric_SMILES_{folder_ext}.xlsx")
            canvas.itemconfigure(showText, text=f'Write Completed {i} Canonical SMILES & failed {j}')
            if operating == 'Windows':
                os.startfile(working_dir)
            elif operating =='Linux':
                subprocess.Popen(['xdg-open', working_dir])
            else:pass
        except Exception as e:
            exception_error(e)
    def pubchem_sdf_download():
        try:
            sheet = entry_1.get()
            column = entry_2.get()
            worksheet = workbook[sheet]
            num_rows = worksheet.max_row
            canvas.itemconfigure(showText2, text=f'Expected Download: {num_rows}')
            canvas.itemconfigure(showText, text='Download Started...')
            canvas.update()
            folder_ext = str(round(time.time()))
            base_url = "https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound"
            os.makedirs(working_dir+'/SDF_Pubchem_'+folder_ext, exist_ok=True)
            i = 0
            j = 0
            progress.place(x=entry_placement_x, y=405)
            progress.set(i)
            for cell in worksheet[column]:
                val = str(cell.value).strip()
                pub_endpoint = f"{base_url}/cid/{val}/record/SDF/?record_type=3d&response_type=save&response_basename=Conformer3D_CID_{val}"
                response = requests.get(pub_endpoint)
                response_dl = response.content
                if response.status_code == 200:
                    with open(f"{working_dir}/SDF_Pubchem_{folder_ext}/Conformer3D_CID_{val}.sdf", "wb") as f:
                        f.write(response_dl)
                else:
                    twod = f"{base_url}/cid/{val}/record/SDF/?record_type=2d&response_type=save&response_basename=Conformer2D_CID_{val}"
                    twod_response = requests.get(twod)
                    twod_dl = twod_response.content
                    if twod_response.status_code == 200:
                        with open(f"{working_dir}/SDF_Pubchem_{folder_ext}/Conformer2D_CID_{val}.sdf", "wb") as f:
                            f.write(twod_dl)
                    else:
                        j += 1
                        canvas.itemconfigure(showText, text=f'Failed {j}')
                        canvas.update()
                        with open(f"{working_dir}/failed_pubchem.txt", "a") as file:
                            file.write(str(val)+'\n')
                        continue
                i +=1
                p = i/num_rows
                progress.set(p)
                canvas.itemconfigure(showText, text=f'{i} sdf file Downloaded')
                canvas.update()
            canvas.itemconfigure(showText, text=f'Download Completed {i} sdf Files & failed {j}')
            if operating == 'Windows':
                os.startfile(working_dir)
            elif operating =='Linux':
                subprocess.Popen(['xdg-open', working_dir])
            else:pass
        except Exception as e:
            exception_error(e)
    def smiles_to_sdf_download():
        try:
            sheet = entry_1.get()
            column = entry_2.get()
            worksheet = workbook[sheet]
            num_rows = worksheet.max_row
            canvas.itemconfigure(showText2, text=f'Expected Download: {num_rows}')
            canvas.itemconfigure(showText, text='Download Started...')
            canvas.update()
            folder_ext = str(round(time.time()))
            base_url = "https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound"
            os.makedirs(working_dir+'/Smile_to_SDF_'+folder_ext, exist_ok=True)
            i = 0
            j = 0
            progress.place(x=entry_placement_x, y=405)
            progress.set(i)
            for cell in worksheet[column]:
                val = str(cell.value).strip()
                cid_url = f"{base_url}/smiles/{val}/cids/TXT"
                cid_response = requests.get(cid_url)
                cid = cid_response.text.strip()
                if cid_response.status_code != 200:
                    j += 1
                    canvas.itemconfigure(showText, text=f'Failed {j}')
                    canvas.update()
                    with open(f"{working_dir}/failed_smileToSdf_{folder_ext}.txt", "a") as file:
                        file.write(str(val)+'\n\n')
                    continue
                pub_endpoint = f"{base_url}/cid/{cid}/record/SDF/?record_type=3d&response_type=save&response_basename=Conformer3D_CID_{cid}"
                response = requests.get(pub_endpoint)
                response_dl = response.content
                
                if response.status_code == 200:
                    with open(f"{working_dir}/Smile_to_SDF_{folder_ext}/Conformer3D_CID_{cid}.sdf", "wb") as f:
                        f.write(response_dl)
                else:
                    twod = f"{base_url}/cid/{cid}/record/SDF/?record_type=2d&response_type=save&response_basename=Conformer2D_CID_{cid}"
                    twod_response = requests.get(twod)
                    twod_dl = twod_response.content
                    if twod_response.status_code == 200:
                        with open(f"{working_dir}/Smile_to_SDF_{folder_ext}/Conformer2D_CID_{cid}.sdf", "wb") as f:
                            f.write(twod_dl)
                    else:
                        continue
                i +=1
                p = i/num_rows
                progress.set(p)
                canvas.itemconfigure(showText, text=f'{i} sdf file Downloaded')
                canvas.update()
            canvas.itemconfigure(showText, text=f'Download Completed {i} sdf Files & failed {j}')
            if operating == 'Windows':
                os.startfile(working_dir)
            elif operating =='Linux':
                subprocess.Popen(['xdg-open', working_dir])
            else:pass
        except Exception as e:
            exception_error(e)

    def cid_2d_images_download():
        try:
            sheet = entry_1.get()
            column = entry_2.get()
            worksheet = workbook[sheet]
            num_rows = worksheet.max_row
            canvas.itemconfigure(showText2, text=f'Expected Download: {num_rows}')
            canvas.itemconfigure(showText, text='Download Started...')
            canvas.update()
            folder_ext = str(round(time.time()))
            os.makedirs(working_dir+'/2D-Structure_'+folder_ext, exist_ok=True)
            i = 0
            j = 0
            progress.place(x=entry_placement_x, y=405)
            progress.set(i)
            for cell in worksheet[column]:
                val = str(cell.value).strip()
                if "IMPHY" in val:
                    img_url_api = f"https://cb.imsc.res.in/imppat/images/2D_IMAGE/PNG/{val}.png"
                elif "DB" in val:
                    img_url_api = f"https://go.drugbank.com/structures/{val}/image.png"
                elif "CHEMBL" in val:
                    img_url_api = f"https://pubchem.ncbi.nlm.nih.gov/image/imagefly.cgi?cid={val}&width=500&height=500"
                else:
                    img_url_api = f"https://pubchem.ncbi.nlm.nih.gov/image/imagefly.cgi?cid={val}&width=500&height=500"
                response = requests.get(img_url_api)
                response_dl = response.content
                
                if response.status_code == 200:
                    with open(f"{working_dir}/2D-Structure_{folder_ext}/{val}.png", "wb") as f:
                        f.write(response_dl)
                else:
                    j += 1
                    canvas.itemconfigure(showText, text=f'Failed {j}')
                    canvas.update()
                    with open(f"{working_dir}/failed_2D-Structure{folder_ext}.txt", "a") as file:
                        file.write(str(val)+'\n')
                    continue
                i +=1
                p = i/num_rows
                progress.set(p)
                canvas.itemconfigure(showText, text=f'{i} png file Downloaded')
                canvas.update()
            canvas.itemconfigure(showText, text=f'Download Completed {i} png images & failed {j}')
            if operating == 'Windows':
                os.startfile(working_dir)
            elif operating =='Linux':
                subprocess.Popen(['xdg-open', working_dir])
            else:pass
        except Exception as e:
            exception_error(e)
    def cid_chemical_names_download():
        try:
            sheet = entry_1.get()
            column = entry_2.get()
            worksheet = workbook[sheet]
            num_rows = worksheet.max_row
            canvas.itemconfigure(showText2, text=f'Expected Download: {num_rows}')
            canvas.itemconfigure(showText, text='Process Started...')
            canvas.update()
            folder_ext = str(round(time.time()))
            i = 0
            j = 0
            progress.place(x=entry_placement_x, y=405)
            progress.set(i)
            #Save to Excel
            chem = Workbook()
            chems = chem.active
            if chems.max_row == 1 and chems.max_column == 1:
                chems.append(["CID", "Chemical Name"])
            for cell in worksheet[column]:
                val = str(cell.value).strip()
                
                if not "IMPHY" in val:
                    base_url = "https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound"
                    chem_endpoint = f"{base_url}/cid/{val}/synonyms/json"
                    response = requests.get(chem_endpoint)
                    if response.status_code == 200:
                        response_list = response.json()
                        #chemical_name = response_list["PropertyTable"]["Properties"][0]["IUPACName"]
                        chemical_name = response_list["InformationList"]["Information"][0]["Synonym"][0]
                        chems.append([val, chemical_name])
                    else:
                        j += 1
                        canvas.itemconfigure(showText, text=f'Failed {j}')
                        canvas.update()
                        chemical_name = ""
                        chems.append([val, chemical_name])
                        with open(f"{working_dir}/failed_chemical_names_{folder_ext}.txt", "a") as file:
                            file.write(str(val)+'\n')
                        continue
                elif "IMPHY" in val:
                    url = f'https://cb.imsc.res.in/imppat/phytochemical-detailedpage/{val}'
                    roo = requests.get(url)
                    if roo.status_code == 200:
                        tree = html.fromstring(roo.content)
                        xpath_query = "//strong[text()='Phytochemical name:']/following-sibling::text()"
                        result = tree.xpath(xpath_query)
                        result2 = result[0].strip()
                        chems.append([val, result2])
                    else:
                        j += 1
                        canvas.itemconfigure(showText, text=f'Failed {j}')
                        canvas.update()
                        chemical_name = ""
                        chems.append([val, chemical_name])
                        with open(f"{working_dir}/failed_chemical_names_{folder_ext}.txt", "a") as file:
                            file.write(str(val)+'\n')
                        continue
                i +=1
                p = i/num_rows
                progress.set(p)
                canvas.itemconfigure(showText, text=f'{i} Chemical Names written')
                canvas.update()
                chem.save(f"{working_dir}/Chemical_names_{folder_ext}.xlsx")
            canvas.itemconfigure(showText, text=f'Write Completed {i} Chemical Names & failed {j}')
            if operating == 'Windows':
                os.startfile(working_dir)
            elif operating =='Linux':
                subprocess.Popen(['xdg-open', working_dir])
            else:pass
        except Exception as e:
            exception_error(e)
    def uniprot_chemical_names_download():
        try:
            sheet = entry_1.get()
            column = entry_2.get()
            worksheet = workbook[sheet]
            num_rows = worksheet.max_row
            canvas.itemconfigure(showText2, text=f'Expected Download: {num_rows}')
            canvas.itemconfigure(showText, text='Process Started...')
            canvas.update()
            folder_ext = str(round(time.time()))
            i = 0
            j = 0
            progress.place(x=entry_placement_x, y=405)
            progress.set(i)
            #Save to Excel
            chem = Workbook()
            chems = chem.active
            if chems.max_row == 1 and chems.max_column == 1:
                chems.append(["Uniprot ID", "Short Name"])
            for cell in worksheet[column]:
                val = str(cell.value).strip()
                
                
                uniprot_url = f"https://www.uniprot.org/uniprotkb/{val}/entry"
                response = requests.get(uniprot_url)
                if response.status_code == 200:
                    response_list = response.json()
                    #chemical_name = response_list["PropertyTable"]["Properties"][0]["IUPACName"]
                    chemical_name = response_list["InformationList"]["Information"][0]["Synonym"][0]
                    chems.append([val, chemical_name])
                else:
                    j += 1
                    canvas.itemconfigure(showText, text=f'Failed {j}')
                    canvas.update()
                    chemical_name = ""
                    chems.append([val, chemical_name])
                    with open(f"{working_dir}/failed_chemical_names_{folder_ext}.txt", "a") as file:
                        file.write(str(val)+'\n')
                    continue

                i +=1
                p = i/num_rows
                progress.set(p)
                canvas.itemconfigure(showText, text=f'{i} Chemical Names written')
                canvas.update()
                chem.save(f"{working_dir}/Chemical_names_{folder_ext}.xlsx")
            canvas.itemconfigure(showText, text=f'Write Completed {i} Chemical Names & failed {j}')
            if operating == 'Windows':
                os.startfile(working_dir)
            elif operating =='Linux':
                subprocess.Popen(['xdg-open', working_dir])
            else:pass
        except Exception as e:
            exception_error(e)
    #####=====================end main app

###===================  Start Check Activation   ================================================================================
'''
def check_file():
    #new config with env
    config = dotenv_values(ACTIVATION_FILE)
    config["SABBIR_KEY"] = "SABBIR"
    config["COLOR_THEME"] = "Light"
    config["COLOR_BG"] = "#3A7FF6"
    with open(ACTIVATION_FILE, "w") as f:
        for key, value in config.items():
            f.write(f"{key}={value}\n")  
    #end new config
'''
def activation_details():
    #start
    def check_activation():
        entered_code = entry_2.get().strip()
        if entered_code == ACTIVATION_CODE:
            '''
            with open(ACTIVATION_FILE, "w") as f:
                f.write(ACTIVATION_CODE)
            '''
            #new config with env
            config = dotenv_values(ACTIVATION_FILE)
            config["SABBIR_KEY"] = ACTIVATION_CODE
            config["COLOR_THEME"] = "Light"
            config["COLOR_BG"] = "#3A7FF6"
            with open(ACTIVATION_FILE, "w") as f:
                for key, value in config.items():
                    f.write(f"{key}={value}\n")  
            #end new config
            canvas_s.destroy()
            entry_1.destroy()
            entry_2.destroy()
            button_1.destroy()
            mainApp()
        else:
            entry_2.delete(0, 'end')
            entry_2.insert(0, 'Invalid Licence. Please try again.')
    #end
    #COLOR_BG = "#3A7FF6"
    #check_activation()
    config = dotenv_values(ACTIVATION_FILE)
    COLOR_BG = config.get("COLOR_BG", "#3A7FF6")
    COLOR_THEME = config.get("COLOR_THEME", "Light")
    customtkinter.set_appearance_mode(COLOR_THEME)

    canvas_s = Canvas(window,bg = COLOR_BG,height = 520,width = 860,bd = 0,highlightthickness = 0,relief = "ridge")
    canvas_s.place(x = 0, y = 0)
    canvas_s.create_rectangle(431,0,860,520,fill="#FFFFFF",outline="")
    canvas_s.create_text(40,68,anchor="nw",text=app_title,fill="#FCFCFC",font=(foo, -24))
    canvas_s.create_rectangle(40,110,120,115,fill="#FCFCFC",outline="")
    canvas_s.create_text(40,132,anchor="nw",text=app_description,fill="#FCFCFC",font=(foo, -24))
    ver = canvas_s.create_text(40,380,anchor="nw",text=app_version,fill="#FCFCFC",font=(foo, -14))
    canvas_s.tag_bind(ver, "<Button-1>", lambda e: callback("https://github.com/sabbir-21/SDF-Protein-CADD"))
    credit = canvas_s.create_text(40,407,anchor="nw",text="Developed by: SABBIR AHMED",fill="#FCFCFC",font=(foo, -20))
    canvas_s.tag_bind(credit, "<Button-1>", lambda e: open_popup("Developer Info",app_dev_about))
    canvas_s.tag_bind(credit, "<Button>", lambda e: open_popup("Developer Info",app_dev_about))
    link = canvas_s.create_text(70,446,anchor="nw",text=app_dev_url,fill="#FFFFFF",font=(foo, -15))
    canvas_s.tag_bind(link, "<Button-1>", lambda e: callback(app_dev_url))
    canvas_s.create_text(482,68,anchor="nw",text="Enter Your Licence Key",fill="#505485",font=(foo, -24))
    canvas_s.create_text(482,120,anchor="nw",text="Send the Device ID to developer to get licence Key",fill="#505485",font=(foo, 13 * -1))
    canvas_s.create_text(entry_placement_x,160,anchor="nw",text="Your Device ID",fill="#505485",font=(foo, -13))
    #entry_1 = Entry(bd=0,bg="#F1F1F1",fg="#000716",highlightthickness=0)
    entry_1 = customtkinter.CTkEntry(master=window,width=324,height=44, border_color="#000000", border_width=1, text_color="#000000")
    entry_1.place(x=entry_placement_x,y=179)
    
    if operating == 'Windows':
        ID = os.getenv('COMPUTERNAME')+'_'+os.getenv('UserName')
    elif operating =='Linux':
        ID = socket.gethostname()+'_'+os.getlogin()
    else:pass
    entry_1.insert(0, ID)
    canvas_s.create_text(entry_placement_x,266,anchor="nw",text="Licence Key",fill="#505485",font=(foo, -13))
    #entry_2 = Entry(bd=0,bg="#F1F1F1",fg="#000716",highlightthickness=0)
    entry_2 = customtkinter.CTkEntry(master=window,width=324,height=44, border_color="#000000", border_width=1, text_color="#000000")
    entry_2.place(x=entry_placement_x,y=286)
    button_1 = customtkinter.CTkButton(master=window, text="Activate",command=lambda: check_activation(), fg_color=COLOR_BG, hover_color="#E44982", font=(foo, 12),width=146,height=36)
    #button_1 = Button(text='', fg='white', bg=COLOR_BG, bd=0,borderwidth=0,highlightthickness=0,command=lambda: check_activation(),relief="flat")
    button_1.place(x=button_placement_x,y=392)
    def copy_text():
        selected_text = entry_1.get()
        canvas_s.clipboard_clear()
        canvas_s.clipboard_append(selected_text)
    context_menu = Menu(canvas_s, tearoff=0)
    context_menu.add_command(label="Copy Device ID", command=copy_text)
    def show_context_menu(event):
        context_menu.post(event.x_root, event.y_root)
    entry_1.bind("<Button-3>", show_context_menu)

if os.path.exists(ACTIVATION_FILE):
    #load_dotenv(ACTIVATION_FILE)
    config = dotenv_values(ACTIVATION_FILE)
    #SECRET_KEY = os.environ.get("SABBIR_KEY")
    SECRET_KEY = config.get("SABBIR_KEY")
    COLOR_BG = config.get("COLOR_BG", "#3A7FF6")
    COLOR_THEME = config.get("COLOR_THEME", "Light")
    customtkinter.set_appearance_mode(COLOR_THEME)
    if SECRET_KEY==ACTIVATION_CODE:
        #mainApp()
        if remaining.days<0:
            open_popup("Licence Info", f"Licence Expired, Please renew your licence")
            exit()
        else:
            mainApp()
    else:
        activation_details()
else:
    activation_details()
###===================== End Check Activation   ===========================

window.mainloop()
