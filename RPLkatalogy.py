import sys
import os
import pywintypes
import win32com.client
import pandas as pd
import tkinter as tk
from tkinter import filedialog
from colorama import Fore, Style
import colorama
from datetime import datetime

class DualWriter:
    def __init__(self, file_handle, is_stderr=False):
        self.file_handle = file_handle
        self.is_stderr = is_stderr
        self._console = sys.__stderr__ if is_stderr else sys.__stdout__

    def write(self, text):
        self.file_handle.write(text)
        self.file_handle.flush()
        if self.is_stderr:
            text = Fore.RED + text + Style.RESET_ALL
        self._console.write(text)
        self._console.flush()

    def flush(self):
        self.file_handle.flush()
        self._console.flush()

excel_products = []
total_errors = 0
export_to_pdf = False
export_to_pptx = False

def print_error_msg(msg, slide=None):
    global total_errors
    total_errors += 1
    slide_info = ""
    if slide is not None:
        try:
            slide_info = f"(Slide {slide.SlideIndex}) "
        except:
            pass
    print(slide_info + str(msg), file=sys.stderr)

def search_string_in_tuples(search_string):
    global excel_products
    for item in excel_products:
        if item[0] == search_string:
            excel_products.remove(item)
            return item
    return ("not_found", "not_found")

def shape_of_name_exists(slide, shape_name):
    try:
        slide.Shapes(shape_name)
        return True
    except:
        return False

def edit_slide(slide):
    found_products = 0
    shapes_to_keep = []
    text_content = []
    
    for shape in slide.Shapes:
        try:
            if shape.Type == 17 or shape.Name == "ignore" or shape.Name.startswith(("Obrázek", "Picture")):
                shapes_to_keep.append(shape.Name)
                continue

            name_tuple = search_string_in_tuples(shape.Name)
            if name_tuple[0] == "not_found":
                try:
                    shape.Visible = False
                except:
                    pass
                continue

            found_products += 1
            # Kombinuj kód produktu + text
            combined_text = f"{name_tuple[0]} {name_tuple[1]}"
            text_content.append(combined_text)
            shapes_to_keep.append(shape.Name)

        except Exception as e:
            print_error_msg(f"Error processing shape '{shape.Name}': {e}", slide=slide)

    # Smaž všechny shapes, které nejsou v shapes_to_keep
    for shape in list(slide.Shapes):
        if shape.Name not in shapes_to_keep:
            try:
                shape.Delete()
            except:
                pass

    # Najdi textové pole a přidej všechny texty
    if text_content:
        for shape in slide.Shapes:
            try:
                if shape.HasTextFrame:
                    # Zkontroluj, zda to není ignorovaný shape
                    if shape.Name != "ignore" and not shape.Name.startswith(("Obrázek", "Picture")):
                        text_range = shape.TextFrame.TextRange
                        text_range.Text = "\n".join(text_content)
                        text_range.ParagraphFormat.Alignment = 3        
                        break
            except:
                pass

    return found_products > 0

def cycle_slides(presentation):
    total_slides_modified = 0
    slides_to_remove = []

    for i, slide in enumerate(presentation.Slides, start=1):
        if shape_of_name_exists(slide, "ignore_slide"):
            continue

        try:
            valid_slide = edit_slide(slide)
            if not valid_slide:
                slides_to_remove.append(i)
            else:
                total_slides_modified += 1
        except Exception as e:
            print_error_msg(f"Error editing slide {i}: {e}")
            slides_to_remove.append(i)

    for idx in reversed(slides_to_remove):
        try:
            presentation.Slides(idx).Delete()
        except Exception as e:
            print_error_msg(f"Error deleting slide {idx}: {e}")

    return total_slides_modified > 0

def make_catalog(powerpoint_filepath, save_filepath, file_name):
    global total_errors, export_to_pdf, export_to_pptx
    try:
        ppt_app = win32com.client.Dispatch("PowerPoint.Application")
        presentation = ppt_app.Presentations.Open(powerpoint_filepath)

        try:
            IsValid = cycle_slides(presentation)
        except Exception as e:
            print_error_msg(f"Error cycling slides: {e}")
            IsValid = False

        if IsValid:
            print("Saving...")
            base = file_name[:-5]
            dated = datetime.now().strftime("%d.%m.%Y")
            outname = f"{base} - UPRAVENO - {dated}"

            pdf_dir = os.path.join(save_filepath, "PDF")
            pptx_dir = os.path.join(save_filepath, "PPTX")
            os.makedirs(pdf_dir, exist_ok=True)
            os.makedirs(pptx_dir, exist_ok=True)

            if export_to_pdf:
                pdf_out = os.path.join(pdf_dir, outname + ".pdf")
                presentation.SaveAs(pdf_out, 32)
                print(Fore.GREEN + "Vytvořen PDF: " + pdf_out + Style.RESET_ALL)

            if export_to_pptx:
                pptx_out = os.path.join(pptx_dir, outname + ".pptx")
                presentation.SaveAs(pptx_out)
                print(Fore.GREEN + "Vytvořen PPTX: " + pptx_out + Style.RESET_ALL)
        else:
            print(Fore.YELLOW + f"No desired products in {file_name}" + Style.RESET_ALL)

        presentation.Close()
        ppt_app.Quit()

    except Exception as e:
        print_error_msg(f"Error: {e}")
        try:
            ppt_app.Quit()
        except:
            pass

def load_excel_data(excel_path):
    df = pd.read_excel(excel_path, engine='openpyxl')
    df.columns = [str(col).strip().lower() for col in df.columns]
    
    product_col = df.columns[0]
    text_col = df.columns[1] if len(df.columns) > 1 else None
    
    if text_col is None:
        raise ValueError("Excel musí mít alespoň 2 sloupce (produkt, text)")
    
    df = df.dropna(subset=[product_col])
    return list(df[[product_col, text_col]].itertuples(index=False, name=None))

def select_directory():
    try:
        root = tk.Tk()
        root.lift()
        root.attributes('-topmost', True)
        root.update()
        path = filedialog.askdirectory(title="Vyberte Pracovní Adresář")
        root.destroy()
        if not path:
            path = input("Zadejte adresář: ").strip()
            if not path:
                raise FileNotFoundError("❌ Nebyl vybrán žádný adresář.")
        return os.path.abspath(path)
    except:
        path = input("Zadejte adresář: ").strip()
        if not path:
            raise FileNotFoundError("❌ Nebyl vybrán žádný adresář.")
        return os.path.abspath(path)

def select_excel_file():
    try:
        root = tk.Tk()
        root.lift()
        root.attributes('-topmost', True)
        root.update()
        file_path = filedialog.askopenfilename(
            title="Vyberte Excel soubor",
            filetypes=[("Excel soubory", "*.xlsx *.xls")]
        )
        root.destroy()
        if not file_path:
            file_path = input("Zadejte cestu k Excel souboru: ").strip()
            if not file_path:
                raise FileNotFoundError("❌ Nebyl vybrán žádný Excel soubor.")
        return file_path
    except:
        file_path = input("Zadejte cestu k Excel souboru: ").strip()
        if not file_path:
            raise FileNotFoundError("❌ Nebyl vybrán žádný Excel soubor.")
        return file_path

def main():
    global total_errors, excel_products, export_to_pdf, export_to_pptx

    while True:
        print("Zadejte, jaké formáty chcete generovat:")
        print("  1) PDF")
        print("  2) PPTX")
        print("  3) PDF i PPTX")
        volba = input("Vaše volba: ").strip()
        if volba == "1":
            export_to_pdf = True
            export_to_pptx = False
            break
        elif volba == "2":
            export_to_pdf = False
            export_to_pptx = True
            break
        elif volba == "3":
            export_to_pdf = True
            export_to_pptx = True
            break
        else:
            print("Neplatná volba.\n")

    script_dir = select_directory()
    print(f"Pracovní složka: {script_dir}")

    excel_path = select_excel_file()
    print(f"Vybraný Excel: {excel_path}")

    try:
        excel_products = load_excel_data(excel_path)
    except Exception as e:
        print(f"Chyba při načítání Excelu: {e}")
        return

    pptx_dir = os.path.join(script_dir, "catalogs")
    print(f"Používám složku s PPTX: {pptx_dir}")
    save_filepath = os.path.join(script_dir, "export")
    os.makedirs(os.path.join(save_filepath, "PDF"), exist_ok=True)
    os.makedirs(os.path.join(save_filepath, "PPTX"), exist_ok=True)

    logpath = os.path.join(script_dir, "log.txt")
    logfile = open(logpath, "w", encoding="utf-8")
    dual_stdout = DualWriter(logfile, is_stderr=False)
    dual_stderr = DualWriter(logfile, is_stderr=True)
    sys.stdout = dual_stdout
    sys.stderr = dual_stderr

    colorama.init(autoreset=True)

    total_errors = 0
    print(f"\n===== Začínám zpracování =====")
    
    if not os.path.exists(pptx_dir):
        print(f"Adresář {pptx_dir} neexistuje.")
    else:
        ppt_files = [f for f in os.listdir(pptx_dir) if f.lower().endswith('.pptx')]
        pcount = len(ppt_files)
        done = 0
        
        for filename in ppt_files:
            done += 1
            print(f"\nZpracovávám: {filename} ({done}/{pcount})")
            fpath = os.path.join(pptx_dir, filename)
            make_catalog(fpath, save_filepath, filename)

    print(Fore.YELLOW + f"\nHotovo... Počet chyb: {total_errors}" + Style.RESET_ALL)
    if excel_products:
        print("Některé produkty zůstaly nevyužité:")
        for p in excel_products:
            print(f" - {p[0]}")

    colorama.deinit()
    sys.stdout = sys.__stdout__
    sys.stderr = sys.__stderr__
    logfile.close()

if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print("Chyba:", e)