import openpyxl as op
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from pathlib import Path
from docx import Document
import os

IN_DIR  = "in"
OUT_DIR = "out"

ELO_EXCEL   = "CARNET_G1_G2_plan_v0.27.xlsx"
ELU_EXCEL   = "CARNET_G1_G2_plan usluga_v0.8.xlsx"

ELO_SHEETS  = ["G1_ planiranje", "G2_ planiranje"]
ELU_SHEETS  = ["G1_ plan usluga", "G2_ plan usluga"]

ELO_COLS = {
    "PPZ"       : 1,
    "ELO"       : 2,
    "ID"        : 3,
    "Tip opreme": 6,
    "Ustanove"  : 7,
    "Kom."      : 8
}

ELU_COLS = {
    "PPZ"       : 1,
    "ELU"       : 2,
    "ID"        : 3,
    "Tip opreme": 5,
    "Ustanove"  : 4,
    "Kom."      : 6
}

def exportFlagsToExcel(flags, filename):
    out_dir = Path(filename).parent

    for el_type in ["ELO", "ELU"]:
        wb = Workbook()
        wb.remove(wb.active)

        # 1. Sirovi podaci po grupama (G1, G2)
        for g in ["G1", "G2"]:
            ws = wb.create_sheet(g)
            ws.append(["EL", "ID", "Tip opreme", "PPZ docx", "PPZ excel"])
            data = flags[el_type][g]
            el_list = data.get(el_type, [])
            id_list = data.get("ID", [])
            tip_list = data.get("Tip opreme", [])
            ppz_doc = data.get("PPZ docx", [])
            ppz_excel = data.get("PPZ excel", [])
            for row in zip(el_list, id_list, tip_list, ppz_doc, ppz_excel):
                ws.append(row)
            for col_idx in range(1, ws.max_column + 1):
                max_len = 0
                for row in range(1, ws.max_row + 1):
                    cell = ws.cell(row=row, column=col_idx)
                    if cell.value:
                        max_len = max(max_len, len(str(cell.value)))
                ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 2, 40)

        # 2. Matrica PPZ × Tip (matchani)
        add_ppz_tip_matrix(flags, el_type, wb)

        wb.save(out_dir / f"{el_type}_raw.xlsx")


def add_ppz_tip_matrix(flags, el_type, wb):
    # Sakupi sve tipove i PPZ vrijednosti
    all_tips = set()
    all_ppz = set()
    for g in ["G1", "G2"]:
        for tip in flags[el_type][g]["Tip opreme"]:
            if tip:
                all_tips.add(tip)
        for ppz in flags[el_type][g]["PPZ docx"]:
            if ppz:
                all_ppz.add(ppz)
        for ppz in flags[el_type][g]["PPZ excel"]:
            if ppz:
                all_ppz.add(ppz)

    # Sortiraj PPZ numerički, Tipove abecedno
    all_ppz = sorted([p for p in all_ppz if p.isdigit()], key=lambda x: int(x))
    all_tips = sorted(list(all_tips))

    ws = wb.create_sheet("PPZ_Tip_Matrix")
    ws.append([""] + all_tips)

    for ppz in all_ppz:
        row = [ppz]
        for tip in all_tips:
            cnt = 0
            for g in ["G1", "G2"]:
                for i in range(len(flags[el_type][g]["Tip opreme"])):
                    if (flags[el_type][g]["Tip opreme"][i] == tip and
                        flags[el_type][g]["PPZ docx"][i] == ppz and
                        flags[el_type][g]["PPZ excel"][i] == ppz):
                        cnt += 1
            row.append(cnt)
        ws.append(row)

    # Formatiranje širine stupaca
    for col_idx in range(1, ws.max_column + 1):
        max_len = 0
        for row in range(1, ws.max_row + 1):
            cell = ws.cell(row=row, column=col_idx)
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 2, 30)
          
def fillExcelData(excel, sheets, cols, data):
    wb = op.load_workbook(excel)
    for group in sheets:
        sheet = wb[group]
        group = group.split("_")[0]
        if group not in data:
            data[group] = {}
        
        for i in range(2, sheet.max_column + 1):
            header = str(sheet.cell(row = 2, column=i).value or "").strip()

            if header not in cols:
                continue
            
            if header not in data[group]:
                data[group][header] = []
                
            for j in range(3, sheet.max_row + 1):
                value = (sheet.cell(row = j, column = i).value or "")
                if (sheet.cell(row = j, column = 3).value or "") == "":
                    continue
                data[group][header].append(value)
                

                
def fillWordData(word, data):
    group   = word.split(" ")[0]
    ppz     = word.split(" ")[1][4]
    
    doc     = Document(IN_DIR + "/" + word)
    
    for table in doc.tables:
        el = "ELO"
        headers = [(cell.text or "").strip() for cell in table.rows[0].cells]
        if len(headers) < 5:
            continue
        if "ELU" in headers:
            el = "ELU"
        elif "ELO" in headers:
            el = "ELO"
        else:
            raise ValueError(f"{doc} ERROR: ELO/ELU")
        
        if "PPZ" not in data[el][group]:
            data[el][group]["PPZ"] = []
             
        for header in headers:
            if header not in data[el][group]:
                data[el][group][header] = []

        for row in table.rows[1:]:
            data[el][group]["PPZ"].append(ppz)
            for idx, cell in enumerate(row.cells):
                header = headers[idx]
                data[el][group][header].append(cell.text)


def compare(el_data, doc_data, flags):
    for group in ["G1", "G2"]:
        
        doc_cnt = 0
        match_cnt = 0
        h = 0
        
        lookup = {}
        headers = [h for h in doc_data[group]]
        
        el = "ELO"
        if "ELU" in headers:
            el = "ELU"
        
        print(f"\n{group} {el}")
        
        for i in range(len(el_data[group]["ID"])):
            e   = str(el_data[group][el][i]).strip()
            id  = str(el_data[group]["ID"][i]).strip()
            tip = str(el_data[group]["Tip opreme"][i]).strip()
            ppz = str(el_data[group]["PPZ"][i]).strip()   
            if 3 > len(tip.split(" - ")) > 1:
                tip = tip.split(" - ")[1]
            lookup[(e, id)]     = ppz
            lookup[(id, tip)]   = ppz

        for i in range(len(doc_data[group]["ID"])):
            e   = str(doc_data[group][el][i]).strip()
            id  = str(doc_data[group]["ID"][i]).strip()
            tip = str(doc_data[group]["Tip opreme"][i]).strip()
            ppz_doc = str(doc_data[group]["PPZ"][i]).strip()   
            if 3 > len(tip.split(" - ")) > 1:
                tip = tip.split(" - ")[1]
                
            doc_cnt += 1
            
            key = (e, id)

            if key in lookup:
                ppz_excel = lookup[key]
            elif (id, tip) in lookup:
                ppz_excel = lookup[(id, tip)]
            else:
                print(f"[NO MATCH]: {el}\t{group}\t{e}\t{id}\t{tip}")
                continue
            
            match_cnt += 1
            
            flags[group][el].append(e)
            flags[group]["ID"].append(id)
            flags[group]["Tip opreme"].append(tip)
            flags[group]["PPZ docx"].append(ppz_doc)
            flags[group]["PPZ excel"].append(ppz_excel)
            
            if ppz_doc != ppz_excel and ppz_doc != "4":
                if h == 0:
                    print("\t".join(f"{str(x)[:30]:<30}" for x in ["EL", "ID", "TIP", "PPZ DOCX", "PPZ EXCEL"]))
                    h += 1
                    
                print("\t".join(f"{str(x)[:30]:<30}" for x in [e, id, tip, ppz_doc or "-", ppz_excel or "-"]))
            
        print("[FOUND]:   ", doc_cnt)
        print("[MATCHED]: ", match_cnt)
    

def main():
    ELO_DATA = {}
    ELU_DATA = {}
    
    WORD_DATA = { "ELO" : { "G1" : {}, "G2": {} }, "ELU" : { "G1" : {}, "G2": {} } }
    
    FLAGS = { "ELO" : { 
                        "G1" : { "ELO" : [], "ID" : [], "Tip opreme" : [], "PPZ docx" : [], "PPZ excel" : [] }, 
                        "G2" : { "ELO" : [], "ID" : [], "Tip opreme" : [], "PPZ docx" : [], "PPZ excel" : [] }
                      }, 
              "ELU" : { 
                        "G1" : { "ELU" : [], "ID" : [], "Tip opreme" : [], "PPZ docx" : [], "PPZ excel" : [] }, 
                        "G2" : { "ELU" : [], "ID" : [], "Tip opreme" : [], "PPZ docx" : [], "PPZ excel" : [] }
                      }
            }
    
    fillExcelData(IN_DIR + "/" + ELO_EXCEL, ELO_SHEETS, ELO_COLS, ELO_DATA)
    fillExcelData(IN_DIR + "/" + ELU_EXCEL, ELU_SHEETS, ELU_COLS, ELU_DATA)
    
    docs = [f for f in os.listdir(IN_DIR) if f.endswith(".docx")]

    for doc in docs:
        fillWordData(doc, WORD_DATA)
        
    compare(ELO_DATA, WORD_DATA["ELO"], FLAGS["ELO"])
    compare(ELU_DATA, WORD_DATA["ELU"], FLAGS["ELU"])
    
    exportFlagsToExcel(FLAGS, OUT_DIR + "/flags.xlsx")


if __name__ == "__main__":
    main()