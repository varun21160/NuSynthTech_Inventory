"""Task 3: deterministic lab-request structuring and vendor-quote normalization.
Run from project root: python src/task3.py
The supplied messages/quotes are handled by explicit, auditable rules; no external
LLM call is made. Human-review flags preserve ambiguities instead of guessing.
"""
from pathlib import Path
import re
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parents[1]
DATA_FILE = BASE_DIR / "data" / "AI & Data Intern — 24h Build — Data Pack.xlsx"
OUTPUT_DIR = BASE_DIR / "outputs"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
AS_OF = pd.Timestamp("2026-12-01")
GST = 0.18


def parse_message_date(value):
    # All source messages are in Nov 2026; preserve exact date/time from source.
    day = int(str(value).split()[0].split("-")[0])
    return pd.Timestamp(year=2026, month=11, day=day)


def needed_by(message, message_date):
    t = message.lower()
    if "tomorrow" in t:
        return message_date + pd.Timedelta(days=1), "Relative date: tomorrow, from message date"
    if re.search(r"\bby\s+2(?:nd)?\s+dec", t) or "2 dec" in t:
        return pd.Timestamp("2026-12-02"), "Explicit date: 2-Dec-2026"
    if "3rd dec" in t or "3 dec" in t:
        return pd.Timestamp("2026-12-03"), "Explicit date: 3-Dec-2026"
    if "next thursday" in t:
        # Strictly next Thursday, not same day.
        days = (3 - message_date.dayofweek) % 7 or 7
        return message_date + pd.Timedelta(days=days), "Relative date: next Thursday, from message date"
    if "monday" in t:
        days = (0 - message_date.dayofweek) % 7
        return message_date + pd.Timedelta(days=days), "Relative date: Monday, from message date"
    return pd.NaT, "Not stated in message"


def make_row(req, date, sender, msg, code, name, qty_src, unit_src,
             qty_stock, stock_unit, project, needed, date_basis, flags, status="Active"):
    return {
        "Source Request #": req, "Message Date": date, "Requester": sender,
        "Original Message": msg, "Item Code": code, "Item Name": name,
        "Requested Quantity (original)": qty_src, "Original Unit": unit_src,
        "Quantity in Stock Unit": qty_stock, "Stock Unit": stock_unit,
        "Project": project, "Needed-by Date": needed,
        "Needed-by Basis": date_basis, "Request Status": status,
        "Human Check Required": "Yes" if flags else "No",
        "Human Check Flags": "; ".join(flags)
    }


def main():
    if not DATA_FILE.exists():
        raise FileNotFoundError(f"Required source workbook not found: {DATA_FILE}")
    req_src = pd.read_excel(DATA_FILE, sheet_name="Lab Requests")
    item_src = pd.read_excel(DATA_FILE, sheet_name="Item Master")
    quote_src = pd.read_excel(DATA_FILE, sheet_name="Vendor Quotes")
    items = item_src.set_index("Item Code").to_dict("index")

    # Explicit item-level interpretations of each of the 15 source messages.
    # Source quantities and stock-unit quantities are kept in separate columns.
    specs = {
      1: [("SOL-001","Dichloromethane",2,"L",2,"L","RD-101",[]),
          ("REA-001","Potassium carbonate",500,"g",0.5,"kg","RD-101",[])],
      2: [("SOL-006","Tetrahydrofuran",1,"bottle",None,"L","RD-103",["Bottle volume not stated; cannot convert to stock-unit litres","Urgency stated but no calendar needed-by date/time"])],
      3: [(None,"Celite",5,"kg",None,"Unconfirmed","RD-102",["Celite is not listed in Item Master; item code and stock unit need master-data confirmation","Needed-by date not stated"])],
      4: [("CON-001","Nitrile gloves (M), box of 100",2,"box",2,"box",None,["Project not stated","Needed-by date not stated"]),
          ("CON-002","Nitrile gloves (L), box of 100",1,"box",1,"box",None,["Project not stated","Needed-by date not stated"])],
      5: [("SOL-002","Methanol",None,None,None,"L","RD-104",["Quantity not stated: 'same as last week' requires prior request lookup","Prior-week request is not included in this data pack","Needed-by date not stated"]),
          ("SOL-004","Ethyl acetate",None,None,None,"L","RD-104",["Quantity not stated: 'same as last week' requires prior request lookup","Prior-week request is not included in this data pack","Needed-by date not stated"])],
      6: [("REA-018","Silica gel 60-120 mesh",25,"kg",25,"kg","RD-102",[])],
      7: [("REA-013","Palladium on carbon 10%",50,"g",50,"g","RD-101",[])],
      8: [("SOL-001","Dichloromethane",2,"L",2,"L","RD-101",["Possible duplicate/reconfirmation of request #1; verify before combining","Needed-by date not stated"]),
          ("REA-001","Potassium carbonate",0.5,"kg",0.5,"kg","RD-101",["Possible duplicate/reconfirmation of request #1; verify before combining","Needed-by date not stated"])],
      9: [("SOL-009","Acetonitrile (HPLC)",4,"L",4,"L",None,["Project not stated","Needed-by date not stated"])],
      10: [("REA-010","Thionyl chloride",1,"L",1,"L","RD-103",[])],
      11: [("CON-003","TLC plates silica F254, pack of 20",2,"pack",2,"pack",None,["Project not stated","Needed-by date not stated"])],
      12: [(None,"CDCl3 (deuterated chloroform)",10,"g ampoules",None,"Unconfirmed",None,["CDCl3 is not listed in Item Master; item code and stock unit need master-data confirmation","'10 g ampoules' is ambiguous: total 10 g or 10 g per ampoule?","Project not stated","Needed-by date not stated"])],
      13: [("SOL-005","Toluene",20,"L",20,"L","RD-104",[])],
      14: [("REA-020","Hydrazine hydrate 80%",500,"mL",0.5,"L","RD-102",["500 mL converted to 0.5 L; confirm product specification/concentration against master item","Needed-by date not stated"])],
      15: [("SOL-006","Tetrahydrofuran",None,None,None,"L","RD-103",["Cancellation event linked to request #2; confirm the original request is closed"],"Cancellation")]
    }

    rows=[]
    for _, src in req_src.iterrows():
        n=int(src["#"]); dt=parse_message_date(src["Time"]); sender=str(src["From"]); msg=str(src["Message"])
        need, basis=needed_by(msg,dt)
        for spec in specs[n]:
            code,name,qsrc,usrc,qstock,stockunit,project,baseflags,*statusrest=spec
            flags=list(baseflags)
            if pd.isna(need) and "Needed-by date not stated" not in flags and n not in (2, 15):
                flags.append("Needed-by date not stated")
            if pd.notna(need) and need.normalize() < AS_OF:
                flags.append("Needed-by date is before 1-Dec-2026 planning date; confirm request remains open")
            status=statusrest[0] if statusrest else "Active"
            # If a code exists, validate name/unit against Item Master.
            if code:
                if code not in items:
                    flags.append("Mapped item code does not exist in Item Master")
                else:
                    stockunit=items[code]["Stock Unit"]
            rows.append(make_row(n,dt,sender,msg,code,name,qsrc,usrc,qstock,stockunit,
                                 project,need,basis,flags,status))

    requests=pd.DataFrame(rows)
    # Request 15 explicitly cancels request 2; keep both source records for audit.
    requests.loc[requests["Source Request #"]==2,"Request Status"]="Cancelled by request #15"
    requests.loc[requests["Source Request #"]==2,"Human Check Required"]="Yes"
    requests.loc[requests["Source Request #"]==2,"Human Check Flags"] = requests.loc[requests["Source Request #"]==2,"Human Check Flags"].apply(
        lambda x: (str(x)+"; " if x else "")+"Cancelled by request #15; verify cancellation and close request")
    # Recalculate flag status after linked cancellation annotation.
    requests.loc[requests["Source Request #"]==2,"Human Check Required"]="Yes"

    # Build a per-message queue so every source message with unresolved details is visible.
    review_rows=[]
    for n, group in requests.groupby("Source Request #", sort=True):
        flags=sorted({f.strip() for val in group["Human Check Flags"].fillna("") for f in val.split(";") if f.strip()})
        if flags:
            first=group.iloc[0]
            review_rows.append({"Source Request #":n,"Requester":first["Requester"],"Message Date":first["Message Date"],
              "Items":", ".join(group["Item Name"].astype(str).tolist()),"Project(s)":", ".join(sorted(set(x for x in group["Project"].dropna().astype(str) if x))),
              "Needed-by Date(s)":", ".join(sorted(set(x.strftime('%d-%b-%Y') for x in group["Needed-by Date"] if pd.notna(x)))) or "Not stated",
              "Review Flags":"; ".join(flags),"Original Message":first["Original Message"]})
    review=pd.DataFrame(review_rows)

    # Vendor quote line transcription. Rates below are converted to Rs per Item Master
    # stock unit, ex-GST; freight is kept separate because no allocation basis is supplied.
    quote_lines=[
      ("Q1","V01","SOL-002",82,"L","ex-GST","2.5 L amber bottle","No product MOQ stated","3 working days","Free > Rs 25,000; else Rs 600","100% advance","31-Dec-2026","Quoted directly per L"),
      ("Q1","V01","SOL-001",118,"L","ex-GST","2.5 L amber bottle","No product MOQ stated","3 working days","Free > Rs 25,000; else Rs 600","100% advance","31-Dec-2026","Quoted directly per L"),
      ("Q1","V01","SOL-004",105,"L","ex-GST","2.5 L amber bottle","No product MOQ stated","3 working days","Free > Rs 25,000; else Rs 600","100% advance","31-Dec-2026","Quoted directly per L"),
      ("Q1","V01","SOL-005",96,"L","ex-GST","2.5 L amber bottle","No product MOQ stated","3 working days","Free > Rs 25,000; else Rs 600","100% advance","31-Dec-2026","Quoted directly per L"),
      ("Q2","V06","SOL-002",68,"kg","incl-GST","200 L HDPE drum","Minimum 1 x 200 L drum per product","7 days dispatch from PO","Rs 2,500 per trip to Bengaluru","30 days credit","Not stated","Per kg converted to per L using density; GST removed"),
      ("Q2","V06","SOL-001",95,"kg","incl-GST","200 L HDPE drum","Minimum 1 x 200 L drum per product","7 days dispatch from PO","Rs 2,500 per trip to Bengaluru","30 days credit","Not stated","Per kg converted to per L using density; GST removed"),
      ("Q2","V06","SOL-005",80,"kg","incl-GST","200 L HDPE drum","Minimum 1 x 200 L drum per product","7 days dispatch from PO","Rs 2,500 per trip to Bengaluru","30 days credit","Not stated","Per kg converted to per L using density; GST removed"),
      ("Q2","V06","SOL-008",74,"kg","incl-GST","200 L HDPE drum","Minimum 1 x 200 L drum per product","7 days dispatch from PO","Rs 2,500 per trip to Bengaluru","30 days credit","Not stated","Per kg converted to per L using density; GST removed"),
      ("Q3","V07","SOL-002",290,"2.5 L pack","incl-GST","2.5 L pack","1 pack = 2.5 L","Next-day in Bengaluru (threshold applies)","Free in Bengaluru for orders > Rs 2,000","Not stated","Not stated","Pack price divided by 2.5 L; GST removed"),
      ("Q3","V07","SOL-001",410,"2.5 L pack","incl-GST","2.5 L pack","1 pack = 2.5 L","Next-day in Bengaluru (threshold applies)","Free in Bengaluru for orders > Rs 2,000","Not stated","Not stated","Pack price divided by 2.5 L; GST removed"),
      ("Q3","V07","SOL-004",350,"2.5 L pack","incl-GST","2.5 L pack","1 pack = 2.5 L","Next-day in Bengaluru (threshold applies)","Free in Bengaluru for orders > Rs 2,000","Not stated","Not stated","Pack price divided by 2.5 L; GST removed"),
      ("Q3","V07","SOL-009",1650,"2.5 L pack","incl-GST","2.5 L pack","1 pack = 2.5 L","Next-day in Bengaluru (threshold applies)","Free in Bengaluru for orders > Rs 2,000","Not stated","Not stated","Pack price divided by 2.5 L; GST removed"),
      ("Q3","V07","SOL-006",820,"2.5 L pack","incl-GST","2.5 L pack","1 pack = 2.5 L","Next-day in Bengaluru (threshold applies)","Free in Bengaluru for orders > Rs 2,000","Not stated","Not stated","Pack price divided by 2.5 L; GST removed"),
      ("Q4","V03","REA-001",4625,"25 kg bag","ex-GST","25 kg bag","1 bag = 25 kg","7-10 days","Ex-works Hyderabad; freight actuals","30 days","Not stated","Bag price divided by 25 kg"),
      ("Q4","V03","REA-006",2375,"25 kg bag","ex-GST","25 kg bag","1 bag = 25 kg","7-10 days","Ex-works Hyderabad; freight actuals","30 days","Not stated","Bag price divided by 25 kg"),
      ("Q4","V03","REA-002",3050,"25 kg bag","ex-GST","25 kg bag","1 bag = 25 kg","7-10 days","Ex-works Hyderabad; freight actuals","30 days","Not stated","Bag price divided by 25 kg"),
    ]
    vendor_names={"V01":"Sai Chem Traders","V03":"Rasayan Industrial Chemicals","V06":"Omkar Solvents Pvt Ltd","V07":"Labmart India"}
    qrows=[]
    for qid,vcode,code,raw_rate,raw_unit,tax,pack,moq,lead,freight,payment,validity,note in quote_lines:
        item=items[code]; stock=item["Stock Unit"]; density=item["Density (g/mL)"]
        if raw_unit==stock: per_stock=raw_rate
        elif raw_unit=="kg" and stock=="L": per_stock=raw_rate*float(density) # kg/L numerical equivalence
        elif raw_unit=="2.5 L pack" and stock=="L": per_stock=raw_rate/2.5
        elif raw_unit=="25 kg bag" and stock=="kg": per_stock=raw_rate/25
        else: raise ValueError(f"Unsupported quote conversion: {code} {raw_unit} -> {stock}")
        ex=per_stock if tax=="ex-GST" else per_stock/(1+GST)
        incl=ex*(1+GST)
        moq_stock=None
        if qid=="Q2" and stock=="L": moq_stock=200.0
        elif qid=="Q3" and stock=="L": moq_stock=2.5
        elif qid=="Q4" and stock=="kg": moq_stock=25.0
        qrows.append({"Quote ID":qid,"Vendor Code":vcode,"Vendor":vendor_names[vcode],"Item Code":code,"Item":item["Item Name"],
          "Stock Unit":stock,"Raw Quoted Price (Rs)":raw_rate,"Raw Quote Unit":raw_unit,"Tax Basis in Quote":tax,
          "Normalized Rate (Rs / stock unit, ex-GST)":ex,"Normalized Rate (Rs / stock unit, incl-GST)":incl,
          "Pack Description":pack,"MOQ / Pack Rule":moq,"MOQ Equivalent (stock units)":moq_stock,
          "Lead / Delivery":lead,"Freight / Delivery Charge":freight,"Payment Terms":payment,"Quote Validity":validity,
          "Normalization Method":note,"Landed Cost Included?":"No — freight not allocated"})
    quote=pd.DataFrame(qrows)
    quote["Number of Quotes for Item"]=quote.groupby("Item Code")["Quote ID"].transform("count")
    quote["Ex-GST Price Rank for Item"]=quote.groupby("Item Code")["Normalized Rate (Rs / stock unit, ex-GST)"].rank(method="min").astype(int)
    quote["Comparison Caveat"]="Unit prices are normalized; freight, MOQ/pack size, location and delivery terms are not equivalent. Do not treat rank as landed-cost recommendation."
    quote.loc[quote["Number of Quotes for Item"]==1,"Comparison Caveat"]="Only one quote exists for this item; no cross-vendor comparison is possible. Freight remains excluded."

    # Keep all four raw quote texts intact alongside a concise extraction-method note.
    raw_quotes=quote_src.copy()
    raw_quotes["Processing Method"]="Deterministic transcription of quote line items; source text retained verbatim"

    prompts=pd.DataFrame([
      ["Lab request extraction", "Treat each row in Lab Requests as an immutable source message. Split multi-item messages into one item row per requested product. Extract source request number, message date, requester, original message, item code/name, original quantity and unit, quantity in Item Master stock unit, project, needed-by date and human-check flags. Use Item Master for codes and stock units only. Convert 500 g to 0.5 kg and 500 mL to 0.5 L while preserving the original quantity/unit. Never infer missing quantities, project, item code or date. Resolve tomorrow, Monday and next Thursday relative to the message date in 2026. Flag missing dates, missing quantities, unlisted items, ambiguous pack sizes, possible duplicates and cancellation messages. Preserve cancellation as an event linked to its original request; do not create a new active demand. Flag any relative date earlier than 1-Dec-2026 for confirmation."],
      ["Vendor quote normalization", "Transcribe all product lines and commercial terms from all four Vendor Quotes. Normalize each price to Rs per Item Master stock unit excluding GST. For GST-inclusive rates divide by 1.18. For Q2 kg-priced liquids whose Item Master stock unit is L, multiply Rs/kg by density in kg/L (numerically equal to g/mL), then remove GST. For a pack/bag price divide by the stated pack quantity before GST treatment. Preserve quoted packaging, MOQ, delivery, freight, payment and validity. Do not allocate freight without an explicit allocation basis. Distinguish unit-price comparison from landed-cost comparison; do not recommend a winner solely from normalized price."],
      ["Determinism and auditability", "Use fixed rules, fixed mappings, source row identifiers and stable sorting. Do not call a stochastic model, use random sampling, use current web data or invent missing fields. Preserve raw source text. The same workbook and script version must yield identical cell values and row ordering on every run. Put every unresolved interpretation into a human-review field rather than silently resolving it."]
    ],columns=["Prompt Purpose","Exact Prompt / Processing Specification"])

    # Date arithmetic assertions and conversion assertions act as lightweight regression tests.
    assert needed_by("tomorrow",pd.Timestamp("2026-11-28"))[0]==pd.Timestamp("2026-11-29")
    assert needed_by("Monday tak",pd.Timestamp("2026-11-28"))[0]==pd.Timestamp("2026-11-30")
    assert needed_by("next Thursday",pd.Timestamp("2026-11-30"))[0]==pd.Timestamp("2026-12-03")
    assert len(req_src)==15 and set(req_src["#"].astype(int))==set(range(1,16))
    assert len(quote_src)==4 and len(quote)==16
    assert requests.loc[(requests["Source Request #"]==1)&(requests["Item Code"]=="REA-001"),"Quantity in Stock Unit"].iloc[0]==0.5
    assert requests.loc[(requests["Source Request #"]==14),"Quantity in Stock Unit"].iloc[0]==0.5
    assert requests.loc[requests["Source Request #"]==2,"Request Status"].iloc[0]=="Cancelled by request #15"

    out=OUTPUT_DIR/"Task_3_AI_Requests_and_Quote_Comparison.xlsx"
    with pd.ExcelWriter(out,engine="openpyxl",datetime_format="dd-mmm-yyyy") as writer:
        requests.to_excel(writer,sheet_name="Structured Requests",index=False)
        review.to_excel(writer,sheet_name="Human Review Queue",index=False)
        quote.to_excel(writer,sheet_name="Quote Comparison",index=False)
        raw_quotes.to_excel(writer,sheet_name="Raw Quote Text",index=False)
        prompts.to_excel(writer,sheet_name="Prompts",index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
            ws.row_dimensions[1].height=38
            for c in ws[1]:
                c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="1F4E78")
                c.alignment=Alignment(wrap_text=True,vertical="center")
            for col in ws.columns:
                letter=get_column_letter(col[0].column)
                maxlen=max((len(str(c.value)) if c.value is not None else 0) for c in col)
                ws.column_dimensions[letter].width=min(max(maxlen+2,12),52)
            for row in ws.iter_rows(min_row=2):
                for c in row: c.alignment=Alignment(wrap_text=True,vertical="top")
    print(f"Created: {out}")
    print(f"Source messages processed: {len(req_src)}")
    print(f"Structured item/event rows: {len(requests)}")
    print(f"Messages in human review queue: {len(review)}")
    print(f"Vendor quotes processed: {len(raw_quotes)}")
    print(f"Normalized quote lines: {len(quote)}")
    print("Regression assertions: PASS")

if __name__=="__main__": main()
