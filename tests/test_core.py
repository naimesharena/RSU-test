import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from openpyxl import Workbook, load_workbook
from app.core import make_output, _extract_pdf_stock_positions, _extract_pdf_cash_events, read_holding_files

class CoreTests(unittest.TestCase):
    def test_pdf_positions_parse_statement_date_and_share_total(self):
        text=("CLIENT STATEMENT For the Period November 1- December31, 2025 Page 8 of 10\\n"
              "Security Description Quantity Share Price Total Cost Market Value Gain/(Loss)\\n"
              "QUALCOMM INC (QCOM) 152.000 $171.050 $19,207.65 $25,999.60 $6,791.95")
        position=_extract_pdf_stock_positions(text,"statement.pdf",8)
        self.assertEqual(len(position),1)
        self.assertEqual(position[0]["symbol"],"QCOM")
        self.assertEqual(position[0]["date"].isoformat(),"2025-12-31")
        self.assertEqual(position[0]["shares"],152)

    def test_pdf_activity_extracts_dividend_withholding_and_interest(self):
        text="""CLIENT STATEMENT For the Period January 1- March31, 2025 Page 7 of 8
CASH FLOW ACTIVITY BY DATE
Activity Settlement
Date Date Activity Type Description Comments Quantity Price Credits/(Debits)
1/31 Interest Income MORGAN STANLEY BANK N.A. (Period 01/01-01/31) $0.01
3/27 Qualified Dividend QUALCOMM INC 129.20
3/27 Tax Withholding QUALCOMM INC (32.30)
NET CREDITS/(DEBITS) $96.92"""
        events=_extract_pdf_cash_events(text,"statement.pdf",7,["QCOM"])
        self.assertEqual([e["kind"] for e in events],["interest","dividend","withholding"])
        self.assertEqual([e["amount"] for e in events],[0.01,129.20,-32.30])
        self.assertTrue(all(e["date"].year==2025 for e in events))
        self.assertEqual(events[1]["symbol"],"QCOM")

    def test_by_status_sellable_lot_import(self):
        with tempfile.TemporaryDirectory() as d:
            d=Path(d);wb=Workbook();ws=wb.active;ws.title="Sellable"
            ws.append(["Record Type","Symbol","Plan Type","Date Acquired","Sellable Qty."])
            ws.append(["Grant","ACME","Rest. Stock","15-AUG-2024",12])
            ws.append(["Overall Total",None,None,None,None]);wb.save(d/"holding.xlsx")
            records,issues=read_holding_files([str(d/"holding.xlsx")])
            self.assertEqual(issues,[])
            self.assertEqual(len(records),1)
            self.assertEqual(records[0]["symbol"],"ACME")
            self.assertEqual(records[0]["quantity"],12)
            self.assertEqual(records[0]["acquired"].isoformat(),"2024-08-15")

    def test_year_windows_and_independent_output_tabs(self):
        with tempfile.TemporaryDirectory() as d:
            d=Path(d)
            gl=Workbook();s=gl.active;s.title="G&L_Expanded"
            s.append(["Record Type","Symbol","Plan Type","Quantity","Date Acquired","Adjusted Cost Basis","Date Sold","Total Proceeds"])
            s.append(["Sell","ACME","ESPP",2,"01/15/2024",100,"08/15/2025",160]);gl.save(d/"gl.xlsx")
            market=Workbook();m=market.active;m.title="ACME";m.append(["Date","Close/Last","Volume","Open","High","Low"])
            m.append([datetime(2024,1,15),40,100,39,45,38]);m.append([datetime(2025,1,2),50,100,49,55,48]);m.append([datetime(2025,12,31),60,100,59,65,58]);market.save(d/"market.xlsx")
            fx=Workbook();r=fx.active;r.title="Rates";r.append(["Date","TT BUY"])
            r.append([datetime(2023,12,31),78]);r.append([datetime(2024,12,31),80]);r.append([datetime(2025,7,31),82]);r.append([datetime(2025,12,31),85]);fx.save(d/"rates.xlsx")
            result=make_output(fy_start=2025,gl_paths=[str(d/"gl.xlsx")],holding_paths=[],market_path=str(d/"market.xlsx"),market_sheets={"ACME":"ACME"},rate_path=str(d/"rates.xlsx"),rate_sheet="Rates",rate_date_col=1,rate_value_col=2,pdf_paths=[],output_path=str(d/"output.xlsx"))
            self.assertEqual(result["capital_gains"],1)
            out=load_workbook(d/"output.xlsx",data_only=True)
            self.assertEqual(out.sheetnames,["Dashboard","FA Valuation","Capital Gains","Dividend","Other Income","INR Working","Stock Transactions","PDF Extraction","Reconciliation","Tax Summary","Error Report"])
            self.assertEqual(out["Dashboard"]["B5"].value,"AY 2026-27")
            self.assertEqual(out["Capital Gains"]["M4"].value,160*82-100*78)
            self.assertEqual(out["FA Valuation"]["A4"].value,"ACME")
            self.assertEqual(out["FA Valuation"]["J4"].value,6240) # acquisition close × shares × prior month-end FX
            self.assertEqual(out["FA Valuation"]["Q4"].value,13120) # sale proceeds × prior month-end FX
            self.assertEqual(out["FA Valuation"]["W4"].value,0) # sold before calendar year-end
            self.assertEqual(out["FA Valuation"]["Y4"].value,50) # highest closing price, not intraday high
            self.assertEqual(out["FA Valuation"]["AA4"].value,80) # preceding-month-end FX for the peak date
            out.close()

if __name__=="__main__":unittest.main()
