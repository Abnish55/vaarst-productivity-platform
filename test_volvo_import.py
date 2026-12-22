import unittest
from io import BytesIO
from datetime import datetime
from openpyxl import Workbook
from volvo_core import workbook_preview, load_mapped, load_volvo, analyse

class ImportTests(unittest.TestCase):
    def test_generic_columns_and_machine_filter(self):
        wb=Workbook(); ws=wb.active; ws.title='Measurements'
        ws.append(['Machine ID','Motor RPM','Engine Load %','Recorded At'])
        ws.append([162,0,0,'2026-10-28 09:10:41'])
        ws.append([162,0,0,'2026-10-28 09:52:52'])
        ws.append([162,1746,34,'2026-10-28 09:53:52'])
        ws.append([163,1500,45,'2026-10-28 09:53:52'])
        f=BytesIO();wb.save(f)
        preview=workbook_preview(f.getvalue())[0]
        self.assertEqual(preview['guesses']['rpm'],'Motor RPM')
        self.assertEqual(preview['guesses']['engine_load'],'Engine Load %')
        rows,bad=load_mapped(f.getvalue(),{'sheet':'Measurements','header_row':1,'vehicle':0,'vehicle_value':'162','rpm':1,'engine_load':2,'timestamp':3})
        self.assertEqual((len(rows),bad),(3,0))
        _, daily=analyse(rows)
        self.assertEqual(daily[datetime(2026,10,28).date()]['Machine Off'],42*60+11)
    def test_date_separate_and_no_overnight(self):
        wb=Workbook();ws=wb.active;ws.title='Data'
        ws.append(['Time Denmark','Engine Load','Date Denmark','RPM'])
        ws.append(['14:00:00',0,'2026-10-01',0]);ws.append(['15:00:00',0,'2026-10-01',0])
        ws.append(['08:00:00',0,'2026-10-02',0]);ws.append(['09:00:00',0,'2026-10-02',0])
        f=BytesIO();wb.save(f)
        m=workbook_preview(f.getvalue())[0]
        self.assertEqual(m['guesses']['date'],'Date Denmark')
        rows,_=load_mapped(f.getvalue(),{'sheet':'Data','header_row':1,'rpm':3,'engine_load':1,'date':2,'time':0})
        _,daily=analyse(rows)
        self.assertEqual(sum(d['Machine Off'] for d in daily.values()),7200)

if __name__=='__main__':unittest.main()
