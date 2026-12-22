import unittest
from pathlib import Path
import pandas as pd
from hydrema_core import *

ROOT=Path(__file__).parent
class CoreTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.df=read_telemetry(ROOT/'hydrema_data/vaarst_telemetry.xlsx')
        cls.ref=load_verified_cycles(ROOT/'hydrema_data/verified_188_cycles.csv')

    def test_uploaded_audit_workbook_reads_coordinates_and_188_cycles(self):
        audit=ROOT/'hydrema_data'/'audit_test_file.xlsx'
        if not audit.exists():
            self.skipTest('External audit workbook supplied separately for this test')
        records=read_telemetry(audit)
        self.assertEqual(len(records),3377)
        self.assertTrue(records.lat.notna().any())
        self.assertTrue(records.lon.notna().any())
        embedded=load_embedded_audited_cycles(audit.read_bytes(),audit.name)
        self.assertIsNotNone(embedded)
        self.assertEqual(len(join_verified_cycles(records,embedded)),188)

    def test_exact_reference_match(self):
        self.assertEqual(len(self.df),3377)
        self.assertEqual(len(self.ref),188)
        self.assertEqual(len(join_verified_cycles(self.df,self.ref)),188)

    def test_all_state_totals(self):
        iv=classify_intervals(self.df)
        totals=iv[list(TIME_CATEGORIES)].sum()
        self.assertEqual(totals['Working'],58704.5)
        self.assertEqual(totals['Stationary'],49088.0)
        self.assertEqual(totals['Engine Off'],54138.5)
        self.assertEqual(totals['Machine Off'],537305.0)
        self.assertEqual(totals['Uncertain'],1040)
        self.assertEqual(int(totals.sum()),700276)

    def test_cycle_totals(self):
        t,iv=by_cycle_intervals(self.df,self.ref)
        totals=t[list(TIME_CATEGORIES)].sum()
        self.assertEqual(len(t),188)
        self.assertEqual(totals['Working'],49461.5)
        self.assertEqual(totals['Stationary'],24141.0)
        self.assertEqual(totals['Engine Off'],14503.5)
        self.assertEqual(totals['Machine Off'],35012.0)
        self.assertEqual(totals['Uncertain'],79)
        self.assertEqual(int(totals.sum()),123197)

    def test_zones(self):
        zones=parse_zones(ROOT/'hydrema_data/vaarst_zones.kml')
        self.assertTrue({'Excavation','Dumping','Hauling','Parking'}.issubset(zones))

    def test_off_to_on_midpoint(self):
        mini=pd.DataFrame({'timestamp':pd.to_datetime(['2026-10-28 10:00:00','2026-10-28 10:01:00']),
          'date':['2026-10-28']*2,'rpm':[0,1200],'speed_used':[0,7],'state':['Engine Off','Working']})
        iv=classify_intervals(mini)
        self.assertEqual(iv.iloc[0]['Engine Off'],30.)
        self.assertEqual(iv.iloc[0]['Working'],30.)
        self.assertEqual(iv.iloc[0]['Machine Off'],0.)

    def test_isolated_working_reading_kept_by_midpoint(self):
        mini=pd.DataFrame({'timestamp':pd.to_datetime(['2026-09-17 10:37:10','2026-09-17 10:38:10','2026-09-17 10:39:06']),
          'date':['2026-09-17']*3,'rpm':[0,1394,0],'speed_used':[0,15,0],'state':['Engine Off','Working','Engine Off']})
        iv=classify_intervals(mini)
        self.assertEqual(iv.Working.sum(),58.)
        self.assertEqual(iv['Engine Off'].sum(),58.)

    def test_long_gap_remains_machine_off(self):
        mini=pd.DataFrame({'timestamp':pd.to_datetime(['2026-11-03 15:37:02','2026-11-03 15:42:15']),
          'date':['2026-11-03']*2,'rpm':[0,130],'speed_used':[0,0],'state':['Engine Off','Stationary']})
        iv=classify_intervals(mini)
        self.assertEqual(iv['Machine Off'].sum(),313.)

if __name__=='__main__':unittest.main()
