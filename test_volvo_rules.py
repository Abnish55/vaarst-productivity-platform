import unittest
from datetime import datetime
from volvo_core import analyse, classify, productivity_kpis

def row(t, state):return {'timestamp': datetime.fromisoformat('2026-10-28 '+t), 'state':state, 'rpm':0, 'engine_load':0}

class Rules(unittest.TestCase):
    def test_states(self):
        self.assertEqual(classify(0,0),'Engine Off')
        self.assertEqual(classify(800,10),'Idle')
        self.assertEqual(classify(1500,20),'Working')
        self.assertEqual(classify(1500,5),'Uncertain')
    def test_midpoint(self):
        _,days=analyse([row('10:10:00','Idle'),row('10:12:00','Working')],120)
        d=days[datetime(2026,10,28).date()]
        self.assertEqual(d['Idle'],60)
        self.assertEqual(d['Working'],60)
    def test_missing_gap_even_off(self):
        _,days=analyse([row('10:10:00','Engine Off'),row('10:15:00','Engine Off')],120)
        d=days[datetime(2026,10,28).date()]
        self.assertEqual(d['Machine Off'],300)
        self.assertEqual(d['Engine Off'],0)
    def test_short_off_working_transition(self):
        _,days=analyse([row('10:10:00','Engine Off'),row('10:11:00','Working')],120)
        d=days[datetime(2026,10,28).date()]
        self.assertEqual(d['Engine Off'],30)
        self.assertEqual(d['Working'],30)
    def test_productivity(self):
        p=productivity_kpis({'Working':3600,'Idle':1800,'Engine Off':1800,'Machine Off':3600,'Uncertain':0},100)
        self.assertEqual(p['working_mph'],100)
        self.assertEqual(p['operational_mph'],50)
        self.assertAlmostEqual(p['overall_mph'],100/3)
    def test_no_overnight(self):
        rows=[{'timestamp':datetime(2026,10,28,16),'state':'Engine Off'},
              {'timestamp':datetime(2026,10,29,8),'state':'Engine Off'}]
        _,days=analyse(rows,120)
        self.assertEqual(sum(sum(d.values()) for d in days.values()),0)

if __name__=='__main__':unittest.main()
