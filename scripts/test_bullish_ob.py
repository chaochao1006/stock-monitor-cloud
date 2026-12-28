import unittest

from bullish_ob import Block, status


class BullishOBTests(unittest.TestCase):
    def test_contact(self):
        blocks = [Block(10, 8, 1, 13)]
        for low,close,label in [(8,8,'收盘在区内'), (9,10,'收盘在区内'),
                                (10,11,'触及后收回上方'), (11,12,'未触及')]:
            self.assertEqual(status(blocks,14,low,12,close),label+' 8–10')
        self.assertEqual(status(blocks,14,7,12,10),'无有效多头区')
        self.assertEqual(status(blocks,13,9,12,11),'未触及 8–10')

    def test_priority_and_nearest(self):
        blocks = [Block(16,14,-1,8), Block(10,8,1,7), Block(13,11,1,6)]
        self.assertEqual(status(blocks,15,9,15,12),'触及后收回上方 8–10')
        self.assertEqual(status(blocks,15,11,15,12),'收盘在区内 11–13')
        self.assertEqual(status(blocks,15,14,15,15),'未触及 11–13')
        self.assertEqual(status(blocks[:1],15,14,15,15),'无有效多头区')
