import io
import unittest

import rtwp_antenna_processor as rtwp


class ReadInputCsvTests(unittest.TestCase):
    def test_reads_ragged_section_rows_and_processes_rtwp_data(self) -> None:
        csv_data = (
            "VSWR\n"
            "Radio module,Antenna/Port,Supported TX bands,Timestamp\n"
            'RMOD-1,ANT1,"B1, n1",1.1\n'
            "RTWP (dBm)\n"
            "Radio module,Antenna/Port,RX carrier,2026-10-02 15:00:00\n"
            "RMOD-1,ANT1,Carrier-1,-100\n"
            "RMOD-1,ANT2,Carrier-1,-95\n"
            "RSSI (dBm)\n"
        ).encode("utf-8")

        input_df = rtwp.read_input_csv(io.BytesIO(csv_data))
        output_df = rtwp.process_rtwp_data(input_df)

        self.assertEqual(input_df.shape, (8, 4))
        self.assertEqual(input_df.iloc[0].tolist(), ["VSWR", "", "", ""])
        self.assertEqual(len(output_df), 1)
        self.assertEqual(output_df.loc[0, "LNCEL Name"], "Carrier-1")
        self.assertEqual(output_df.loc[0, "RWTP Rx ant 1"], -100.0)
        self.assertEqual(output_df.loc[0, "RWTP Rx ant 2"], -95.0)
        self.assertEqual(output_df.loc[0, "Rx diversity"], 5.0)


if __name__ == "__main__":
    unittest.main()
