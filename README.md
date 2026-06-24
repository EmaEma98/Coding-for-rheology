# Coding-for-rheology

Utilities for extracting rheology values from instrument output files.

## Extract storage modulus at 1 Hz from Anton Paar frequency sweeps

Use `extract_storage_modulus_1hz.py` to read Anton Paar Excel workbooks and export one storage-modulus value for each replicate found in the workbook. The script scans every worksheet for paired frequency and storage modulus columns, then returns the value closest to 1 Hz within a default tolerance of 0.02 Hz.

### Install dependency

```bash
python -m pip install -r requirements.txt
```

### Run on one Excel file

```bash
python extract_storage_modulus_1hz.py BLG100_FS.xlsx -o BLG100_FS_1hz.csv
```

### Run on a folder of Excel files

```bash
python extract_storage_modulus_1hz.py /path/to/frequency_sweeps -o storage_modulus_1hz.csv
```

The CSV output contains the file, worksheet, replicate number, matched frequency, storage modulus, source row, and matched column headers so you can verify that the correct replicate columns were used.

If your Anton Paar export does not contain an exact 1 Hz row, change the allowed matching window with `--tolerance-hz`, for example:

```bash
python extract_storage_modulus_1hz.py BLG100_FS.xlsx --tolerance-hz 0.05 -o BLG100_FS_1hz.csv
```
