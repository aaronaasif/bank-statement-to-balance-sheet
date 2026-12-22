import os, sys
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
os.chdir(HERE)

from balance_app import read_pdf, analyse

SAMPLES = ["sample_A_us_style.pdf", "sample_B_uk_style.pdf",
           "sample_C_single_amount.pdf", "sample_D_pk_dmy_with_tax.pdf",
           "sample_E_uk_type_codes.pdf"]

for name in SAMPLES:
    with open(name, "rb") as f:
        rows, pages = read_pdf(f.read())          # the same code the web app runs
    a = analyse(rows, pages)
    print(f"{name:32} {len(rows):4} rows  {a['period_from']} to {a['period_to']}  "
          f"reconciled: {a['reconciled']}")