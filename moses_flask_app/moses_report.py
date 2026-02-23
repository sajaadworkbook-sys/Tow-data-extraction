# Thin wrapper to use your existing Moses_Text_ext.py generator with Flask.
#
# Why this file?
# - Lets Flask import a stable generate_excel() without executing any script main.
# - Normalizes return type if your function returns a tuple (some versions do).

from Moses_Text_ext import generate_excel as _generate_excel


def generate_excel(input_txt_path: str,
                   out_xlsx_path: str,
                   shear_area: float = 0.337,
                   pct_threshold: float = 2.00):
    out = _generate_excel(
        input_txt_path=input_txt_path,
        out_xlsx_path=out_xlsx_path,
        shear_area=shear_area,
        pct_threshold=pct_threshold,
    )

    # Some variants may return (path,) or (path, ...)
    if isinstance(out, tuple) and out:
        return out[0]
    return out
