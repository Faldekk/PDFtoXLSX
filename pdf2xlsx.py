"""Compatibility entry point for pdf_tools.conversion.pdf2xlsx."""

if __name__ == "__main__":
    from runpy import run_module

    run_module("pdf_tools.conversion.pdf2xlsx", run_name="__main__", alter_sys=True)
else:
    import sys
    from pdf_tools.conversion import pdf2xlsx

    sys.modules[__name__] = pdf2xlsx
