"""Lightweight demo to verify Excel and AutoCAD connectivity.
Does not modify any CAD objects — only queries state.
"""
import traceback

def xl_demo():
    try:
        import xlwings as xw
        apps = list(xw.apps)
        print("xlwings apps:", len(apps))
        if apps:
            app = apps[0]
            try:
                book = app.books[0]
                print("Active book:", getattr(book, "name", "<unknown>"))
            except Exception:
                print("No open workbook in xlwings app")
            try:
                sel = app.api.Selection
                print("Selection address:", getattr(sel, "Address", "<no address>"))
            except Exception as exc:
                print("Selection read error:", exc)
    except Exception as exc:
        print("xlwings error:", exc)
        traceback.print_exc()


def acad_demo():
    try:
        import win32com.client
        app = win32com.client.GetActiveObject("AutoCAD.Application")
        print("AutoCAD app connected:", getattr(app, "Name", "<unknown>"))
        try:
            doc = app.ActiveDocument
            print("ActiveDocument:", getattr(doc, "Name", "<unknown>"))
        except Exception as exc:
            print("Unable to read ActiveDocument:", exc)
    except Exception as exc:
        print("AutoCAD connect error:", exc)
        traceback.print_exc()


def main():
    print("--- Excel demo ---")
    xl_demo()
    print("\n--- AutoCAD demo ---")
    acad_demo()


if __name__ == "__main__":
    main()
