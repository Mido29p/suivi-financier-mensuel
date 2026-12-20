from pathlib import Path
import sys


def main():
    base = Path(__file__).resolve().parent
    source = base / 'suivi_financier_mensuel.xlsx'
    target = base / 'suivi_financier_mensuel.xlsm'
    bas_file = base / 'macro_import_pdf.bas'
    for path in [source, bas_file]:
        if not path.exists():
            print(f'Fichier manquant : {path}')
            return 1
    try:
        import win32com.client as win32
    except ImportError:
        print('Installez pywin32 avec : py -m pip install pywin32')
        return 1
    excel = win32.DispatchEx('Excel.Application')
    excel.Visible = False
    excel.DisplayAlerts = False
    workbook = None
    try:
        workbook = excel.Workbooks.Open(str(source))
        vb_project = workbook.VBProject
        for component in vb_project.VBComponents:
            if component.Name == 'Module1':
                vb_project.VBComponents.Remove(component)
        module = vb_project.VBComponents.Add(1)
        module.Name = 'Module1'
        module.CodeModule.AddFromString(bas_file.read_text(encoding='utf-8'))
        workbook.SaveAs(str(target), 52)
        print(f'Classeur macro cree : {target}')
        return 0
    except Exception as exc:
        print('Impossible de generer le classeur .xlsm.')
        print('Ouvrez Excel, activez l’acces au modèle de projet VBA dans les options de confiance, puis relancez ce script.')
        print(exc)
        return 1
    finally:
        if workbook is not None:
            workbook.Close(SaveChanges=False)
        excel.Quit()


if __name__ == '__main__':
    sys.exit(main())
