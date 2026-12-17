# xlsx de test : 3 votants fictifs x 20 choix = 60 lignes.
import openpyxl
wb = openpyxl.Workbook()
ws = wb.active
ws.append(["id", "libellé", "attribution", "email"])
emails = ["alice@fictif.test", "bob@fictif.test", "carole@fictif.test"]
i = 1
for em in emails:
    for k in range(20):
        ws.append([i, f"Proposition {i}", f"Resp {i % 5}", em])
        i += 1
wb.save(r"C:\Users\titou\Sandbox\sondage-test\sondage-test.xlsx")
print("xlsx ok", i - 1, "lignes")
