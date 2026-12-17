# -*- coding: utf-8 -*-
"""Genere test_500k.xlsx : 500 000 lignes, 6 colonnes (dont dates sérielles)."""
import random, datetime
from openpyxl import Workbook
wb = Workbook(write_only=True)
ws = wb.create_sheet("Donnees")
ws.append(["id", "nom", "ville", "quantite", "prix", "date_vente"])
base = datetime.datetime(2024, 1, 1)
random.seed(42)
villes = ["Paris", "Lyon", "Marseille", "Lille", "Nantes", "Bordeaux"]
for i in range(500000):
    ws.append([i, "produit_%d" % (i % 977), random.choice(villes),
               random.randint(1, 500), round(random.uniform(1, 200), 2),
               base + datetime.timedelta(days=random.randint(0, 700))])
wb.save("test_500k.xlsx")
print("genere")
