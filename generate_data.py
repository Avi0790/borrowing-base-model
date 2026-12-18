"""Generate fictional AR aging, customer master and inventory data for the borrowing base project.
All names and figures are made up. Fixed seed so results are reproducible."""
import random, datetime as dt, json
random.seed(42)
AS_OF = dt.date(2026, 11, 30)

customers = [
 # id, name, country, type, insured, contra AP owed, profile
 ("C001","Delta Fabrication LLC","USA","Commercial","No",0,"big"),
 ("C002","Ozark Packaging Co.","USA","Commercial","No",0,"crossaged"),
 ("C003","Northern Shield Mills Ltd.","Canada","Commercial","Yes",0,"normal"),
 ("C004","Sierra Madre Industrial S.A.","Mexico","Commercial","No",0,"normal"),
 ("C005","Riverbend Logistics LLC","USA","Affiliate","No",0,"normal"),
 ("C006","U.S. Federal Agency (GSA Contract)","USA","Government","No",0,"normal"),
 ("C007","Mid-South Steel Service Inc.","USA","Commercial","No",45000,"normal"),
 ("C008","Crowley Ridge Equipment","USA","Commercial","No",0,"normal"),
 ("C009","Bluff City Machining","USA","Commercial","No",0,"normal"),
 ("C010","Harbor Point Marine Supply","USA","Commercial","No",0,"normal"),
 ("C011","Cypress Bend Construction","USA","Commercial","No",0,"normal"),
 ("C012","Timberline HVAC Services","USA","Commercial","No",0,"normal"),
 ("C013","Prairie State Agri Parts","USA","Commercial","No",0,"normal"),
 ("C014","Ironwood Tool & Die","USA","Commercial","No",0,"normal"),
 ("C015","Granite Peak Electrical","USA","Commercial","No",0,"normal"),
 ("C016","Lakeshore Conveyor Systems","USA","Commercial","No",0,"normal"),
 ("C017","Redline Auto Components","USA","Commercial","No",0,"normal"),
 ("C018","Summit Plastics Group","USA","Commercial","No",0,"normal"),
 ("C019","Copperhead Mining Supply","USA","Commercial","No",0,"normal"),
 ("C020","Westfork Water Systems","USA","Commercial","No",0,"normal"),
 ("C021","Eastgate Distribution","USA","Commercial","No",0,"normal"),
 ("C022","Pinecrest Building Products","USA","Commercial","No",0,"normal"),
]

invoices = []
inv_no = 10450
for cid, name, country, ctype, ins, contra, prof in customers:
    if prof == "big":
        n, lo, hi = 22, 25000, 85000
    elif prof == "crossaged":
        n, lo, hi = 8, 6000, 30000
    else:
        n, lo, hi = random.randint(4, 10), 2000, 42000
    for i in range(n):
        if prof == "crossaged":
            days = random.randint(95, 160) if i < 5 else random.randint(10, 70)
        else:
            r = random.random()
            if r < 0.45: days = random.randint(1, 30)
            elif r < 0.72: days = random.randint(31, 60)
            elif r < 0.90: days = random.randint(61, 90)
            else: days = random.randint(91, 150)
        amt = round(random.uniform(lo, hi), 2)
        terms = random.choice([30, 30, 30, 45, 60])
        invoices.append({"invoice": f"INV-{inv_no}", "cust": cid,
                         "date": (AS_OF - dt.timedelta(days=days)).isoformat(),
                         "terms": terms, "amount": amt})
        inv_no += random.randint(1, 4)
invoices.sort(key=lambda x: x["invoice"])

items = [
 ("Raw Materials", ["Hot-rolled steel bar 1in","Cold-rolled sheet 16ga","Aluminum plate 6061","Stainless tube 2in","Hex bolts grade 8 (box)","Bearing assemblies","Hydraulic hose 1/2in","Welding wire ER70S-6","Powder coat - black","Copper wire 12 AWG","Rubber gasket stock","Fastener kit assorted","Steel angle 2x2","Galvanized pipe 3in","Motor mounts","Drive chain #60","Polyurethane sheet","Paint primer gray","Sprockets 40T","Shaft collars"]),
 ("Work in Process", ["Conveyor frame - welded","Gearbox housing - machined","Control panel - partial","Trailer chassis - fab","Pump assembly - in test","Bracket set - painted pending","Hopper weldment","Guard rail sections"]),
 ("Finished Goods", ["Roller conveyor 10ft","Belt conveyor 20ft","Pallet rack upright","Hydraulic lift table","Dock leveler 6x8","Industrial cart heavy","Steel workbench 72in","Safety guard panel","Pump skid assembly","Motor control panel","Agri hitch kit","Utility trailer 5x10","Storage cabinet steel","Mezzanine stair kit","Gantry crane 2-ton","Wire mesh deck","Floor scale 5000lb","Spill containment pallet","Tool crib cage","Loading ramp portable"]),
]
locs = ["Main Warehouse"]*14 + ["3PL Warehouse - Memphis"]*4 + ["In-Transit"] + ["Consignment (customer site)"]
inventory = []
sku = 3001
for cat, names in items:
    for nm in names:
        qty = random.randint(5, 400) if cat == "Raw Materials" else random.randint(2, 60)
        cost = round(random.uniform(15, 300), 2) if cat == "Raw Materials" else round(random.uniform(400, 4200), 2)
        days = random.randint(200, 420) if random.random() < 0.12 else random.randint(1, 170)
        inventory.append({"sku": f"SKU-{sku}", "desc": nm, "cat": cat, "loc": random.choice(locs),
                          "qty": qty, "cost": cost, "last_move": (AS_OF - dt.timedelta(days=days)).isoformat()})
        sku += 1

inventory[4]["loc"] = "In-Transit"  # make sure the in-transit rule is exercised
inventory[30]["loc"] = "Main Warehouse"
json.dump({"customers": customers, "invoices": invoices, "inventory": inventory}, open("mock_data.json", "w"), indent=1)
ar = sum(i["amount"] for i in invoices); inv = sum(i["qty"]*i["cost"] for i in inventory)
print(len(invoices), "invoices, AR =", round(ar, 2)); print(len(inventory), "SKUs, inventory =", round(inv, 2))
c1 = sum(i["amount"] for i in invoices if i["cust"] == "C001"); print("C001 share", c1/ar)
