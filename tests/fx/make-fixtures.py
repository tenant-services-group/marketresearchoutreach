"""Writes the made-up reports the checks read. Run from tests/:  python3 fx/make-fixtures.py
Nothing here is real: the properties, people and addresses are invented."""
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

W, H = letter

# 1. The layout the browser's own PDF reader expects: a numbered title line, "City, State Zip (County)"
#    under it, then a "Primary Leasing Company" section with the company, the contact and the email
#    in three columns (x under 150, 150-300, 300-470).
LAYOUT = [
    ("5700 Granite Pkwy - Granite Park Three", "Plano, Texas 75024 (Collin County)", "Cushman & Wakefield", "Jane Smith", "(214) 555-0101", "jane.smith@cushwake.example"),
    ("1 Main St", "Dallas, Texas 75201 (Dallas County)", "Stream Realty", "Omar Reyes", "(214) 555-0102", "oreyes@stream.example"),
    ("42 Lake Rd - Lakeside Center", "Frisco, Texas 75034 (Collin County)", "", "", "", ""),
]
c = canvas.Canvas("fx/layout.pdf", pagesize=letter)
for n, (title, city, company, who, phone, email) in enumerate(LAYOUT, 1):
    y = H - 72
    c.setFont("Helvetica-Bold", 13); c.drawString(40, y, f"{n} {title}")
    c.setFont("Helvetica", 10); c.drawString(40, y - 16, city)
    c.setFont("Helvetica-Bold", 10); c.drawString(40, y - 60, "Primary Leasing Company")
    c.setFont("Helvetica", 9)
    if company:
        c.drawString(40, y - 76, company); c.drawString(160, y - 76, who); c.drawString(310, y - 76, email)
        c.drawString(160, y - 88, phone)
    c.setFont("Helvetica-Bold", 10); c.drawString(40, y - 130, "Property Manager")
    c.setFont("Helvetica", 9); c.drawString(40, y - 146, "Acme Management"); c.drawString(160, y - 146, "Pat Manager"); c.drawString(310, y - 146, "pat@acme.example")
    c.showPage()
c.save()

# 2. A report in another layout altogether: a block per property, two to a page, state as "TX".
BLOCKS = [
    ["Granite Park Three", "5700 Granite Pkwy, Plano, TX 75024", "Available: Suite 300 - 6,167 SF; Suite 450 - 2,100 SF",
     "Asking Rate: $38.00/SF NNN", "Year Built: 2001", "Parking: 4.5/1,000 SF",
     "Leasing Contact: Jane Smith, Cushman & Wakefield, jane.smith@cushwake.example, 214-555-0101",
     "Property Manager: Acme Management", "Owner: Granite Holdings LLC"],
    ["Main Street Tower", "1 Main St, Dallas, TX 75201", "Available: 12,400 SF", "Asking Rate: $29.50/SF FS",
     "Leasing Contact: Omar Reyes, Stream Realty, oreyes@stream.example"],
    ["Lakeside Center", "42 Lake Rd, Frisco, TX 75034", "Available: 3,000 SF", "Asking Rate: $24.00/SF NNN",
     "Property Manager: Lakeside PM (no leasing contact listed)"],
    ["Oak Business Park", "900 Oak Ave, Irving, TX 75038", "Available: 20,000 SF", "Available Date: 2027-03-01",
     "Leasing Contact: Ann Lee, CBRE, ann.lee@cbre.example, 972-555-0144"],
]
c = canvas.Canvas("fx/blocks.pdf", pagesize=letter)
for i in range(0, len(BLOCKS), 2):
    y = H - 60
    c.setFont("Helvetica-Bold", 14); c.drawString(50, y, "Available Properties - North Dallas"); y -= 40
    for block in BLOCKS[i:i + 2]:
        c.setFont("Helvetica-Bold", 11); c.drawString(50, y, block[0]); y -= 15
        c.setFont("Helvetica", 10)
        for line in block[1:]:
            c.drawString(50, y, line); y -= 14
        y -= 30
    c.showPage()
c.save()

# 3. A one-property flyer, as a broker attaches to a reply.
c = canvas.Canvas("fx/flyer.pdf", pagesize=letter)
y = H - 60
c.setFont("Helvetica-Bold", 14); c.drawString(50, y, "Lakeside Center"); y -= 18
c.setFont("Helvetica", 10)
for line in ["42 Lake Rd, Frisco, TX 75034", "Available: 3,000 SF", "Asking Rate: $24.00/SF NNN", "Year Built: 1999", "Parking: 5/1,000 SF"]:
    c.drawString(50, y, line); y -= 14
c.showPage()
c.save()

# 4. A file that is a PDF by name only.
open("fx/not-a-pdf.pdf", "w").write("this is plain text")
print("fixtures written")
