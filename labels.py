from io import BytesIO
import qrcode
from reportlab.pdfgen import canvas
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader


def make_label_pdf(bags):
    buffer = BytesIO()
    w, h = 100 * mm, 150 * mm
    c = canvas.Canvas(buffer, pagesize=(w, h))
    for bag in bags:
        uid = bag['uid']
        warehouse = bag['warehouse']
        bag_num = str(bag['bag_number']).zfill(4)
        qr_text = f"BAGUID|{uid}"
        qr_img = qrcode.make(qr_text)
        qr_buf = BytesIO(); qr_img.save(qr_buf, format='PNG'); qr_buf.seek(0)

        c.setLineWidth(1.2)
        c.roundRect(5*mm, 5*mm, 90*mm, 140*mm, 4*mm)
        c.setFont('Helvetica-Bold', 24)
        c.drawCentredString(w/2, 132*mm, 'BAG')
        c.line(12*mm, 124*mm, 88*mm, 124*mm)
        c.setFont('Helvetica-Bold', 50)
        c.drawCentredString(w/2, 105*mm, f'No {bag_num}')
        c.line(12*mm, 93*mm, 88*mm, 93*mm)
        c.setFont('Helvetica-Bold', 34)
        c.drawCentredString(w/2, 80*mm, warehouse)
        c.setFont('Helvetica-Bold', 12)
        c.drawCentredString(w/2, 72*mm, 'WAREHOUSE')
        c.drawImage(ImageReader(qr_buf), 25*mm, 29*mm, width=50*mm, height=50*mm)
        c.setFont('Helvetica-Bold', 10)
        c.drawCentredString(w/2, 20*mm, f'ID {uid}')
        c.showPage()
    c.save(); buffer.seek(0)
    return buffer.getvalue()
