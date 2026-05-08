from flask import Flask, request, jsonify, send_file, Response
from flask_cors import CORS
import cv2, numpy as np, pytesseract, openpyxl, re, io, os, json
from openpyxl.styles import Font, PatternFill, Alignment
from datetime import datetime

app = Flask(__name__)
CORS(app, expose_headers=['X-SN-Count','X-MAC-Count','X-Data','X-Filename'])

LABEL_BRIGHTNESS=200; DARK_PIXEL=130; BAND_HEIGHT=14; BAND_STEP=2
OCR_SCALE=12; OCR_PAD=30; SN_LENGTH=20; MAC_LENGTH=12; GROUP_WINDOW=30

def find_label_region(gray):
    _, mask = cv2.threshold(gray, LABEL_BRIGHTNESS, 255, cv2.THRESH_BINARY)
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (15,15))
    closed = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, kernel)
    cnts, _ = cv2.findContours(closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    if not cnts: h,w=gray.shape; return 0,0,w,h
    cnts=sorted(cnts,key=cv2.contourArea,reverse=True)
    x,y,w,h=cv2.boundingRect(cnts[0])
    if w*h < gray.shape[0]*gray.shape[1]*0.10: return 0,0,gray.shape[1],gray.shape[0]
    margin=max(5,int(min(w,h)*0.01))
    return max(0,x+margin),max(0,y+margin),min(w-margin*2,gray.shape[1]-x-margin),min(h-margin*2,gray.shape[0]-y-margin)

def ocr_band(band, col_w):
    bh=band.shape[0]
    big=cv2.resize(band,(col_w*OCR_SCALE,bh*OCR_SCALE),interpolation=cv2.INTER_LANCZOS4)
    canvas=np.ones((bh*OCR_SCALE+OCR_PAD*2,col_w*OCR_SCALE+OCR_PAD*2),np.uint8)*255
    canvas[OCR_PAD:OCR_PAD+bh*OCR_SCALE,OCR_PAD:OCR_PAD+col_w*OCR_SCALE]=big
    _,bw=cv2.threshold(canvas,0,255,cv2.THRESH_BINARY+cv2.THRESH_OTSU)
    return pytesseract.image_to_string(bw,config='--oem 3 --psm 7').strip()

def scan_column(col_img, keyword_re, val_len, hex_only=False):
    col_h,col_w=col_img.shape; hits=[]
    for y in range(0,col_h-BAND_HEIGHT,BAND_STEP):
        band=col_img[y:y+BAND_HEIGHT,:]
        avg_dark=np.sum(band<DARK_PIXEL)/BAND_HEIGHT
        if avg_dark<2 or avg_dark>60: continue
        text=ocr_band(band,col_w)
        m=re.search(keyword_re+r'[\s:]*([A-Z0-9]{6,})',text,re.IGNORECASE)
        if not m: continue
        raw=m.group(1)
        clean=re.sub(r'[^0-9A-Fa-f]','',raw) if hex_only else re.sub(r'[^A-Z0-9]','',raw.upper())
        if not hex_only:
            clean=re.sub(r'(?<=[A-Z]{4})O','0',clean)
            clean=re.sub(r'O(?=[0-9])','0',clean)
        val=clean[:val_len]
        if len(val)>=val_len-2: hits.append((y,val))
    return hits

def deduplicate(hits, window=GROUP_WINDOW):
    if not hits: return []
    hits=sorted(hits,key=lambda h:h[0]); groups=[]; current=[hits[0]]
    for h in hits[1:]:
        if h[0]-current[-1][0]<=window: current.append(h)
        else: groups.append(current); current=[h]
    groups.append(current)
    result=[]
    for group in groups:
        vals=[v for _,v in group]
        best=max(vals,key=lambda v:(sum(1 for c in v if c.isalnum()),-sum(1 for c in v if c in 'OILQ')))
        result.append(best)
    return result

def process_image_bytes(img_bytes):
    nparr=np.frombuffer(img_bytes,np.uint8)
    img=cv2.imdecode(nparr,cv2.IMREAD_COLOR)
    if img is None: raise ValueError("Cannot decode image")
    gray=cv2.cvtColor(img,cv2.COLOR_BGR2GRAY)
    lx,ly,lw,lh=find_label_region(gray)
    label=gray[ly:ly+lh,lx:lx+lw]
    mid=lw//2
    sns =deduplicate(scan_column(label[:,:mid], r'SN',  SN_LENGTH,  False))
    macs=deduplicate(scan_column(label[:,mid:], r'MAC', MAC_LENGTH, True))
    return sns, macs

def make_excel(all_data):
    wb=openpyxl.Workbook(); ws1=wb.active; ws1.title="SN + MAC Paired"
    hf=PatternFill("solid",fgColor="1D9E75"); hfont=Font(bold=True,color="FFFFFF",size=11)
    alt=PatternFill("solid",fgColor="EAF7F2"); mono=Font(name="Courier New",size=10)
    for col,(h,w) in enumerate(zip(["#","Bharti Serial Number","Ethernet MAC Address","Source File"],[5,28,22,30]),1):
        c=ws1.cell(row=1,column=col,value=h); c.fill=hf; c.font=hfont
        c.alignment=Alignment(horizontal="center"); ws1.column_dimensions[c.column_letter].width=w
    row_num=2
    for filename,sns,macs in all_data:
        for i in range(max(len(sns),len(macs),1)):
            fill=alt if row_num%2==0 else None
            vals=[row_num-1,sns[i] if i<len(sns) else "",macs[i] if i<len(macs) else "",filename]
            for col,val in enumerate(vals,1):
                c=ws1.cell(row=row_num,column=col,value=val); c.font=mono if col in (2,3) else Font(size=10)
                if fill: c.fill=fill
            row_num+=1
    ws1.freeze_panes="A2"
    ws2=wb.create_sheet("All Records")
    for col,h in enumerate(["#","Type","Value","Source File"],1):
        c=ws2.cell(row=1,column=col,value=h); c.fill=hf; c.font=hfont
    idx=1
    for filename,sns,macs in all_data:
        for sn in sns: ws2.append([idx,"Bharti SN",sn,filename]); idx+=1
        for mac in macs: ws2.append([idx,"Ethernet MAC",mac,filename]); idx+=1
    buf=io.BytesIO(); wb.save(buf); buf.seek(0)
    return buf

@app.route('/health')
def health():
    return jsonify({"status":"ok"})

@app.route('/scan', methods=['POST'])
def scan():
    if 'images' not in request.files:
        return jsonify({"error":"No images uploaded"}), 400
    files=request.files.getlist('images')
    all_data=[]; all_records=[]
    for f in files:
        try:
            sns,macs=process_image_bytes(f.read())
            all_data.append((f.filename,sns,macs))
            for sn  in sns:  all_records.append({"type":"Bharti SN",   "value":sn,  "file":f.filename})
            for mac in macs: all_records.append({"type":"Ethernet MAC","value":mac, "file":f.filename})
        except Exception as e:
            pass
    if not all_data:
        return jsonify({"error":"No data extracted. Try a closer, clearer photo."}), 422

    excel_buf=make_excel(all_data)
    ts=datetime.now().strftime("%Y%m%d_%H%M%S")
    filename=f"label_scan_{ts}.xlsx"
    sns_total =sum(len(s) for _,s,_ in all_data)
    macs_total=sum(len(m) for _,_,m in all_data)

    response=send_file(excel_buf,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True, download_name=filename)
    response.headers['X-SN-Count']  = str(sns_total)
    response.headers['X-MAC-Count'] = str(macs_total)
    response.headers['X-Filename']  = filename
    response.headers['X-Data']      = json.dumps(all_records)
    return response

if __name__=='__main__':
    port=int(os.environ.get('PORT',5000))
    app.run(host='0.0.0.0',port=port)
