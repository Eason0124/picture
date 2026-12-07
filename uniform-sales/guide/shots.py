import sys, subprocess, os
sys.path.insert(0,'/home/user/picture/uniform-sales')
import build_excel as b
from openpyxl import load_workbook
from PIL import Image, ImageChops
D='/tmp/claude-0/s/076948637473/scratchpad/guide'
rows=b.sample_rows()
rows[6][b.FORM_HEADERS.index('長袖運動上衣 [尺寸115]')]='1件, 2件'
wb=b.build(rows)
sk=wb['收款']
for r,(st,paid,who,note) in {2:('已收',None,'小美',None),3:('有問題',500,'阿明','家長只帶500，下週補10元'),4:('已收',None,'阿明',None)}.items():
    sk[f'H{r}']=st; sk[f'J{r}']=who
    if paid: sk[f'I{r}']=paid
    if note: sk[f'K{r}']=note
ex=wb['現場與換貨']
for rr,vals in [(3,['現場購買','','','','長T','135',1,260,'小美','']),(4,['換貨','302','23','測試十二號','長褲','155',-1,'','阿明','退回長褲155']),(5,['換貨','302','23','測試十二號','長T','135',1,10,'阿明','換成長T135，補差價10元'])]:
    for c,v in zip('ABCDEFGIJK',[vals[0],vals[1],vals[2],vals[3],vals[4],vals[5],vals[6],vals[7],vals[8],vals[9]]):
        if v not in ('',None): ex[f'{c}{rr}']=v
rc=wb['對帳']; rc['B2']=1000; rc['B7']=4480; rc['A18']='小美'; rc['A19']='阿明'
wb['設定']['B8'].value  # noop
wb.save(f'{D}/demo.xlsx')
subprocess.run(['soffice','--headless','--convert-to','xlsx','--outdir',f'{D}/calc',f'{D}/demo.xlsx'],capture_output=True)

def shot(sheet, area, name, landscape=True):
    w=load_workbook(f'{D}/calc/demo.xlsx',data_only=True)
    for n in w.sheetnames:
        if n!=sheet: del w[n]
    ws=w[sheet]; ws.print_area=area
    ws.page_setup.orientation='landscape' if landscape else 'portrait'
    ws.sheet_properties.pageSetUpPr.fitToPage=True; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=1
    ws.print_options.gridLines=(sheet!='裝袋標籤')
    ws.page_margins.left=ws.page_margins.right=ws.page_margins.top=ws.page_margins.bottom=0.2
    ws.freeze_panes=None
    p=f'{D}/{name}.xlsx'; w.save(p)
    subprocess.run(['soffice','--headless','--convert-to','pdf','--outdir',D,p],capture_output=True)
    subprocess.run(['pdftoppm','-r','160','-png','-f','1','-l','1','-singlefile',f'{D}/{name}.pdf',f'{D}/{name}'])
    im=Image.open(f'{D}/{name}.png').convert('RGB')
    bg=Image.new('RGB',im.size,(255,255,255)); bbox=ImageChops.difference(im,bg).getbbox()
    im.crop((max(bbox[0]-10,0),max(bbox[1]-10,0),bbox[2]+10,bbox[3]+10)).save(f'{D}/{name}.png')
shot('收款','A1:K12','s_collect')
shot('對帳','A1:C19','s_recon',False)
shot('現場與換貨','A1:K5','s_onsite')
shot('裝袋標籤','A1:H10','s_labels',False)
shot('各班統計','A1:J8','s_class',False)
print('done')
