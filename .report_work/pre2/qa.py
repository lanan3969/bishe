import pypdfium2 as pdf,glob
from PIL import Image
d=pdf.PdfDocument(glob.glob('../../pre2/*pdf')[0]);a=Image.new('RGB',(1100,285*((len(d)+4)//5)),'grey')
for i,page in enumerate(d):
 t=page.get_textpage().get_text_range(); print(i+1,len(t),t[23:41],t[-16:]);a.paste(page.render(scale=.35).to_pil(),(220*(i%5),285*(i//5)))
a.save('q.png')
