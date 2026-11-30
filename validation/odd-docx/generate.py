"""Generate synthetic, editable DOCX layout cases. Python 3.10+."""
import json
import struct
import sys
import zlib
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape
from zipfile import ZIP_DEFLATED, ZipFile

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
O = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P = 'http://schemas.openxmlformats.org/package/2006/relationships'
D = 'http://schemas.openxmlformats.org/drawingml/2006'
NS = f'xmlns:w="{W}" xmlns:r="{O}" xmlns:wp="{D}/wordprocessingDrawing" xmlns:a="{D}/main" xmlns:pic="{D}/picture" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
def run(text, props=''):
    return f'<w:r><w:rPr>{props}</w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'
def para(contents, props=''):
    return f'<w:p><w:pPr>{props}</w:pPr>{contents}</w:p>'
def line(text, props=''):
    return para(run(text), props)
def title(text):
    return para(run(text,'<w:b/><w:color w:val="16475A"/><w:sz w:val="32"/>'))
def section(size=(8200,11000), extra='', refs='', start=''):
    w,h=size
    orient=' w:orient="landscape"' if w>h else ''
    return f'<w:sectPr>{refs}{start}<w:pgSz w:w="{w}" w:h="{h}"{orient}/><w:pgMar w:top="820" w:left="820" w:bottom="820" w:right="820" w:header="300" w:footer="300"/>{extra}</w:sectPr>'
def tab():return '<w:r><w:tab/></w:r>'
def cell(contents,width=2400,props=''):
    return f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{props}</w:tcPr>{contents}</w:tc>'
def row(cells,props=''):
    return '<w:tr><w:trPr>'+props+'</w:trPr>'+''.join(cells)+'</w:tr>'
def table(rows,widths):
    borders=''.join(f'<w:{k} w:val="single" w:sz="6" w:color="477580"/>' for k in ('top','left','bottom','right','insideH','insideV'))
    grid=''.join(f'<w:gridCol w:w="{x}"/>' for x in widths)
    return f'<w:tbl><w:tblPr><w:tblW w:w="{sum(widths)}" w:type="dxa"/><w:tblBorders>{borders}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>{grid}</w:tblGrid>'+''.join(rows)+'</w:tbl>'
def marker_png():
    def chunk(t,b):return struct.pack('>I',len(b))+t+b+struct.pack('>I',zlib.crc32(t+b))
    data=b''.join(b'\0'+b''.join((bytes((241,35,103)) if x<10 else bytes((9,171,128)) if y<7 else bytes((27,58,102))) for x in range(40)) for y in range(16))
    return b'\x89PNG\r\n\x1a\n'+chunk(b'IHDR',struct.pack('>2I5B',40,16,8,2,0,0,0))+chunk(b'IDAT',zlib.compress(data))+chunk(b'IEND',b'')
def picture(mode):
    size='cx="1270000" cy="508000"'
    rotation=' rot="5400000"' if mode=='rotate' else ''
    geom=f'<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="信号旗"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="img"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm{rotation}><a:off x="0" y="0"/><a:ext {size}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
    g=f'<a:graphic><a:graphicData uri="{D}/picture">{geom}</a:graphicData></a:graphic>'
    if mode=='anchor':
        obj=f'<wp:anchor distT="0" distB="0" distL="63500" distR="63500" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>1100000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent {size}/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="信号旗"/>{g}</wp:anchor>'
    else:obj=f'<wp:inline><wp:extent {size}/><wp:docPr id="1" name="信号旗"/>{g}</wp:inline>'
    return '<w:r><w:drawing>'+obj+'</w:drawing></w:r>'
def field(name):
    return '<w:fldSimple w:instr=" '+name+' ">'+run('99')+'</w:fldSimple>'
def build(output):
    output.mkdir(parents=True,exist_ok=True)
    manifest=[]
    def add(key,name,focus,body,sect=None,parts=None):
        body=body+(sect or section())
        parts=parts or {}
        types='<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/>'
        types+=f'<Override PartName="/word/document.xml" ContentType="{MIME}document.main+xml"/>'
        rels=''
        for rid,(filename,kind,content) in parts.items():
            rels+=f'<Relationship Id="{rid}" Type="{O}/{kind}" Target="{filename}"/>'
            if filename.endswith('.xml'):types+=f'<Override PartName="/word/{filename}" ContentType="{MIME}{kind}.xml"/>'
        items={'[Content_Types].xml':f'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">{types}</Types>',
               '_rels/.rels':f'<Relationships xmlns="{P}"><Relationship Id="doc" Type="{O}/officeDocument" Target="word/document.xml"/></Relationships>',
               'word/document.xml':f'<w:document {NS}><w:body>{body}</w:body></w:document>'}
        if parts:items['word/_rels/document.xml.rels']=f'<Relationships xmlns="{P}">{rels}</Relationships>'
        items.update({'word/'+v[0]:v[2] for v in parts.values()})
        with ZipFile(output/(key+'.docx'),'w',ZIP_DEFLATED) as z:
            for path,data in items.items():
                if path.endswith(('.xml','.rels')):ET.fromstring(data)
                z.writestr(path,data)
        manifest.append(dict(id=key,title=name,focus=focus))
    for mode,label in [('inline','行内'),('rotate','行内旋转 90°'),('anchor','浮动方形环绕')]:
        body=title('海岸信号旗')+para(picture(mode)+run('  A-17 | 入港信号'))
        body+=''.join(line(f'{i:02d} 依次辨认旗帜的粉色、绿色和藏蓝色；记录旗面方向及信号首次出现的位置。') for i in range(1,7))
        add('flag-'+mode,'海岸信号旗 · '+label,'同一张三色非对称位图，仅改变放置方式或旋转角度',body,parts={'img':('media/flag.png','image',marker_png())})
    for rep in (False,True):
        first=row([cell(line(s),n) for s,n in zip(('TIDE-HEAD','测站','潮位 / cm'),(1600,2600,2200))],'<w:tblHeader/>' if rep else '')
        data=[row([cell(line(f'T-{i:02d}'),1600),cell(line(('白沙渡','小灯塔','鹭湾')[i%3]),2600),cell(line(str(120+(i*17)%67)),2200)],'<w:cantSplit/>') for i in range(1,35)]
        add('tide-'+('repeat' if rep else 'plain'),'潮汐册 · '+('重复表头' if rep else '普通表头'),'小纸张跨页，同一张表只切换重复表头属性',title('港湾潮汐记录')+table([first]+data,[1600,2600,2200]),section((8200,6000)))
    sec1=section((5900,8600))
    sec2=section((11000,6500),start='<w:type w:val="nextPage"/>')
    add('foldout','口袋地图与折页','从窄幅纵向切换到宽幅横向，检查两页的物理尺寸',title('口袋地图')+line('A · 折起携带')+para('',sec1)+title('全景折页')+line('B · 展开后由西向东阅读'),sec2)
    add('columns','双栏校样','指定栏间分隔线，用显式换栏符把第二篇移到右栏',title('左栏：灯下校样')+line('LEFT-A 东侧第七码头')+para('<w:r><w:br w:type="column"/></w:r>')+title('右栏：航线勘误')+line('RIGHT-B 西侧第三航标'),section(extra='<w:cols w:num="2" w:space="360" w:sep="1"/>'))
    inner=table([row([cell(line('芯片 A'),900),cell(line('芯片 B'),900)])],[900,900])
    nested=table([row([cell(line('仪器舱'),2000,'<w:vMerge w:val="restart"/>'),cell(inner+line('内盒底板'),3800)]),row([cell(line(''),2000,'<w:vMerge/>'),cell(line('样品 C'),3800)])],[2000,3800])
    add('nested','套盒式装箱清单','内嵌表格和纵向合并同时出现，内盒有两个独立标记',title('海试仪器装箱图')+nested)
    for rtl in (False,True):
        body=title('国际车票')+para(run('GATE 12 · ')+run('السَّلام ١٢','<w:rtl/>')+run(' · שלום 17','<w:rtl/>')+run(' · 杭州东'),'<w:bidi/>' if rtl else '')
        add('ticket-'+('rtl' if rtl else 'ltr'),'国际车票 · '+('RTL' if rtl else 'LTR'),'相同中英阿希混排，仅切换段落基方向',body)
    rr='<w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="12"/><w:hpsRaise w:val="22"/><w:hpsBaseText w:val="24"/><w:lid w:val="ja-JP"/></w:rubyPr><w:rt>'+run('とうだい')+'</w:rt><w:rubyBase>'+run('灯台')+'</w:rubyBase></w:ruby>'
    add('ruby','竖写灯塔铭牌','竖排表格单元格内叠加原生注音，旁边保留横排读音',title('航标铭牌')+table([row([cell(para('<w:r>'+rr+'</w:r>')+line('明治二年'),2000,'<w:textDirection w:val="tbRl"/>'),cell(line('灯台 / とうだい'),3000)],'<w:trHeight w:val="2600" w:hRule="atLeast"/>')],[2000,3000]))
    mr=lambda s:f'<m:r><m:t>{s}</m:t></m:r>'
    eq='<m:oMath><m:f><m:num><m:rad><m:deg/><m:e>'+mr('α+β')+'</m:e></m:rad></m:num><m:den><m:sSup><m:e>'+mr('t')+'</m:e><m:sup>'+mr('2')+'</m:sup></m:sSup></m:den></m:f></m:oMath>'
    add('equation','钟摆实验手记','公式由原生 OMML 的分数、根号和上标组成；下方保留线性抄本',title('钟摆校准')+para(run('K = ')+eq)+line('抄录：K = √(α+β) / t²'))
    notes=f'<w:footnotes {NS}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1">'+para('<w:r><w:footnoteRef/></w:r>'+run(' NOTE-K7 取样时钟比港口钟慢四秒。'))+'</w:footnote></w:footnotes>'
    add('footnote','勘误单页底脚注','正文引用真实脚注部件；NOTE-K7 仅存在于脚注内',title('港口钟勘误单')+para(run('正午观测值')+'<w:r><w:footnoteReference w:id="1"/></w:r>')+line('下一班次重新对时。'),parts={'notes':('footnotes.xml','footnotes',notes)})
    footer=f'<w:ftr {NS}>'+para(run('FOLIO ')+field('PAGE')+run(' / ')+field('NUMPAGES'))+'</w:ftr>'
    add('fields','借阅证的套印页码','三页共用页脚，PAGE 与 NUMPAGES 都故意缓存为 99，以观察重算行为',title('借阅证 A')+line('借阅证 B','<w:pageBreakBefore/>')+line('借阅证 C','<w:pageBreakBefore/>'),section(refs='<w:footerReference w:type="default" r:id="footer"/>'),{'footer':('footer.xml','footer',footer)})
    rows=[('入港费','12.50'),('复测押金','1024.75'),('备用灯芯','0.95')]
    add('leaders','带小数点制表位的账页','点线前导符、按小数点对齐，并混入带组合重音和不换行连字符的货号',title('港务清账')+''.join(para(run(k)+tab()+run(v),'<w:tabs><w:tab w:val="decimal" w:leader="dot" w:pos="4200"/></w:tabs>') for k,v in rows)+line('货号：A‑07 · é / é · Ω'))
    add('manuscript','写不下的标本标签','同一行混排 8pt 和 36pt 字，分别使用固定行高和最小行高',title('薄片标本标签')+''.join(para(run(rule+'  ')+run('潮','<w:sz w:val="72"/>')+run('  L-07','<w:sz w:val="16"/>'),f'<w:spacing w:line="280" w:lineRule="{rule}"/>')+line('下沿定位线 ───────') for rule in ('exact','atLeast')))
    def catalog(direction):
        return title('活字标签索引')+''.join(line(f'抽屉 {i:02d}   春潮初涨，鹭鸟归港。') for i in range(1,8))
    for direction in ('lrTb','tbRl'):
        add('press-'+direction,'活字抽屉 · '+('横排' if direction=='lrTb' else '竖排'),'仅改变节的 textDirection；比较渲染器是否对方向变化有响应',catalog(direction),section(extra=f'<w:textDirection w:val="{direction}"/>'))
    (output.parent/'cases.json').write_text(json.dumps(manifest,ensure_ascii=False,indent=2),encoding='utf-8')
if __name__=='__main__':build(Path(sys.argv[1]))
