# -*- coding: utf-8 -*-
"""
将《260526亚洲债持仓的南向通债券对价派息信息缺失问题》docx 内容,
按照《2026年一季度特殊事项-3_4更新增值税》PPT 模板的格式生成 PPT。
"""
import copy
from PIL import Image
from pptx import Presentation
from pptx.util import Emu
from lxml import etree

NS = {
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
}
def q(tag):
    pfx, local = tag.split(':')
    return '{%s}%s' % (NS[pfx], local)

IMG = 'docx_imgs/%s.png'

prs = Presentation('template.pptx')

# ---------------------------------------------------------------- helpers

def duplicate_slide(prs, src_slide):
    """Duplicate a slide (shapes + image rels), return the new slide."""
    new = prs.slides.add_slide(src_slide.slide_layout)
    for shp in list(new.shapes):
        shp._element.getparent().remove(shp._element)
    spTree = new.shapes._spTree
    for shp in src_slide.shapes:
        spTree.append(copy.deepcopy(shp._element))
    # copy image relationships, build old->new rId map
    rid_map = {}
    for rid, rel in src_slide.part.rels.items():
        if rel.is_external:
            continue
        if rel.reltype.endswith('/image'):
            new_rid = new.part.relate_to(rel.target_part, rel.reltype)
            rid_map[rid] = new_rid
    # remap r:embed / r:link references in the copied tree
    for el in spTree.iter():
        for attr in (q('r:embed'), q('r:link'), q('r:id')):
            val = el.get(attr)
            if val is not None and val in rid_map:
                el.set(attr, rid_map[val])
    return new


def get_shape(slide, name, shape_type=None):
    for sh in slide.shapes:
        if sh.name == name and (shape_type is None or sh.shape_type == shape_type):
            return sh
    return None


def remove_shapes(slide, names):
    for sh in list(slide.shapes):
        if sh.name in names:
            sh._element.getparent().remove(sh._element)


def set_title(slide, text):
    """Set text of the top title bar (auto shape named 标题 1)."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    sh = get_shape(slide, '标题 1', MSO_SHAPE_TYPE.AUTO_SHAPE)
    p = sh.text_frame.paragraphs[0]
    runs = p.runs
    runs[0].text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)


RPR_TMPL = (
    '<a:rPr xmlns:a="%s" lang="zh-CN" altLang="en-US" sz="{sz}"{bold}>'
    '<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
    '<a:latin typeface="微软雅黑" panose="020B0503020204020204" pitchFamily="34" charset="-122"/>'
    '<a:ea typeface="微软雅黑" panose="020B0503020204020204" pitchFamily="34" charset="-122"/>'
    '<a:cs typeface="微软雅黑" panose="020B0503020204020204" pitchFamily="34" charset="-122"/>'
    '</a:rPr>'
) % NS['a']

BULLET_PPR = (
    '<a:pPr xmlns:a="%s" marL="285750" indent="-285750">'
    '<a:buClr><a:srgbClr val="8484FF"/></a:buClr>'
    '<a:buFont typeface="Wingdings" panose="05000000000000000000" charset="0"/>'
    '<a:buChar char="u"/></a:pPr>'
) % NS['a']

PLAIN_PPR = '<a:pPr xmlns:a="%s" marL="0" indent="0"><a:buNone/></a:pPr>' % NS['a']


def make_paragraph(runs, sz, bullet=False, color='2A2C2D'):
    """runs: list of (text, bold) tuples -> <a:p> element."""
    p = etree.SubElement(etree.Element('dummy'), q('a:p'))
    p.append(etree.fromstring(BULLET_PPR if bullet else PLAIN_PPR))
    for text, bold in runs:
        r = etree.SubElement(p, q('a:r'))
        rpr = RPR_TMPL.format(sz=sz, bold=' b="1"' if bold else '', color=color)
        r.append(etree.fromstring(rpr))
        t = etree.SubElement(r, q('a:t'))
        t.text = text
    return p


def add_textbox(slide, x, y, w, h, paragraphs, autofit=True):
    """paragraphs: list of (runs, sz, bullet) ; runs = list[(text,bold)] or str."""
    box = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
    txBody = box.text_frame._txBody
    bodyPr = txBody.find(q('a:bodyPr'))
    bodyPr.set('wrap', 'square')
    bodyPr.set('rtlCol', '0')
    if autofit:
        etree.SubElement(bodyPr, q('a:spAutoFit'))
    # drop the default empty paragraph
    for p in txBody.findall(q('a:p')):
        txBody.remove(p)
    for runs, sz, bullet in paragraphs:
        if isinstance(runs, str):
            runs = [(runs, False)]
        txBody.append(make_paragraph(runs, sz, bullet))
    return box


def add_picture(slide, path, x, y, w=None, h=None, border=True):
    img = Image.open(path)
    iw, ih = img.size
    if w is not None and h is None:
        h = int(w * ih / iw)
    elif h is not None and w is None:
        w = int(h * iw / ih)
    pic = slide.shapes.add_picture(path, Emu(x), Emu(y), Emu(w), Emu(h))
    if border:
        ln = pic.line
        ln.color.rgb = __import__('pptx').dml.color.RGBColor(0xBF, 0xBF, 0xBF)
        ln.width = Emu(6350)
    return pic


def add_caption(slide, x, y, w, text, sz=1000, bold=True):
    return add_textbox(slide, x, y, w, 250000,
                       [([(text, bold)], sz, False)], autofit=False)


def fill_cell(cell, paragraphs, sz=1300, header=False):
    """paragraphs: list of runs-list; keep template cell fill, rebuild text."""
    txBody = cell._tc.find(q('a:txBody'))
    for p in txBody.findall(q('a:p')):
        txBody.remove(p)
    for runs in paragraphs:
        if isinstance(runs, str):
            runs = [(runs, False)]
        p = etree.SubElement(txBody, q('a:p'))
        ppr = etree.SubElement(p, q('a:pPr'))
        ppr.set('algn', 'ctr' if header else 'l')
        ppr.set('fontAlgn', 'ctr')
        for text, bold in runs:
            r = etree.SubElement(p, q('a:r'))
            if header:
                rpr = ('<a:rPr xmlns:a="%s" lang="zh-CN" altLang="en-US" sz="1600" b="1">'
                       '<a:solidFill><a:schemeClr val="bg1"/></a:solidFill>'
                       '<a:cs typeface="微软雅黑" panose="020B0503020204020204" pitchFamily="34" charset="-122"/>'
                       '</a:rPr>') % NS['a']
            else:
                rpr = RPR_TMPL.format(sz=sz, bold=' b="1"' if bold else '', color='2A2C2D')
            r.append(etree.fromstring(rpr))
            t = etree.SubElement(r, q('a:t'))
            t.text = text


# =============================================================== slides
s1, s2, s3, s4, s5 = list(prs.slides)

# S5、S7、S8 复用 tpl slide4 版式(顶部说明 + 大虚线框放截图)
dup_s5 = duplicate_slide(prs, s4)
dup_s7 = duplicate_slide(prs, s4)
dup_s8 = duplicate_slide(prs, s4)

# ---------------------------------------------------------------- S1 节标题
title_ph = s1.shapes[0]   # 标题 4 placeholder
p = title_ph.text_frame.paragraphs[0]
p.runs[0].text = '260526亚洲债持仓的南向通债券'
p.runs[1].text = '对价派息信息缺失问题'
num_tb = get_shape(s1, '文本框 8')
num_tb.text_frame.paragraphs[0].runs[0].text = '/01'

# ---------------------------------------------------------------- S2 事项背景
set_title(s2, '事项背景')
remove_shapes(s2, {'Table 2', '文本框 1'})
add_caption(s2, 499110, 1180000, 11000000, '上清所南向通业务通知单（2026-05-25）', sz=1200)
add_picture(s2, IMG % 'rId4', 499110, 1500000, w=11201400)
add_textbox(
    s2, 499110, 3600000, 11147425, 2900000,
    [
        ([('上清所通知：', True),
          ('对于上清所互联互通模式的南向通交易，在派息兑付日前，上清所会发送持有人公司行为通知单、付息兑付通知单，'
           '显示组合、持仓数量、付息币种金额、付息周期、登记日、支付日等关键要素。5月25日收到邮件通知。', False)],
         1500, True),
        ('', 1500, False),
        ([('中行南向通模式的特殊之处：', True),
          ('南向通交易必须使用开在金融机构部的专用结算账户，且无法通过深圳通直连，每日日终通过金融机构部发送的台账余额进行资金核对，'
           '发生资金变动时开户行在微信群中通知金额。根据与投资、交易、投研中台的约定，债券派息兑付资金于到账日T+1日出指令从南向通账户调回托管活期户。', False)],
         1500, True),
    ])

# ---------------------------------------------------------------- S3 问题分析
set_title(s3, '问题分析-叠加因素')
remove_shapes(s3, {'文本框 1', '文本框 3', '图片 2', '图片 9', '图片 10', '文本框 13'})
add_textbox(
    s3, 866140, 1500000, 3900000, 2300000,
    [
        ([('彭博资讯问题：', True),
          ('遗漏了债券5月26日的付息信息。A、彭博没有处理出该条权益信息，彭博YZSY-ONS账户没有增加派息头寸；'
           'B、给估值推送的债品有误，估值没有处理出债券历史付息和对价派息信息，也没有对价派息流水。', False)],
         1200, True),
        ('', 1200, False),
        ([('债品维护错误：', True),
          ('付息频率为“一次性”，首次付息日=债券到期日=20261126，生成了一条错误的历史付息（起息日251126-261126），因此缺失0526的对价派息信息。', False)],
         1200, True),
    ])
add_caption(s3, 866140, 4300000, 4251325, '错误的历史付息信息（起息日251126-261126）')
add_picture(s3, IMG % 'rId12', 866140, 4650000, w=4251325)
# 右侧虚线框: 修改前债品信息
add_textbox(s3, 5312410, 1500000, 6102985, 400000,
            [([('估值债品信息（修改前）：付息频率“一次性”，首次付息日=债券到期日', True)], 1300, False)],
            autofit=False)
add_picture(s3, IMG % 'rId11', 6350000, 2050000, h=3950000)

# ---------------------------------------------------------------- S4 处理方式(一)
set_title(s4, '处理方式（一）确认付息信息并修正估值债品')
remove_shapes(s4, {'文本框 1', '文本框 3', '图片 2', '图片 7', '图片 8', '图片 9'})
add_textbox(
    s4, 866140, 1120000, 10654030, 1000000,
    [
        ([('确认付息信息：', True),
          ('查找人行发布的债券招标章程，确认5月26日确实为该券利息支付日，计息周期为发行日起（含当日）到首次利息支付日止（不含）。', False)],
         1200, True),
        ([('修正债品并重新核算：', True),
          ('维护付息频率为每半年、维护首次付息日；初始化证券权益信息、债券历史付息，重新核算处理出对价派息流水。'
           '由于计息方式、计息周期、保留位数等利息计算差异，系统计算的应计利息和实际到账金额存在尾差，根据实际到账金额修改结算金额。', False)],
         1200, True),
    ])
add_caption(s4, 1079500, 2380000, 4800000, '人行债券招标章程：确认利息支付日及计息期')
add_picture(s4, IMG % 'rId18', 1079500, 2720000, w=4800000)
add_caption(s4, 6550000, 2380000, 4600000, '修改后债品信息：付息频率每半年、维护首次付息日')
add_picture(s4, IMG % 'rId13', 6550000, 2720000, h=3900000)
add_caption(s4, 1079500, 4550000, 5200000, '修改后的债券历史付息')
add_picture(s4, IMG % 'rId14', 1079500, 4890000, w=5200000)
add_caption(s4, 1079500, 5450000, 5200000, '重新核算后的对价派息信息')
add_picture(s4, IMG % 'rId15', 1079500, 5790000, w=5200000)

# ---------------------------------------------------------------- S5 处理方式(二)
set_title(dup_s5, '处理方式（二）彭博修正及头寸、资金调整')
remove_shapes(dup_s5, {'文本框 1', '文本框 3', '图片 2', '图片 7', '图片 8', '图片 9'})
add_textbox(
    dup_s5, 866140, 1120000, 10654030, 1000000,
    [
        ([('彭博修正：', True),
          ('联系彭博客服团队，询问该债券的对价派息信息，彭博数据团队确认后修正债品信息。债品修正后，彭博无法再推送之前日期的权益信息，'
           '影响投研中台的头寸控制，需要人工调整彭博账户头寸，并且通知投研中台有派息入账和调回。', False)],
         1200, True),
        ([('资金核对与调回：', True),
          ('开户行到账后微信通知，中行金融机构部发送对账明细表；派息资金于到账日T+1日出指令从南向通账户调回托管活期户。', False)],
         1200, True),
    ])
add_caption(dup_s5, 1079500, 2380000, 5100000, '彭博数据团队确认修正债品信息')
add_picture(dup_s5, IMG % 'rId19', 1079500, 2720000, w=5100000)
add_caption(dup_s5, 6550000, 2380000, 4850000, '中行金融机构部发送对账明细表')
add_picture(dup_s5, IMG % 'rId17', 6550000, 2720000, w=4850000)
add_caption(dup_s5, 1079500, 4750000, 4300000, '通知投研中台派息入账和调回')
add_picture(dup_s5, IMG % 'rId20', 1079500, 5090000, w=4300000)
add_caption(dup_s5, 6550000, 4750000, 3300000, '开户行微信群通知票息入账')
add_picture(dup_s5, IMG % 'rId16', 6550000, 5090000, h=1620000)

# ---------------------------------------------------------------- S6 风险及应对
set_title(s5, '风险及应对')
tbl = get_shape(s5, '表格 7').table
fill_cell(tbl.cell(0, 0), ['风险及问题'], header=True)
fill_cell(tbl.cell(0, 1), ['应对'], header=True)
fill_cell(tbl.cell(1, 0), [
    [('估值核算：', True),
     ('债券计息付息周期维护不准确，遗漏对价派息权益，少计账面可用资金。历史付息影响估值的每日利息计提，对价派息信息也根据历史付息生成。', False)],
])
fill_cell(tbl.cell(1, 1), [
    [('1、', False), ('新券债品自动读入估值：', True),
     ('列入跨境项目系统化建设，每日由数仓比对彭博持仓识别新增债券，将bondsecurity文件中债券关键信息转换成估值系统的接口文件，替代每日手工操作。', False)],
    [('2、', False), ('浮息债利率逐日更新：', True),
     ('由“每季度结息后一次性调整”改为“每个交易日按当日最新票面利率逐日更新”，每日从彭博获取最新市场基准利率，导入估值系统计算最新票面利率。', False)],
])
fill_cell(tbl.cell(2, 0), [
    [('账户核对：', True),
     ('南向通结算账户没有实现账户直连，如未及时发现派息资金并入账，会导致账实不符并影响结算账户的利息计提；彭博南向通账户缺少账面可用资金，账户头寸需手工核对。', False)],
])
fill_cell(tbl.cell(2, 1), [
    [('3、', False), ('开发派息兑付管控：', True),
     ('双向比对上清所派息兑付通知中的金额与估值对价流水中的金额，防止派息兑付的遗漏、金额有错；人工调整彭博账户头寸并通知投研中台。', False)],
])
fill_cell(tbl.cell(3, 0), [
    [('指令调拨：', True),
     ('未识别到兑付资金入账，没有及时调回派息资金，影响可用头寸；亚洲债本身可用头寸紧张，经常需要正回购融资。', False)],
])
fill_cell(tbl.cell(3, 1), [
    [('4、', False), ('优化结算模式：', True),
     ('推动中行实现南向通账户深圳通直连，或更优方案为将中行南向通结算模式修改为从托管账户出款（参考托管于中行的南向通专户）。', False)],
])

# ---------------------------------------------------------------- S7 延伸分析
set_title(dup_s7, '延伸分析-境外债券债品维护的现状及问题')
remove_shapes(dup_s7, {'文本框 1', '文本框 3', '图片 2', '图片 7', '图片 8', '图片 9'})
add_textbox(
    dup_s7, 866140, 1120000, 10654030, 1000000,
    [
        ([('现状：', True),
          ('每日比对彭博持仓识别当日新增债券，从bondsecurity文件中筛选债券基本信息导入估值系统（抓取估值日及前一日文件逐条对比找到持仓新券，'
           '去掉境内交易所和银行间债券，导出BondSecurity-New文件由估值导入清算，经办人工审核新券、检查关键字段是否缺失）。', False)],
         1200, True),
        ([('问题：', True),
          ('a、交易分配时差可能遗漏新券；b、境外债券存在不规则付息、计息方式多样，起息日、计息方式、计息付息周期等关键要素易维护有误（本案例的首次付息日字段默认不维护，'
           '仅首次付息不规则时才需维护）；c、挂钩SOFR等每日调整的浮息债，目前每季度调整利率，实际计息不准确。', False)],
         1200, True),
    ])
add_caption(dup_s7, 1079500, 2600000, 10300000, '目前境外债券的自动化流程')
add_picture(dup_s7, IMG % 'rId21', 1079500, 2950000, w=10300000)
add_textbox(
    dup_s7, 1079500, 6000000, 10300000, 700000,
    [([('应对：', True),
       ('列入跨境项目系统化建设，实现新券债品自动读入估值，替代每日手工操作。', False)], 1200, True)])

# ---------------------------------------------------------------- S8 附录
set_title(dup_s8, '附录-债品维护问题示例')
remove_shapes(dup_s8, {'文本框 1', '文本框 3', '图片 2', '图片 7', '图片 8', '图片 9'})
add_textbox(
    dup_s8, 866140, 1120000, 10654030, 1000000,
    [
        ([('1、转换字典未维护：', True),
          ('新出现的彭博计息方式、计息公式无法清算导入估值系统；TIPS通胀保护债券的计息方式和指数品种因接口问题无法自动导入，需手工修改。', False)],
         1200, True),
        ([('2、浮动利率债：', True),
          ('目前在每个计息周期起始日按彭博数据手工维护最新利率，估值计提利息不准确，派息时轧差损益占比明显高于境内债券。', False)],
         1200, True),
        ([('3、彭博推送数据错误、底稿转换问题：', True),
          ('导致关键字段遗漏或转换错误，如到期日不对影响除权日和到账日期、起息日不对影响应计利息和利息余额。', False)],
         1200, True),
    ])
add_caption(dup_s8, 1079500, 2680000, 5300000, '彭博证券计息方式转换字典')
add_picture(dup_s8, IMG % 'rId22', 1079500, 3020000, w=5300000)
add_caption(dup_s8, 1079500, 4750000, 5300000, '彭博证券计息公式转换字典')
add_picture(dup_s8, IMG % 'rId24', 1079500, 5090000, w=5300000)
add_caption(dup_s8, 6650000, 2680000, 4700000, '浮息债：目前每季度手工调整利率')
add_picture(dup_s8, IMG % 'rId27', 6650000, 3020000, w=4700000)
add_textbox(
    dup_s8, 6650000, 4900000, 4750000, 1500000,
    [([('TIPS通胀保护债券的计息方式和指数品种无法自动导入，需要手工修改；'
        '香港子组合和境内QD维护的字段值不同（计息方式对应bond文件的利率类型）。', False)], 1100, True)])

# ---------------------------------------------------------------- 清除模板遗留备注
for s in prs.slides:
    if s.has_notes_slide:
        s.notes_slide.notes_text_frame.clear()

# ---------------------------------------------------------------- 排序
sldIdLst = prs.slides._sldIdLst
ids = list(sldIdLst)
# 当前顺序: [s1, s2, s3, s4, s5(table), dup_s5, dup_s7, dup_s8]
order = [0, 1, 2, 3, 5, 4, 6, 7]
for el in ids:
    sldIdLst.remove(el)
for i in order:
    sldIdLst.append(ids[i])

prs.core_properties.title = '260526亚洲债持仓的南向通债券对价派息信息缺失问题'

out = '260526亚洲债持仓的南向通债券对价派息信息缺失问题.pptx'
prs.save(out)
print('saved', out)
