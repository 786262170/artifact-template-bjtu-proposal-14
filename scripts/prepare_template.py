"""Build the public BJTU template from the project's original 14-slide framework."""
import argparse
import hashlib
from copy import deepcopy
from pathlib import Path
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Pt

# Each pair identifies a native text box in the source deck.
SLOTS = {
 1: {7:'title',8:'subtitle',9:'question',10:'program',11:'speaker',12:'advisor',13:'date'},
 3: {3:'title',5:'lead',6:'context_heading',7:'context',8:'obstacle_heading',9:'obstacle',10:'driver_heading',11:'driver',13:'visual',14:'caption',15:'problem'},
 4: {3:'title',5:'lead',7:'visual',8:'caption',11:'academic',14:'application',15:'conclusion',16:'source'},
 5: {5:'title',7:'lead',9:'work1',10:'type1',13:'mechanism1',15:'result1',17:'limit1',19:'work2',20:'type2',23:'mechanism2',25:'result2',27:'limit2',28:'references'},
 6: {5:'lead',9:'gap1',11:'gap2',13:'gap3',17:'approach1',19:'approach2',21:'approach3',23:'conclusion'},
 7: {3:'title',5:'lead',7:'route',8:'scope'},
 8: {3:'title',5:'lead',10:'step1',13:'step2',16:'step3',19:'step4',21:'detail_heading',23:'method',25:'definition',27:'conclusion'},
 9: {3:'title',5:'lead',8:'left_heading',10:'problem1',12:'problem2',14:'problem3',17:'right_heading',19:'solution1',21:'solution2',23:'solution3',25:'conclusion'},
 10: {5:'lead',9:'data',13:'comparison',17:'measures',21:'procedure'},
 11: {5:'lead',9:'overview',12:'heading1',13:'prepared',17:'heading2',18:'implemented',22:'heading3',23:'observed',27:'heading4',28:'limits'},
 12: {5:'lead',7:'chapter1',10:'chapter2',12:'chapter3',14:'chapter4',16:'chapter5',19:'chapter6',23:'label1',24:'check1',27:'label2',28:'check2',31:'label3',32:'check3'},
 13: {6:'year1',7:'year2',8:'year3',**{9+i:f'period{i+1}' for i in range(9)},22:'phase1',25:'phase2',28:'phase3',32:'outputs'}
}
NEUTRAL = {
 1:{13:'汇报日期'},
 6:{5:'相关工作与本研究的关系',9:'局限一',11:'局限二',13:'局限三',17:'研究切入点一',19:'研究切入点二',21:'研究切入点三',23:'综合评述'},
 7:{5:'总体路线概述',7:'技术路线图或流程说明',8:'研究范围与适用条件'},
 8:{21:'方法细节栏目名称',23:'伪代码、规则或实施过程'},
 9:{8:'关键问题',17:'拟采用的方案'},
 11:{9:'前期工作概述',12:'材料准备',17:'已完成工作',22:'当前观察',27:'证据边界'},
 12:{**{v:f'第{i+1}章及内容' for i,v in enumerate((7,10,12,14,16,19))},23:'验证对象一',24:'验证问题与方法一',27:'验证对象二',28:'验证问题与方法二',31:'整体验证',32:'整体验证与评价方法'},
 13:{**{6+i:'年份' for i in range(3)},**{9+i:'时段' for i in range(9)},22:'阶段一及任务',25:'阶段二及任务',28:'阶段三及任务'}
}

def remove_shape(shape):
    el = shape._element
    el.getparent().remove(el)

def replace_hint(shape, text):
    frame = shape.text_frame
    first = next(run for p in frame.paragraphs for run in p.runs if run.text)
    style = deepcopy(first._r.rPr)
    frame.clear()
    run = frame.paragraphs[0].add_run()
    run.text = '【' + text + '】'
    if style is not None:
        run._r.insert(0, style)

def replace_picture(slide, page, shape):
    if (page, shape.shape_id) in {(1, 2), (2, 2), (14, 3)}:
        return  # Preserve the original school logo, including its crop and stacking order.
    frame = (shape.left,shape.top,shape.width,shape.height)
    remove_shape(shape)
    if page == 12:
        arrow = slide.shapes.add_shape(MSO_SHAPE.CHEVRON,*frame)
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = RGBColor.from_string('005EAA')
        arrow.line.fill.background()
        return
    replacement = slide.shapes.add_textbox(*frame)
    tf = replacement.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = '原框架由豆包 AI 辅助生成'
    run.font.name = 'Noto Sans SC'
    run.font.size = Pt(9)
    run.font.bold = False
    run.font.color.rgb = RGBColor.from_string('536677')

def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('original', type=Path)
    parser.add_argument('output', type=Path)
    args = parser.parse_args()
    if hashlib.sha256(args.original.read_bytes()).hexdigest() != "0fef0989560339a44b6b60e39cf046802f9e2aef7353c1a7e84a70a933fcce17":
        parser.error("Expected the original 14-slide framework (source file SHA-256 mismatch)")
    deck = Presentation(args.original)
    if len(deck.slides) != 14:
        parser.error('Expected the original 14-slide framework')
    for page, slide in enumerate(deck.slides,1):
        shapes = {s.shape_id:s for s in slide.shapes}
        for sid, key in SLOTS.get(page,{}).items():
            shape = shapes[sid]
            if not shape.has_text_frame or not shape.text.strip():
                raise ValueError(f'Unexpected source layout on page {page}, shape {sid}')
            shape.name = 'field:' + key
            hint = NEUTRAL.get(page,{}).get(sid)
            if hint:
                replace_hint(shape,hint)
        if page in (3,4):
            label, panel = (13,12) if page==3 else (7,6)
            text, border = shapes[label], shapes[panel]
            text.left,text.top,text.width,text.height = border.left,border.top,border.width,border.height
        if page==13:
            for sid in (23,26,29):
                remove_shape(shapes[sid])
        for shape in list(slide.shapes):
            if shape.shape_type==MSO_SHAPE_TYPE.PICTURE:
                replace_picture(slide,page,shape)
        embedded = set(slide._element.xpath('.//@r:embed'))
        for rel in list(slide.part.rels.values()):
            unused_image = rel.reltype.endswith('/image') and rel.rId not in embedded
            if unused_image or rel.reltype.endswith('/notesSlide'):
                slide.part.drop_rel(rel.rId)
    # The source also links every speaker note directly from presentation.xml.rels.
    for rel in list(deck.part.rels.values()):
        if rel.reltype.endswith('/notesSlide'):
            deck.part.drop_rel(rel.rId)
    with args.output.open('xb') as output:
        deck.save(output)

if __name__ == '__main__':
    main()
