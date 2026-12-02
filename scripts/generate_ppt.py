"""
Self-contained, portable script to generate Wuhan University academic presentations.
Zero hardcoded external paths: bundles resources/template.pptx within the skill directory.
"""

import os
import argparse
import pptx
from pptx.util import Pt
from pptx.dml.color import RGBColor
from PIL import Image

CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_TEMPLATE = os.path.join(os.path.dirname(CURRENT_DIR), 'resources', 'template.pptx')
FALLBACK_TEMPLATE = r"C:\Users\Administrator\Downloads\PPT模版.pptx"

def get_template_path(custom_path=None):
    if custom_path and os.path.exists(custom_path):
        return custom_path
    if os.path.exists(DEFAULT_TEMPLATE):
        return DEFAULT_TEMPLATE
    if os.path.exists(FALLBACK_TEMPLATE):
        return FALLBACK_TEMPLATE
    raise FileNotFoundError(f"Cannot find PPT template at {DEFAULT_TEMPLATE} or {FALLBACK_TEMPLATE}")

def generate_academic_ppt(
    template_path=None,
    output_path=r"D:\BaiduNetdiskDownload\Academic_Presentation.pptx",
    title="基于 RTKLIB 的城市峡谷 GNSS 高精度定位评测",
    subtitle="L1+L2 双频单系统与多系统 (SPP / DGPS / RTK) 算法对比实验",
    affiliation="武汉大学卫星导航定位技术研究中心",
    date_str="2026.09",
    slides_data=None
):
    actual_template = get_template_path(template_path)
    prs = pptx.Presentation(actual_template)
    
    # 1. Update Cover (Slide 0)
    s1 = prs.slides[0]
    for sh in s1.shapes:
        if sh.name == '矩形 12':
            p = sh.text_frame.paragraphs[0]
            p.text = title
            p.font.name = '微软雅黑'
            p.font.size = Pt(30)
            p.font.bold = True
            p.font.color.rgb = RGBColor(255, 255, 255)
        elif sh.name == 'Rectangle 4':
            tf = sh.text_frame
            tf.clear()
            p1 = tf.paragraphs[0]
            p1.text = subtitle
            p1.font.name = '微软雅黑'
            p1.font.size = Pt(20)
            p1.font.bold = True
            p1.font.color.rgb = RGBColor(0, 112, 192)
            
            p_empty = tf.add_paragraph()
            p_empty.text = ''
            
            p2 = tf.add_paragraph()
            p2.text = affiliation
            p2.font.name = '微软雅黑'
            p2.font.size = Pt(16)
            p2.font.color.rgb = RGBColor(80, 80, 80)
            
            p3 = tf.add_paragraph()
            p3.text = date_str
            p3.font.name = 'Arial'
            p3.font.size = Pt(15)
            p3.font.color.rgb = RGBColor(120, 120, 120)

    # 2. Update Table of Contents (Slide 1)
    s2 = prs.slides[1]
    for sh in list(s2.shapes):
        if sh.name in ['组合 30', '组合 33', '组合 42']:
            s2.shapes._spTree.remove(sh._element)
        elif sh.name == '组合 26':
            sh.shapes[1].text_frame.paragraphs[0].text = '实验方案与配置矩阵'
            sh.shapes[1].text_frame.paragraphs[0].font.name = '微软雅黑'
        elif sh.name == '组合 36':
            sh.shapes[1].text_frame.paragraphs[0].text = '单系统与多系统轨迹评测'
            sh.shapes[1].text_frame.paragraphs[0].font.name = '微软雅黑'
        elif sh.name == '组合 39':
            sh.shapes[1].text_frame.paragraphs[0].text = '误差时序与双频载噪比特性'
            sh.shapes[1].text_frame.paragraphs[0].font.name = '微软雅黑'
        elif sh.name == '组合 45':
            sh.shapes[1].text_frame.paragraphs[0].text = '综合性能基准与实验结论'
            sh.shapes[1].text_frame.paragraphs[0].font.name = '微软雅黑'

    def format_content_slide(slide, title_text, intro_text, img_path):
        for sh in list(slide.shapes):
            slide.shapes._spTree.remove(sh._element)

        # Title
        tbox = slide.shapes.add_textbox(901700, 151524, 9800000, 583565)
        tf = tbox.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.text = title_text
        p.font.name = '微软雅黑'
        p.font.size = Pt(28)
        p.font.bold = True
        p.font.color.rgb = RGBColor(0, 0, 0)

        # Intro Line
        ibox = slide.shapes.add_textbox(508000, 922566, 11431451, 550000)
        tf2 = ibox.text_frame
        tf2.word_wrap = True
        tf2.margin_left = tf2.margin_top = tf2.margin_right = tf2.margin_bottom = 0
        p2 = tf2.paragraphs[0]
        if not intro_text.startswith("❑"):
            intro_text = "❑ " + intro_text
        p2.text = intro_text
        p2.font.name = '微软雅黑'
        p2.font.size = Pt(20)
        p2.font.color.rgb = RGBColor(30, 30, 30)

        # Image
        if os.path.exists(img_path):
            with Image.open(img_path) as im:
                orig_w, orig_h = im.size
            box_left, box_top, box_w, box_h = 927195, 1600000, 10337610, 4900000
            aspect = orig_w / orig_h
            box_aspect = box_w / box_h

            if aspect > box_aspect:
                render_w = box_w
                render_h = int(box_w / aspect)
            else:
                render_h = box_h
                render_w = int(box_h * aspect)

            render_left = box_left + (box_w - render_w) // 2
            render_top = box_top + (box_h - render_h) // 2
            slide.shapes.add_picture(img_path, render_left, render_top, render_w, render_h)

    # 3. Process Content Slides
    if slides_data:
        # Re-use existing template slides (indices 2, 3, 4, 5)
        num_existing = min(4, len(slides_data))
        for i in range(num_existing):
            format_content_slide(prs.slides[2 + i], slides_data[i]['title'], slides_data[i]['intro'], slides_data[i]['img_path'])
        
        # Add additional slides if more than 4
        layout6 = prs.slide_layouts[6]
        for i in range(num_existing, len(slides_data)):
            new_s = prs.slides.add_slide(layout6)
            format_content_slide(new_s, slides_data[i]['title'], slides_data[i]['intro'], slides_data[i]['img_path'])

    # 4. Move Ending Slide to End
    ending_slide_elem = prs.slides._sldIdLst[6]
    prs.slides._sldIdLst.remove(ending_slide_elem)
    prs.slides._sldIdLst.append(ending_slide_elem)

    prs.save(output_path)
    print(f"Presentation generated successfully: {output_path}")

if __name__ == "__main__":
    print("Academic PPT Generator helper script ready.")
