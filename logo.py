from pptx import Presentation
from pptx.util import Inches, Pt

def insert_image_on_all_slides(ppt_path, image_path, output_path=None):
    """
    在PPT的每页幻灯片固定位置插入图片
    
    Args:
        ppt_path (str): PPT文件路径
        image_path (str): 要插入的图片路径
        output_path (str): 输出文件路径
    """
    # 加载PPT文档
    prs = Presentation(ppt_path)
    
    # 遍历所有幻灯片
    for slide in prs.slides:
        # 在固定位置添加图片
        # 参数: 左边距, 顶边距, 宽度, 高度
        left = Inches(9.5)  # 距离右侧2英寸
        top = Inches(0.4)
        width = Inches(1.2)    # 图片宽度
        height = Inches(0.31)   # 图片高度
        
        slide.shapes.add_picture(
            image_path, 
            left, 
            top, 
            width, 
            height
        )
    
    # 保存PPT
    save_path = output_path if output_path else ppt_path
    prs.save(save_path)

insert_image_on_all_slides(
    ppt_path="nologo.pptx",
    image_path="logo.png",
    output_path="logo.pptx"
)
