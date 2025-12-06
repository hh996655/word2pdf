from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


def create_test_word_document():
    """创建一个测试用的Word文档"""
    # 创建文档
    doc = Document()

    # 设置页面大小和边距
    sections = doc.sections
    for section in sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)

    # 添加标题
    title = doc.add_heading('个人简历', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # 添加个人信息
    doc.add_heading('个人信息', level=1)
    info_paragraph = doc.add_paragraph()
    info_paragraph.add_run('姓名：张三\n').bold = True
    info_paragraph.add_run('电话：138-0000-0000\n')
    info_paragraph.add_run('邮箱：zhangsan@example.com\n')
    info_paragraph.add_run('地址：北京市朝阳区\n')

    # 添加教育背景
    doc.add_heading('教育背景', level=1)
    education_table = doc.add_table(rows=2, cols=4)
    education_table.style = 'Table Grid'

    # 设置表头
    headers = ['学校', '专业', '学历', '毕业时间']
    for i, header in enumerate(headers):
        education_table.cell(0, i).text = header
        education_table.cell(0, i).paragraphs[0].runs[0].bold = True

    # 添加教育经历
    education_data = [
        '清华大学', '计算机科学与技术', '本科', '2018-2022'
    ]
    for i, data in enumerate(education_data):
        education_table.cell(1, i).text = data

    # 添加工作经历
    doc.add_heading('工作经历', level=1)
    work_experience = doc.add_paragraph()
    work_experience.add_run('软件工程师\n').bold = True
    work_experience.add_run('ABC科技有限公司 | 2022-至今\n\n')
    work_experience.add_run('• 负责公司核心产品的开发和维护\n')
    work_experience.add_run('• 参与技术方案的设计和评审\n')
    work_experience.add_run('• 优化系统性能，提升用户体验\n')
    work_experience.add_run('• 指导新员工快速融入团队\n')

    # 添加技能专长
    doc.add_heading('技能专长', level=1)
    skills = [
        '编程语言：Python, Java, C++',
        'Web开发：Django, Flask, Vue.js',
        '数据库：MySQL, PostgreSQL, Redis',
        '工具：Git, Docker, Kubernetes',
        '操作系统：Windows, Linux, macOS'
    ]
    for skill in skills:
        doc.add_paragraph(skill, style='List Bullet')

    # 添加项目经验
    doc.add_heading('项目经验', level=1)
    project_paragraph = doc.add_paragraph()
    project_paragraph.add_run('在线商城系统\n').bold = True
    project_paragraph.add_run('项目负责人 | 2023-2024\n\n')
    project_paragraph.add_run('• 设计并实现了一套完整的在线商城系统\n')
    project_paragraph.add_run('• 使用Django和Vue.js构建前后端分离架构\n')
    project_paragraph.add_run('• 实现了用户注册、商品浏览、购物车、订单管理等功能\n')
    project_paragraph.add_run('• 优化了数据库查询性能，提升了系统响应速度\n')
    project_paragraph.add_run('• 确保系统的安全性和稳定性，处理日均万级用户访问\n')

    # 添加自我评价
    doc.add_heading('自我评价', level=1)
    doc.add_paragraph('''
本人性格开朗，工作认真负责，具有良好的团队合作精神和沟通能力。
熟悉Python、Java等编程语言，有丰富的Web开发经验和项目管理经验。
能够快速适应新环境，学习新技术，解决复杂的技术问题。
''')

    # 保存文档
    doc.save('test_resume.docx')
    print("成功创建测试文档: test_resume.docx")


if __name__ == "__main__":
    create_test_word_document()