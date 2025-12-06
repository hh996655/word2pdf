import os
import win32com.client as win32
from win32com.client import constants


def test_word_to_pdf_conversion():
    """测试Word转PDF转换功能"""
    # 检查是否有可用的Word文档
    test_files = [f for f in os.listdir('.') if f.endswith(('.doc', '.docx'))]

    if not test_files:
        print("未找到测试用的Word文档，请先创建一个.doc或.docx文件。")
        return

    # 使用第一个找到的Word文档进行测试
    input_file = test_files[0]
    print(f"使用测试文件: {input_file}")

    # 生成输出PDF文件名
    output_file = os.path.splitext(input_file)[0] + ".pdf"

    # 确保输出文件不存在
    if os.path.exists(output_file):
        os.remove(output_file)
        print(f"已删除现有PDF文件: {output_file}")

    try:
        print("正在启动Word应用...")
        # 启动Word应用
        word_app = win32.Dispatch('Word.Application')
        word_app.Visible = False
        word_app.DisplayAlerts = 0  # 不显示任何警告

        print("正在打开文档...")
        # 打开文档，使用绝对路径
        doc = word_app.Documents.Open(
            FileName=os.path.abspath(input_file),
            ReadOnly=True
        )

        print("正在转换为PDF...")
        # 转换为PDF，简化参数
        doc.SaveAs(
            FileName=os.path.abspath(output_file),
            FileFormat=17  # 17 代表 PDF 格式
        )

        print("转换完成！")

        # 关闭文档和Word应用
        doc.Close(SaveChanges=False)
        word_app.Quit()

        # 验证PDF文件是否生成
        if os.path.exists(output_file):
            print(f"成功生成PDF文件: {output_file}")
            file_size = os.path.getsize(output_file)
            print(f"PDF文件大小: {file_size} 字节")
        else:
            print("PDF文件生成失败！")

    except Exception as e:
        print(f"转换过程中发生错误: {type(e).__name__}: {str(e)}")
        # 确保关闭Word应用
        try:
            if 'word_app' in locals() and word_app:
                word_app.Quit()
        except Exception as e:
            print(f"关闭Word应用时发生错误: {str(e)}")


if __name__ == "__main__":
    test_word_to_pdf_conversion()