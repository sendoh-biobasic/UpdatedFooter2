import os
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn


def final_sync_footer(source_file, target_folder):
    # 1. 提取源文件页脚的 XML
    src_doc = Document(source_file)
    # 获取源文件第一节的页脚 XML 内容
    src_footer_xml = src_doc.sections[0].footer._element.xml

    for file_name in os.listdir(target_folder):
        if file_name.endswith(".docx") and not file_name.startswith("~$"):
            path = os.path.join(target_folder, file_name)
            try:
                doc = Document(path)
                for section in doc.sections:
                    # 2. 核心操作：直接用源 XML 构建新元素并替换整个页脚内部内容
                    new_footer_elm = parse_xml(src_footer_xml)
                    target_footer_elm = section.footer._element

                    # 清除旧节点的所有子元素（段落、表格等）
                    for child in target_footer_elm.getchildren():
                        target_footer_elm.remove(child)

                    # 将源页脚的所有子元素逐个添加进去
                    for child in new_footer_elm.getchildren():
                        target_footer_elm.append(child)

                    # 断开页脚继承，确保修改独立生效
                    section.footer.is_linked_to_previous = False

                doc.save(path)
                print(f"✅ 成功同步格式与内容: {file_name}")
            except Exception as e:
                print(f"❌ 处理 {file_name} 失败: {str(e)}")


# --- 配置 ---
# 请确保文件名正确，或使用绝对路径
SOURCE_FILE = r'C:\Users\User\Desktop\A0114(A800114)-U130R0K-with ED-C2.0 (January, 2027).docx'
TARGET_DIR = r'X:\In House Software and Programs\BBI Buffer CoA Generator\Template COA Solutions'  # 请修改为你的实际目标文件夹

if __name__ == "__main__":
    if os.path.exists(SOURCE_FILE):
        final_sync_footer(SOURCE_FILE, TARGET_DIR)
    else:
        print(f"找不到源文件: {SOURCE_FILE}")