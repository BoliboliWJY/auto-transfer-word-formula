import win32com.client as win32
import os
import re
import shutil

def text_to_equation_pro(file_path, output_folder="result", output_filename=None):
    """
    将 Word 文档中的 $...$ 或 $$...$$ 公式转换为 Word 原生公式对象。
    处理结果会保存为副本并输出到指定文件夹中。
    """
    if not os.path.exists(file_path):
        print(f">>> 文件不存在: {file_path}")
        return

    # 1. 准备输出目录和路径
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)
        print(f">>> 已创建输出文件夹: {output_folder}")

    # 获取绝对路径和文件名
    abs_file_path = os.path.abspath(file_path)
    file_name = os.path.basename(abs_file_path)
    name, ext = os.path.splitext(file_name)
    
    # 2. 确定输出文件名 (输出文件名修正)
    if output_filename and output_filename.strip():
        # 确保有正确的后缀
        if not output_filename.endswith(ext):
            copy_name = output_filename + ext
        else:
            copy_name = output_filename
    else:
        # 默认副本命名逻辑
        copy_name = f"{name} - 副本{ext}"
        
    output_path = os.path.join(os.path.abspath(output_folder), copy_name)

    # 3. 复制源文件到结果文件夹
    try:
        shutil.copy2(abs_file_path, output_path)
        print(f">>> 已成功复制源文件并准备处理: {output_path}")
    except Exception as e:
        print(f">>> 复制文件失败: {e}")
        return

    # 3. 连接 Word 并处理副本
    try:
        # 使用 win32com 连接 Word
        word_app = win32.Dispatch("Word.Application")
        word_app.Visible = True  # 设置为 True 可以看到处理过程
        print(">>> 成功连接到 Microsoft Word")
    except Exception as e:
        print(">>> 无法连接 Word，请确认已安装 Microsoft Word。")
        print(f"错误详情: {e}")
        return

    try:
        # 打开副本文件进行公式转换
        doc = word_app.Documents.Open(output_path)
        
        # 核心正则逻辑: (?s) 开启 dotall 模式，匹配 $...$ 或 $$...$$
        pattern = re.compile(r"(?s)(\${1,2})(.*?)(\1)")
        
        print(f">>> 开始对副本进行公式识别与转换...")
        
        total_count = 0
        
        # 遍历所有段落进行检查
        for i, para in enumerate(doc.Paragraphs):
            text = para.Range.Text
            # 快速跳过不含 $ 的段落
            if '$' not in text:
                continue
                
            # 在内存中找出所有匹配项
            matches = list(pattern.finditer(text))
            if not matches:
                continue
                
            # 倒序处理，防止前面的替换导致后面文本索引偏移
            for match in reversed(matches):
                start_idx = match.start()
                end_idx = match.end()
                content = match.group(2) # 获取公式内容
                
                if not content.strip():
                    continue
                    
                try:
                    # 定位 Word 中的范围并替换为公式
                    rng = para.Range
                    rng.Start = para.Range.Start + start_idx
                    rng.End = para.Range.Start + end_idx
                    
                    rng.Text = content
                    obj_math = rng.OMaths.Add(rng)
                    obj_math.OMaths(1).BuildUp()
                    
                    total_count += 1
                except Exception as e:
                    print(f"段落 {i+1} 转换失败: {content[:20]}... 错误: {e}")

        # 4. 完成后保存副本
        doc.Save()
        # doc.Close() # 如需处理后自动关闭可取消注释
        print(f"\n>>> 处理完成！共在副本中转换了 {total_count} 个公式。")
        print(f">>> 最终结果已输出至: {output_path}")

    except Exception as e:
        print(f">>> 处理过程中出错: {e}")

if __name__ == "__main__":
    # 默认处理 test.docx，结果输出到 /result 文件夹
    doc_path = r"test.docx" 
    text_to_equation_pro(doc_path, output_folder="result")