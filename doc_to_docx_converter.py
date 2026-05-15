"""
.doc 转 .docx 批量转换工具

使用 Windows 上的 Office/WPS 自动将 .doc 文件转换为 .docx 格式。
支持单个文件和文件夹批量转换。

使用方法:
  # 转换单个文件
  python doc_to_docx_converter.py -f document.doc
  
  # 转换整个文件夹（包括子目录）
  python doc_to_docx_converter.py -d C:\path\to\folder
  
  # 转换文件夹，保留原始目录结构
  python doc_to_docx_converter.py -d C:\path\to\folder --keep-structure
  
  # 指定输出目录
  python doc_to_docx_converter.py -d C:\path\to\folder -o C:\output\folder
"""

import os
import sys
import argparse
import logging

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


def detect_office_app():
    """检测Office和WPS的安装情况"""
    try:
        import win32com.client
        logger.info("尝试启动Office Word")
        word = win32com.client.Dispatch("Word.Application")
        logger.info("成功启动Office Word")
        word.Quit()
        return "Word.Application"
    except Exception as e:
        logger.warning(f"Office Word 未安装或无法启动: {e}")
        try:
            logger.info("尝试启动WPS Word")
            word = win32com.client.Dispatch("KWPS.Application")
            logger.info("成功启动WPS Word")
            word.Quit()
            return "KWPS.Application"
        except Exception as e:
            logger.error(f"WPS Word 也未安装或无法启动: {e}")
            return None


def convert_single_file(word_app, doc_file, output_dir=None, keep_structure=False, base_dir=None):
    """
    转换单个 .doc 文件为 .docx
    
    Args:
        word_app: Word COM 对象
        doc_file: .doc 文件路径
        output_dir: 输出目录（None表示与原文件同目录）
        keep_structure: 是否保留目录结构
        base_dir: 基础目录（用于计算相对路径）
    
    Returns:
        转换后的 .docx 文件路径，失败返回 None
    """
    doc = None
    try:
        doc_file = os.path.abspath(doc_file)
        
        if not os.path.exists(doc_file):
            logger.error(f"文件不存在: {doc_file}")
            return None
        
        if not doc_file.lower().endswith('.doc'):
            logger.warning(f"不是 .doc 文件，跳过: {doc_file}")
            return None
        
        # 计算输出路径
        if output_dir:
            output_dir = os.path.abspath(output_dir)
            if keep_structure and base_dir:
                # 保留目录结构
                rel_path = os.path.relpath(os.path.dirname(doc_file), base_dir)
                output_subdir = os.path.join(output_dir, rel_path)
                os.makedirs(output_subdir, exist_ok=True)
                output_path = os.path.join(output_subdir, os.path.basename(doc_file))
            else:
                output_path = os.path.join(output_dir, os.path.basename(doc_file))
        else:
            # 与原文件同目录
            output_path = doc_file
        
        # 修改扩展名为 .docx
        output_path = os.path.splitext(output_path)[0] + '.docx'
        
        # 如果输出文件已存在，跳过
        if os.path.exists(output_path):
            logger.info(f"输出文件已存在，跳过: {output_path}")
            return output_path
        
        logger.info(f"正在转换: {doc_file}")
        logger.info(f"输出路径: {output_path}")
        
        # 打开文档
        doc = word_app.Documents.Open(doc_file)
        
        # 保存为 .docx 格式 (FileFormat=16 表示 wdFormatXMLDocument)
        doc.SaveAs(output_path, FileFormat=16)
        
        logger.info(f"转换成功: {os.path.basename(doc_file)} -> {os.path.basename(output_path)}")
        return output_path
        
    except Exception as e:
        logger.error(f"转换失败 {doc_file}: {e}")
        import traceback
        logger.error(traceback.format_exc())
        return None
    finally:
        if doc:
            try:
                doc.Close(False)
            except:
                pass


def convert_folder_inplace(folder_path):
    """
    批量转换文件夹中的所有 .doc 文件，直接原地覆盖（保存为.docx并删除原.doc）
    
    Args:
        folder_path: 源文件夹路径
    """
    folder_path = os.path.abspath(folder_path)
    
    if not os.path.exists(folder_path):
        logger.error(f"文件夹不存在: {folder_path}")
        return False, []
    
    if not os.path.isdir(folder_path):
        logger.error(f"路径不是文件夹: {folder_path}")
        return False, []
    
    doc_files = []
    for root, dirs, files in os.walk(folder_path):
        for file in files:
            if file.lower().endswith('.doc') and not file.lower().endswith('.docx'):
                doc_files.append(os.path.join(root, file))
    
    if not doc_files:
        logger.warning(f"文件夹中没有找到 .doc 文件: {folder_path}")
        return True, []
    
    logger.info(f"找到 {len(doc_files)} 个 .doc 文件")
    
    word_app_name = detect_office_app()
    if not word_app_name:
        logger.error("未找到 Office 或 WPS Word 应用")
        return False, []
    
    import win32com.client
    word = win32com.client.Dispatch(word_app_name)
    word.Visible = False
    
    converted_files = []
    failed_files = []
    
    try:
        for i, doc_file in enumerate(doc_files, 1):
            logger.info(f"处理进度: {i}/{len(doc_files)}")
            doc = None
            try:
                doc_file_abs = os.path.abspath(doc_file)
                docx_file = os.path.splitext(doc_file_abs)[0] + '.docx'
                
                if os.path.exists(docx_file):
                    logger.info(f"输出文件已存在，跳过: {docx_file}")
                    converted_files.append(docx_file)
                    continue
                
                logger.info(f"正在转换: {doc_file_abs}")
                
                doc = word.Documents.Open(doc_file_abs)
                doc.SaveAs(docx_file, FileFormat=16)
                
                try:
                    doc.Close(False)
                    doc = None
                except:
                    pass
                
                os.remove(doc_file_abs)
                
                logger.info(f"转换成功: {os.path.basename(doc_file_abs)} -> {os.path.basename(docx_file)}")
                converted_files.append(docx_file)
                
            except Exception as e:
                logger.error(f"转换失败 {doc_file}: {e}")
                import traceback
                logger.error(traceback.format_exc())
                failed_files.append(doc_file)
                if doc:
                    try:
                        doc.Close(False)
                    except:
                        pass
    finally:
        try:
            word.Quit()
        except:
            pass
    
    return len(failed_files) == 0, converted_files


def convert_folder(folder_path, output_dir=None, keep_structure=False):
    """
    批量转换文件夹中的所有 .doc 文件
    
    Args:
        folder_path: 源文件夹路径
        output_dir: 输出目录
        keep_structure: 是否保留目录结构
    """
    folder_path = os.path.abspath(folder_path)
    
    if not os.path.exists(folder_path):
        logger.error(f"文件夹不存在: {folder_path}")
        return False, []
    
    if not os.path.isdir(folder_path):
        logger.error(f"路径不是文件夹: {folder_path}")
        return False, []
    
    # 查找所有 .doc 文件
    doc_files = []
    for root, dirs, files in os.walk(folder_path):
        for file in files:
            if file.lower().endswith('.doc') and not file.lower().endswith('.docx'):
                doc_files.append(os.path.join(root, file))
    
    if not doc_files:
        logger.warning(f"文件夹中没有找到 .doc 文件: {folder_path}")
        return True, []
    
    logger.info(f"找到 {len(doc_files)} 个 .doc 文件")
    
    # 检测并启动Word应用
    word_app_name = detect_office_app()
    if not word_app_name:
        logger.error("未找到 Office 或 WPS Word 应用")
        return False, []
    
    import win32com.client
    word = win32com.client.Dispatch(word_app_name)
    word.Visible = False
    
    converted_files = []
    failed_files = []
    
    try:
        for i, doc_file in enumerate(doc_files, 1):
            logger.info(f"处理进度: {i}/{len(doc_files)}")
            result = convert_single_file(
                word, doc_file, output_dir, keep_structure, folder_path
            )
            if result:
                converted_files.append(result)
            else:
                failed_files.append(doc_file)
    finally:
        try:
            word.Quit()
        except:
            pass
    
    return len(failed_files) == 0, converted_files


def convert_file(file_path, output_dir=None):
    """
    转换单个 .doc 文件
    
    Args:
        file_path: .doc 文件路径
        output_dir: 输出目录
    """
    file_path = os.path.abspath(file_path)
    
    if not os.path.exists(file_path):
        logger.error(f"文件不存在: {file_path}")
        return False, []
    
    if not file_path.lower().endswith('.doc'):
        logger.error(f"不是 .doc 文件: {file_path}")
        return False, []
    
    # 检测并启动Word应用
    word_app_name = detect_office_app()
    if not word_app_name:
        logger.error("未找到 Office 或 WPS Word 应用")
        return False, []
    
    import win32com.client
    word = win32com.client.Dispatch(word_app_name)
    word.Visible = False
    
    try:
        result = convert_single_file(word, file_path, output_dir)
        return result is not None, [result] if result else []
    finally:
        try:
            word.Quit()
        except:
            pass


def main():
    parser = argparse.ArgumentParser(
        description='将 .doc 文件批量转换为 .docx 格式',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  # 转换单个文件
  python doc_to_docx_converter.py -f document.doc
  
  # 转换整个文件夹
  python doc_to_docx_converter.py -d C:\\templates
  
  # 转换文件夹并保留目录结构
  python doc_to_docx_converter.py -d C:\\templates --keep-structure
  
  # 转换到指定输出目录
  python doc_to_docx_converter.py -d C:\\templates -o C:\\output
        """
    )
    
    parser.add_argument('-f', '--file', help='单个 .doc 文件路径')
    parser.add_argument('-d', '--dir', help='包含 .doc 文件的文件夹路径')
    parser.add_argument('-o', '--output', help='输出目录（默认与原文件同目录）')
    parser.add_argument('--keep-structure', action='store_true', 
                        help='转换文件夹时保留原始目录结构')
    parser.add_argument('--inplace', action='store_true',
                        help='直接转换程序所在文件夹及子文件夹的所有 .doc 文件，原地覆盖')
    
    args = parser.parse_args()
    
    if not args.file and not args.dir and not args.inplace:
        parser.error('请指定要转换的文件 (-f)、文件夹 (-d)，或使用 --inplace')
    
    if args.file and (args.dir or args.inplace):
        parser.error('不能同时指定多个转换模式')
    
    if args.dir and args.inplace:
        parser.error('不能同时使用 -d 和 --inplace')
    
    if args.inplace:
        script_dir = os.path.dirname(os.path.abspath(__file__))
        logger.info(f"将转换程序所在文件夹及子文件夹中的所有 .doc 文件: {script_dir}")
        success, converted = convert_folder_inplace(script_dir)
    elif args.file:
        success, converted = convert_file(args.file, args.output)
    else:
        success, converted = convert_folder(args.dir, args.output, args.keep_structure)
    
    if success:
        logger.info(f"\n转换完成！成功转换 {len(converted)} 个文件")
        for f in converted:
            logger.info(f"  - {f}")
    else:
        logger.error(f"\n转换失败或部分文件转换失败")
        sys.exit(1)


if __name__ == "__main__":
    main()
